using System.Xml;
using System.Xml.Linq;
using WordKey.Engine.Normalization;

namespace WordKey.Engine.Ooxml;

/// <summary>
/// Loaded, mutable view of the XML parts the engine works on. Parts that are not
/// loaded here are never rewritten (their bytes are copied unchanged when saving).
/// </summary>
internal sealed class DocxWorkspace
{
    private DocxWorkspace(DocxPackage package)
    {
        Package = package;
    }

    public DocxPackage Package { get; }

    public Dictionary<string, XDocument> Xml { get; } = new(StringComparer.Ordinal);

    public HashSet<string> DirtyParts { get; } = new(StringComparer.Ordinal);

    /// <summary>Story parts: document, headers, footers, notes, comments, glossary.</summary>
    public List<string> StoryParts { get; private set; } = new();

    public List<string> DrawingParts { get; private set; } = new();

    public List<string> ThemeParts { get; private set; } = new();

    public ThemeFonts Theme { get; private set; } = ThemeFonts.Empty;

    public DocxFontContext FontContext { get; private set; } = null!;

    public static DocxWorkspace Load(DocxPackage package, string sourcePath)
    {
        var workspace = new DocxWorkspace(package);
        foreach (var entry in package.Entries)
        {
            var name = entry.Name;
            if (!IsProcessedPart(name)) continue;
            if (workspace.Xml.ContainsKey(name)) continue;
            try
            {
                workspace.Xml[name] = XmlUtil.Parse(entry.Data);
            }
            catch (XmlException ex)
            {
                throw new WordKeyException(
                    WordKeyErrorCode.CorruptDocument,
                    $"Không đọc được thành phần {name} trong tệp.",
                    sourcePath,
                    ex);
            }
        }

        workspace.StoryParts = workspace.Xml.Keys
            .Where(PartNames.IsStory)
            .OrderBy(n => n == PartNames.Document ? 0 : 1)
            .ThenBy(n => n, StringComparer.Ordinal)
            .ToList();
        workspace.DrawingParts = workspace.Xml.Keys
            .Where(PartNames.IsDrawing)
            .OrderBy(n => n, StringComparer.Ordinal)
            .ToList();
        workspace.ThemeParts = workspace.Xml.Keys
            .Where(PartNames.IsTheme)
            .OrderBy(n => n == "word/theme/theme1.xml" ? 0 : 1)
            .ThenBy(n => n, StringComparer.Ordinal)
            .ToList();

        workspace.Theme = workspace.ThemeParts.Count > 0
            ? ThemeFonts.FromDocument(workspace.Xml[workspace.ThemeParts[0]])
            : ThemeFonts.Empty;
        workspace.FontContext = DocxFontContext.Build(workspace.Theme, workspace.Get(PartNames.Styles));
        return workspace;
    }

    public static bool IsProcessedPart(string name) =>
        PartNames.IsStory(name) ||
        PartNames.IsStylePart(name) ||
        PartNames.IsNumbering(name) ||
        PartNames.IsTheme(name) ||
        PartNames.IsDrawing(name);

    public XDocument? Get(string name) => Xml.TryGetValue(name, out var document) ? document : null;

    /// <summary>Apply the font normalization rules to every loaded part and mark dirty parts.</summary>
    public FontChangeStats NormalizeFonts(string targetFont, bool overrideExceptions, CancellationToken cancellationToken)
    {
        var stats = new FontChangeStats();
        foreach (var (name, document) in Xml.OrderBy(kv => kv.Key, StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var before = stats.DeclarationsChanged;
            if (PartNames.IsStory(name))
            {
                FontNormalizer.NormalizeStoryPart(document, targetFont, overrideExceptions, stats);
            }
            else if (PartNames.IsStylePart(name))
            {
                FontNormalizer.NormalizeStylesPart(document, targetFont, stats);
            }
            else if (PartNames.IsNumbering(name))
            {
                FontNormalizer.NormalizeNumberingPart(document, targetFont, overrideExceptions, stats);
            }
            else if (PartNames.IsTheme(name))
            {
                FontNormalizer.NormalizeThemePart(document, targetFont, stats);
            }
            else if (PartNames.IsDrawing(name))
            {
                FontNormalizer.NormalizeDrawingFonts(document, targetFont, stats);
            }

            if (stats.DeclarationsChanged > before)
            {
                DirtyParts.Add(name);
            }
        }
        return stats;
    }
}
