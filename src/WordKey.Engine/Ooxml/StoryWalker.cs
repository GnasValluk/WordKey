using System.Xml.Linq;
using WordKey.Engine.Detection;

namespace WordKey.Engine.Ooxml;

internal static class RunKey
{
    public static string Make(string partName, int paragraphIndex, int runIndex) =>
        $"{partName}#{paragraphIndex}#{runIndex}";
}

internal sealed class StoryRun
{
    public required string PartName { get; init; }
    public required XElement Run { get; init; }
    public required XElement Paragraph { get; init; }
    public required int ParagraphIndex { get; init; }
    public required int RunIndex { get; init; }
    public required IReadOnlyList<XElement> TextElements { get; init; }
    public required string Text { get; init; }
    public required bool IsDeleted { get; init; }

    public string Key => RunKey.Make(PartName, ParagraphIndex, RunIndex);

    public bool HasText => Text.Length > 0;
}

internal sealed record StoryParagraph(int Index, XElement Element, IReadOnlyList<StoryRun> Runs);

/// <summary>
/// Enumerates paragraphs and runs of a story part deterministically. Run indices are per
/// paragraph; a run belongs only to its nearest w:p ancestor (so runs inside a textbox
/// nested in an outer run are counted once, in the textbox paragraph).
/// </summary>
internal static class StoryWalker
{
    public static IReadOnlyList<StoryParagraph> Enumerate(string partName, XDocument document)
    {
        var result = new List<StoryParagraph>();
        var root = document.Root;
        if (root is null) return result;

        var paragraphIndex = 0;
        foreach (var paragraph in root.Descendants(Ns.W + "p"))
        {
            var runs = new List<StoryRun>();
            var runIndex = 0;
            foreach (var run in paragraph.Descendants(Ns.W + "r"))
            {
                if (!ReferenceEquals(run.Ancestors(Ns.W + "p").FirstOrDefault(), paragraph)) continue;

                var textElements = run.Elements(Ns.W + "t").ToList();
                var text = TextOf(textElements);
                var deleted = run.Ancestors().Any(a => a.Name == Ns.W + "del" || a.Name == Ns.W + "moveFrom");
                runs.Add(new StoryRun
                {
                    PartName = partName,
                    Run = run,
                    Paragraph = paragraph,
                    ParagraphIndex = paragraphIndex,
                    RunIndex = runIndex,
                    TextElements = textElements,
                    Text = text,
                    IsDeleted = deleted,
                });
                runIndex++;
            }
            result.Add(new StoryParagraph(paragraphIndex, paragraph, runs));
            paragraphIndex++;
        }
        return result;
    }

    public static string TextOf(IReadOnlyList<XElement> textElements)
    {
        if (textElements.Count == 0) return string.Empty;
        if (textElements.Count == 1) return textElements[0].Value;
        return string.Concat(textElements.Select(t => t.Value));
    }

    /// <summary>Text of a run that is a symbol run (w:sym or non-empty text).</summary>
    public static bool HasSymbolGlyph(XElement run)
    {
        var sym = run.Element(Ns.W + "sym");
        return sym is not null && FontFacts.IsSymbolFont((string?)sym.Attribute(Ns.W + "font"));
    }

    public static string? SymbolRunFont(XElement run)
    {
        var rFonts = run.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts");
        var font = FontFacts.FirstSymbolFont(rFonts);
        if (font is not null) return font;
        var sym = run.Element(Ns.W + "sym");
        var symFont = (string?)sym?.Attribute(Ns.W + "font");
        return FontFacts.IsSymbolFont(symFont) ? symFont!.Trim() : null;
    }
}
