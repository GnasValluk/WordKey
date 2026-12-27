using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;

namespace WordKey.Engine.Tests;

internal static class Repo
{
    public static string Root { get; } = FindRoot();

    public static string Fixtures => Path.Combine(Root, "fixtures");

    public static string ManifestPath => Path.Combine(Fixtures, "manifest.json");

    private static string FindRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "fixtures", "manifest.json"))) return dir.FullName;
            dir = dir.Parent;
        }
        throw new InvalidOperationException("Could not locate the repository root (fixtures/manifest.json).");
    }
}

internal sealed record ManifestFixture(
    string Id,
    string File,
    string Expected,
    IReadOnlyList<string> ExpectContains,
    IReadOnlyList<string> ExpectNotContains,
    bool ExpectNfc,
    IReadOnlyList<string> Exceptions)
{
    public string SourcePath => Path.Combine(Repo.Fixtures, File);

    public string ExpectedPath => Path.Combine(Repo.Fixtures, Expected);

    public string FileStem => Path.GetFileNameWithoutExtension(File);
}

internal static class Manifest
{
    private static readonly Lazy<IReadOnlyList<ManifestFixture>> Lazy = new(Load, LazyThreadSafetyMode.ExecutionAndPublication);

    public static IReadOnlyList<ManifestFixture> Fixtures => Lazy.Value;

    public static IEnumerable<object[]> FixtureIds => Fixtures.Select(f => new object[] { f.Id });

    public static ManifestFixture Get(string id) => Fixtures.Single(f => f.Id == id);

    private static IReadOnlyList<ManifestFixture> Load()
    {
        using var document = JsonDocument.Parse(File.ReadAllText(Repo.ManifestPath));
        var list = new List<ManifestFixture>();
        foreach (var item in document.RootElement.GetProperty("fixtures").EnumerateArray())
        {
            list.Add(new ManifestFixture(
                item.GetProperty("id").GetString()!,
                item.GetProperty("file").GetString()!,
                item.GetProperty("expected").GetString()!,
                Strings(item, "expect_contains"),
                Strings(item, "expect_not_contains"),
                item.TryGetProperty("expect_nfc", out var nfc) && nfc.GetBoolean(),
                Strings(item, "exceptions")));
        }
        return list;
    }

    private static IReadOnlyList<string> Strings(JsonElement item, string name)
    {
        if (!item.TryGetProperty(name, out var array) || array.ValueKind != JsonValueKind.Array)
        {
            return Array.Empty<string>();
        }
        return array.EnumerateArray().Select(e => e.GetString()!).ToList();
    }
}

/// <summary>Per-test temporary folder; copies a fixture source next to where outputs will be written.</summary>
internal sealed class TempWorkspace : IDisposable
{
    public TempWorkspace()
    {
        Directory = Path.Combine(Path.GetTempPath(), "wordkey-tests", Guid.NewGuid().ToString("N"));
        System.IO.Directory.CreateDirectory(Directory);
    }

    public string Directory { get; }

    public string PathFor(string name) => Path.Combine(Directory, name);

    public string CopyFixture(ManifestFixture fixture)
    {
        var target = Path.Combine(Directory, Path.GetFileName(fixture.SourcePath));
        File.Copy(fixture.SourcePath, target);
        return target;
    }

    public string CopyFixture(string id) => CopyFixture(Manifest.Get(id));

    public string[] FileNames() =>
        System.IO.Directory.GetFiles(Directory).Select(Path.GetFileName).OrderBy(n => n, StringComparer.Ordinal).ToArray()!;

    public void Dispose()
    {
        try
        {
            if (System.IO.Directory.Exists(Directory)) System.IO.Directory.Delete(Directory, recursive: true);
        }
        catch (IOException)
        {
            // Best-effort cleanup.
        }
        catch (UnauthorizedAccessException)
        {
            // Best-effort cleanup.
        }
    }
}

/// <summary>Test-side readers for .docx packages and XML parts.</summary>
internal static partial class TestDocx
{
    public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    public static readonly string[] ProtectedPrefixes = { "word/media/", "word/embeddings/", "customXml/" };

    public static Dictionary<string, byte[]> ReadParts(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        var parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (var entry in archive.Entries)
        {
            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            parts[entry.FullName] = buffer.ToArray();
        }
        return parts;
    }

    public static string[] EntryOrder(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        return archive.Entries.Select(e => e.FullName).ToArray();
    }

    public static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    public static XDocument Parse(byte[] data)
    {
        using var stream = new MemoryStream(data);
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    /// <summary>All text elements (w:t, w:delText, a:t) per XML part in document order.</summary>
    public static Dictionary<string, List<(string Local, string Text)>> TextElements(Dictionary<string, byte[]> parts)
    {
        var result = new Dictionary<string, List<(string Local, string Text)>>(StringComparer.Ordinal);
        foreach (var (name, data) in parts.OrderBy(p => p.Key, StringComparer.Ordinal))
        {
            if (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
            XDocument document;
            try
            {
                document = Parse(data);
            }
            catch (System.Xml.XmlException)
            {
                continue;
            }
            var chunks = document.Descendants()
                .Where(e => (e.Name.Namespace == W && e.Name.LocalName is "t" or "delText") ||
                            (e.Name.Namespace == A && e.Name.LocalName == "t"))
                .Select(e => (e.Name.LocalName, e.Value))
                .ToList();
            if (chunks.Count > 0) result[name] = chunks;
        }
        return result;
    }

    /// <summary>Same text extraction as tools/fixtures/validate_fixtures.py: chunks concatenated per part.</summary>
    public static string ExtractedText(Dictionary<string, byte[]> parts)
    {
        return string.Join("\n", TextElements(parts).Values.Select(v => string.Concat(v.Select(t => t.Text))));
    }

    /// <summary>Font declaration signature sequence (rFonts attributes, DrawingML typefaces, theme slots).</summary>
    public static List<string> FontSignatures(byte[] data)
    {
        var document = Parse(data);
        var signatures = new List<string>();
        foreach (var element in document.Descendants())
        {
            var ns = element.Name.Namespace;
            var local = element.Name.LocalName;
            if (ns == W && local == "rFonts")
            {
                var attrs = string.Join(",", element.Attributes()
                    .OrderBy(a => a.Name.ToString(), StringComparer.Ordinal)
                    .Select(a => $"{a.Name.LocalName}={a.Value}"));
                signatures.Add($"w:rFonts[{attrs}]");
            }
            else if (ns == A && local is "latin" or "ea" or "cs" or "sym")
            {
                signatures.Add($"a:{local}[typeface={(string?)element.Attribute("typeface")}]");
            }
        }
        return signatures;
    }

    /// <summary>Metadata that must never change between source and output.</summary>
    public static Dictionary<string, List<string>> StructureSnapshot(byte[] data)
    {
        var document = Parse(data);
        var snapshot = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        void Add(string key, string value)
        {
            if (!snapshot.TryGetValue(key, out var list)) snapshot[key] = list = new List<string>();
            list.Add(value);
        }

        var counts = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var element in document.Descendants())
        {
            if (element.Name.Namespace != W) continue;
            var local = element.Name.LocalName;
            switch (local)
            {
                case "p":
                case "r":
                case "t":
                case "tbl":
                case "tr":
                case "tc":
                case "sdt":
                case "hyperlink":
                    counts[local] = counts.TryGetValue(local, out var c) ? c + 1 : 1;
                    break;
                case "instrText":
                    Add("instrText", element.Value);
                    break;
                case "fldSimple":
                    Add("fldSimple", (string?)element.Attribute(W + "instr") ?? string.Empty);
                    break;
                case "bookmarkStart":
                    Add("bookmarkStart", $"{(string?)element.Attribute(W + "id")}:{(string?)element.Attribute(W + "name")}");
                    break;
                case "bookmarkEnd":
                    Add("bookmarkEnd", (string?)element.Attribute(W + "id") ?? string.Empty);
                    break;
                case "ins":
                case "del":
                case "moveFrom":
                case "moveTo":
                    Add(local, $"{(string?)element.Attribute(W + "id")}:{(string?)element.Attribute(W + "author")}:{(string?)element.Attribute(W + "date")}");
                    break;
                case "delText":
                    Add("delText", element.Value);
                    break;
                case "sym":
                    Add("sym", $"{(string?)element.Attribute(W + "font")}:{(string?)element.Attribute(W + "char")}");
                    break;
            }
        }
        foreach (var (key, value) in counts.OrderBy(kv => kv.Key, StringComparer.Ordinal))
        {
            snapshot[$"count:{key}"] = new List<string> { value.ToString() };
        }
        return snapshot;
    }

    public static bool IsStoryPart(string name) => System.Text.RegularExpressions.Regex.IsMatch(
        name,
        @"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments|glossary/document)\.xml$");

    public static bool IsChartPart(string name) => System.Text.RegularExpressions.Regex.IsMatch(name, @"^word/charts/chart\d*\.xml$");

    /// <summary>Parts the engine is allowed to rewrite (XML parts carrying fonts or text).</summary>
    public static bool IsEngineProcessedPart(string name) =>
        IsStoryPart(name) ||
        IsChartPart(name) ||
        System.Text.RegularExpressions.Regex.IsMatch(name, @"^word/diagrams/[^/]+\.xml$") ||
        name is "word/styles.xml" or "word/stylesWithEffects.xml" or "word/numbering.xml" ||
        System.Text.RegularExpressions.Regex.IsMatch(name, @"^word/theme/theme\d*\.xml$");

    public static bool IsProtectedPart(string name) =>
        ProtectedPrefixes.Any(p => name.StartsWith(p, StringComparison.Ordinal)) ||
        (name.StartsWith("word/charts/chart", StringComparison.Ordinal) && name.EndsWith(".xlsx", StringComparison.Ordinal)) ||
        name.EndsWith("thumbnail.jpeg", StringComparison.Ordinal);
}
