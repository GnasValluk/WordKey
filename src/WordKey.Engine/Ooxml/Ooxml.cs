using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace WordKey.Engine.Ooxml;

/// <summary>XML namespaces used by WordprocessingML, DrawingML and OMML.</summary>
internal static class Ns
{
    public static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    public static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public static readonly XNamespace Xml = XNamespace.Xml;
}

/// <summary>Part-name classification shared by analyzer, normalizer and verifier.</summary>
internal static partial class PartNames
{
    public const string Document = "word/document.xml";
    public const string Styles = "word/styles.xml";
    public const string StylesWithEffects = "word/stylesWithEffects.xml";
    public const string Numbering = "word/numbering.xml";
    public const string ContentTypes = "[Content_Types].xml";

    [GeneratedRegex(@"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments|glossary/document)\.xml$", RegexOptions.CultureInvariant)]
    private static partial Regex StoryRegex();

    [GeneratedRegex(@"^word/charts/chart\d*\.xml$", RegexOptions.CultureInvariant)]
    private static partial Regex ChartRegex();

    [GeneratedRegex(@"^word/diagrams/[^/]+\.xml$", RegexOptions.CultureInvariant)]
    private static partial Regex DiagramRegex();

    [GeneratedRegex(@"^word/theme/theme\d*\.xml$", RegexOptions.CultureInvariant)]
    private static partial Regex ThemeRegex();

    public static bool IsStory(string name) => StoryRegex().IsMatch(name);

    public static bool IsChart(string name) => ChartRegex().IsMatch(name);

    public static bool IsDiagram(string name) => DiagramRegex().IsMatch(name);

    public static bool IsDrawing(string name) => IsChart(name) || IsDiagram(name);

    public static bool IsTheme(string name) => ThemeRegex().IsMatch(name);

    public static bool IsStylePart(string name) => name is Styles or StylesWithEffects;

    public static bool IsNumbering(string name) => name == Numbering;
}

internal static class XmlUtil
{
    public const long MaxCharactersInDocument = 64L * 1024 * 1024;

    public static XDocument Parse(byte[] data)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            IgnoreWhitespace = false,
            IgnoreComments = false,
            IgnoreProcessingInstructions = false,
            MaxCharactersInDocument = MaxCharactersInDocument,
        };
        using var stream = new MemoryStream(data, writable: false);
        using var reader = XmlReader.Create(stream, settings);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    public static byte[] Serialize(XDocument document)
    {
        var settings = new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            Indent = false,
            OmitXmlDeclaration = document.Declaration is null,
            NewLineHandling = NewLineHandling.None,
            CloseOutput = false,
        };
        using var stream = new MemoryStream();
        using (var writer = XmlWriter.Create(stream, settings))
        {
            document.Save(writer);
        }
        return stream.ToArray();
    }

    /// <summary>Set w:t text, adding xml:space="preserve" when it starts or ends with whitespace.</summary>
    public static void SetText(XElement textElement, string text)
    {
        textElement.Value = text;
        if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1])))
        {
            textElement.SetAttributeValue(Ns.Xml + "space", "preserve");
        }
    }

    public static string? Attr(XElement? element, XName name) => (string?)element?.Attribute(name);
}

/// <summary>A .docx ZIP package loaded fully into memory (source order preserved).</summary>
internal sealed class DocxPackage
{
    public const int MaxEntries = 5000;
    public const long MaxEntryUncompressedBytes = 200L * 1024 * 1024;
    public const long MaxTotalUncompressedBytes = 500L * 1024 * 1024;
    private const long RatioCheckThreshold = 16L * 1024 * 1024;
    private const long MaxCompressionRatio = 200;

    public sealed record Entry(string Name, byte[] Data, DateTimeOffset LastWriteTime);

    private readonly List<Entry> _entries;
    private readonly Dictionary<string, Entry> _byName;

    private DocxPackage(List<Entry> entries)
    {
        _entries = entries;
        _byName = entries
            .GroupBy(e => e.Name, StringComparer.Ordinal)
            .ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
    }

    public IReadOnlyList<Entry> Entries => _entries;

    public bool Contains(string name) => _byName.ContainsKey(name);

    public byte[]? GetBytes(string name) => _byName.TryGetValue(name, out var entry) ? entry.Data : null;

    public bool TryGetBytes(string name, out byte[] data)
    {
        if (_byName.TryGetValue(name, out var entry))
        {
            data = entry.Data;
            return true;
        }
        data = Array.Empty<byte>();
        return false;
    }

    /// <summary>Read every ZIP entry into memory. Throws <see cref="WordKeyException"/> for limits/corruption.</summary>
    public static DocxPackage Read(string path)
    {
        try
        {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: false);
            var list = new List<Entry>();
            long total = 0;
            foreach (var entry in zip.Entries)
            {
                if (list.Count >= MaxEntries)
                {
                    throw new WordKeyException(WordKeyErrorCode.TooLarge, "Tệp có quá nhiều thành phần nên không xử lý được.", path);
                }

                long length = entry.Length;
                if (length > MaxEntryUncompressedBytes || total + length > MaxTotalUncompressedBytes)
                {
                    throw new WordKeyException(WordKeyErrorCode.TooLarge, "Tệp quá lớn nên không xử lý được.", path);
                }
                if (length > RatioCheckThreshold && entry.CompressedLength > 0 && length / entry.CompressedLength > MaxCompressionRatio)
                {
                    throw new WordKeyException(WordKeyErrorCode.TooLarge, "Tệp có cấu trúc nén bất thường nên không xử lý được.", path);
                }
                total += length;

                using var entryStream = entry.Open();
                using var buffer = new MemoryStream(length > int.MaxValue ? 0 : (int)Math.Max(length, 16));
                entryStream.CopyTo(buffer);
                if (buffer.Length > MaxEntryUncompressedBytes)
                {
                    throw new WordKeyException(WordKeyErrorCode.TooLarge, "Tệp quá lớn nên không xử lý được.", path);
                }
                list.Add(new Entry(entry.FullName, buffer.ToArray(), entry.LastWriteTime));
            }
            return new DocxPackage(list);
        }
        catch (WordKeyException)
        {
            throw;
        }
        catch (InvalidDataException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.CorruptDocument, "Tệp .docx bị hỏng hoặc không đúng định dạng.", path, ex);
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.AccessDenied, "Không có quyền đọc tệp này.", path, ex);
        }
        catch (IOException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.FileLocked, "Không đọc được tệp. Tệp có thể đang được mở hoặc bị khóa.", path, ex);
        }
    }

    /// <summary>
    /// Write a new ZIP containing all source entries in their original order. Entries in
    /// <paramref name="replacements"/> are replaced; every other entry is copied byte-for-byte.
    /// </summary>
    public void Write(Stream output, IReadOnlyDictionary<string, byte[]> replacements)
    {
        using var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
        foreach (var entry in _entries)
        {
            var data = replacements.TryGetValue(entry.Name, out var replacement) ? replacement : entry.Data;
            var created = zip.CreateEntry(entry.Name, CompressionLevel.Optimal);
            try
            {
                created.LastWriteTime = entry.LastWriteTime;
            }
            catch (ArgumentOutOfRangeException)
            {
                // Timestamps outside the ZIP range fall back to the default value.
            }
            using var entryStream = created.Open();
            entryStream.Write(data, 0, data.Length);
        }
    }
}
