using System.Text;
using System.Xml;
using System.Xml.Linq;
using WordKey.Engine.Detection;
using WordKey.Engine.Models;
using WordKey.Engine.Ooxml;

namespace WordKey.Engine.Verification;

/// <summary>Result of re-opening and auditing an output document before it is published.</summary>
public sealed record VerificationReport(bool Ok, IReadOnlyList<string> Errors, FontAuditResult? FontAudit);

/// <summary>
/// Verifies a newly written .docx before publishing: ZIP/XML integrity, protected parts,
/// font audit (no non-target fonts outside exceptions), NFC text, no remaining text
/// issues (except deliberately skipped runs), preserved field/bookmark/tracked-change
/// metadata and Open XML SDK validation parity with the source.
/// </summary>
internal static class OutputVerifier
{
    public static VerificationReport Verify(
        string outputPath,
        string sourcePath,
        DocxPackage source,
        IReadOnlyDictionary<string, byte[]> replacements,
        string targetFont,
        bool overrideExceptions,
        IReadOnlySet<string> allowedUnresolvedKeys)
    {
        var errors = new List<string>();

        DocxPackage output;
        try
        {
            output = DocxPackage.Read(outputPath);
        }
        catch (WordKeyException ex)
        {
            return new VerificationReport(false, new[] { $"Không đọc lại được tệp kết quả: {ex.Message}" }, null);
        }

        // 1. ZIP entries: same set and order; untouched entries must be byte-identical.
        var sourceNames = source.Entries.Select(e => e.Name).ToList();
        var outputNames = output.Entries.Select(e => e.Name).ToList();
        if (!sourceNames.SequenceEqual(outputNames, StringComparer.Ordinal))
        {
            errors.Add("Danh sách thành phần ZIP thay đổi.");
        }
        foreach (var entry in source.Entries)
        {
            if (replacements.ContainsKey(entry.Name)) continue;
            var outputBytes = output.GetBytes(entry.Name);
            if (outputBytes is null)
            {
                errors.Add($"Thiếu thành phần {entry.Name} trong tệp kết quả.");
            }
            else if (!entry.Data.AsSpan().SequenceEqual(outputBytes))
            {
                errors.Add($"Thành phần không sửa đổi bị thay đổi byte: {entry.Name}");
            }
        }

        // 2. Every XML/rels part must parse.
        foreach (var entry in output.Entries)
        {
            var name = entry.Name;
            if (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                !name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
            try
            {
                XmlUtil.Parse(entry.Data);
            }
            catch (XmlException ex)
            {
                errors.Add($"XML hỏng trong {name}: {ex.Message}");
            }
        }

        // 3. Font audit on the output package.
        var audit = FontAuditor.Audit(output, targetFont, overrideExceptions);
        errors.AddRange(audit.Errors);

        // 4. Output text: NFC everywhere, and the detector must find no remaining issue
        //    in runs the user did not deliberately leave unchanged.
        DocxWorkspace outputWorkspace;
        DocxWorkspace sourceWorkspace;
        try
        {
            outputWorkspace = DocxWorkspace.Load(output, outputPath);
            sourceWorkspace = DocxWorkspace.Load(source, sourcePath);
        }
        catch (WordKeyException ex)
        {
            errors.Add(ex.Message);
            return new VerificationReport(false, errors, audit);
        }

        foreach (var part in outputWorkspace.StoryParts)
        {
            var document = outputWorkspace.Xml[part];
            foreach (var element in document.Descendants())
            {
                if (element.Name != Ns.W + "t" && element.Name != Ns.W + "delText" && element.Name != Ns.A + "t") continue;
                if (!element.Value.IsNormalized(NormalizationForm.FormC))
                {
                    errors.Add($"{part}: văn bản còn ở dạng chưa chuẩn hóa NFC.");
                    break;
                }
            }

            foreach (var paragraph in StoryWalker.Enumerate(part, document))
            {
                foreach (var run in paragraph.Runs)
                {
                    if (!run.HasText || run.IsDeleted) continue;
                    var font = outputWorkspace.FontContext.ResolveRunFont(run.Run);
                    if (IsSymbolRun(run, font)) continue;
                    var hint = FontFacts.ClassifyHint(font);
                    var detection = TextIssueDetector.Detect(run.Text, hint);
                    if (detection.Kind == IssueKind.None) continue;
                    if (allowedUnresolvedKeys.Contains(run.Key)) continue;
                    errors.Add($"{part}: đoạn {run.ParagraphIndex + 1}, run {run.RunIndex + 1} vẫn còn lỗi văn bản ({detection.Kind}).");
                }
            }
        }

        // 5. Metadata that must never change: field instructions, bookmarks, tracked
        //    changes, deleted text, w:sym and structural counters.
        foreach (var part in outputWorkspace.StoryParts)
        {
            if (!sourceWorkspace.Xml.TryGetValue(part, out var sourceDocument)) continue;
            var sourceFingerprint = Fingerprint(sourceDocument);
            var outputFingerprint = Fingerprint(outputWorkspace.Xml[part]);
            if (!sourceFingerprint.SequenceEqual(outputFingerprint, StringComparer.Ordinal))
            {
                var detail = FirstDifference(sourceFingerprint, outputFingerprint);
                errors.Add($"{part}: cấu trúc field/bookmark/tracked-changes bị thay đổi ({detail}).");
            }
        }

        // 6. Open XML SDK validation: output may not introduce errors that the source did not have.
        try
        {
            var outputErrors = OpenXmlCheck.Collect(outputPath);
            if (outputErrors.Count > 0)
            {
                List<string> sourceErrors;
                try
                {
                    sourceErrors = OpenXmlCheck.Collect(sourcePath);
                }
                catch (Exception)
                {
                    sourceErrors = new List<string>();
                }
                var known = new HashSet<string>(sourceErrors, StringComparer.Ordinal);
                var introduced = outputErrors.Where(e => !known.Contains(e)).ToList();
                if (introduced.Count > 0)
                {
                    var suffix = introduced.Count > 1 ? $" (+{introduced.Count - 1} lỗi khác)" : string.Empty;
                    errors.Add($"Open XML validation: {introduced[0]}{suffix}");
                }
            }
        }
        catch (Exception ex)
        {
            errors.Add($"Open XML validation không chạy được: {ex.Message}");
        }

        return new VerificationReport(errors.Count == 0, errors, audit);
    }

    private static bool IsSymbolRun(StoryRun run, string? effectiveFont)
    {
        if (FontFacts.IsSymbolFont(effectiveFont)) return true;
        var rFonts = run.Run.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts");
        return FontFacts.HasSymbolSlot(rFonts) || StoryWalker.HasSymbolGlyph(run.Run);
    }

    private static List<string> Fingerprint(XDocument document)
    {
        var items = new List<string>();
        var root = document.Root;
        if (root is null) return items;

        var counts = new Dictionary<string, int>(StringComparer.Ordinal);
        void Count(string local) => counts[local] = counts.TryGetValue(local, out var c) ? c + 1 : 1;

        foreach (var element in root.Descendants())
        {
            var name = element.Name;
            if (name.Namespace != Ns.W) continue;
            switch (name.LocalName)
            {
                case "p": Count("p"); break;
                case "r": Count("r"); break;
                case "t": Count("t"); break;
                case "tbl": Count("tbl"); break;
                case "tr": Count("tr"); break;
                case "tc": Count("tc"); break;
                case "sdt": Count("sdt"); break;
                case "hyperlink": Count("hyperlink"); break;
                case "instrText": items.Add("instr:" + element.Value); break;
                case "fldSimple": items.Add("fldSimple:" + Attr(element, "instr")); break;
                case "bookmarkStart": items.Add($"bm:{Attr(element, "id")}:{Attr(element, "name")}"); break;
                case "bookmarkEnd": items.Add($"bme:{Attr(element, "id")}"); break;
                case "ins":
                case "del":
                case "moveFrom":
                case "moveTo":
                    items.Add($"{name.LocalName}:{Attr(element, "id")}:{Attr(element, "author")}:{Attr(element, "date")}");
                    break;
                case "delText": items.Add("delText:" + element.Value); break;
                case "sym": items.Add($"sym:{Attr(element, "font")}:{Attr(element, "char")}"); break;
            }
        }

        foreach (var pair in counts.OrderBy(p => p.Key, StringComparer.Ordinal))
        {
            items.Add($"count:{pair.Key}={pair.Value}");
        }
        return items;
    }

    private static string Attr(XElement element, string local) => (string?)element.Attribute(Ns.W + local) ?? string.Empty;

    private static string FirstDifference(List<string> left, List<string> right)
    {
        var max = Math.Max(left.Count, right.Count);
        for (var i = 0; i < max; i++)
        {
            var a = i < left.Count ? left[i] : "<hết>";
            var b = i < right.Count ? right[i] : "<hết>";
            if (!string.Equals(a, b, StringComparison.Ordinal))
            {
                return $"nguồn '{a}' ≠ kết quả '{b}'";
            }
        }
        return "khác";
    }
}
