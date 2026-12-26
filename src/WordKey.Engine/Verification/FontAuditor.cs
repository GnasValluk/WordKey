using System.Xml;
using System.Xml.Linq;
using WordKey.Engine.Detection;
using WordKey.Engine.Ooxml;

namespace WordKey.Engine.Verification;

/// <summary>Result of the font audit (mirrors tools/fixtures/validate_fixtures.py).</summary>
public sealed record FontAuditResult(
    bool Ok,
    IReadOnlyDictionary<string, int> NonTargetFonts,
    IReadOnlyDictionary<string, int> ExceptionFonts,
    IReadOnlyList<string> ThemeAttributes,
    IReadOnlyList<string> Errors,
    IReadOnlyDictionary<string, int> Contexts,
    IReadOnlyDictionary<string, string> ThemeSlots);

/// <summary>
/// Audits effective font declarations of a .docx. Exception fonts (math / symbol slots
/// and symbol bullets in numbering.xml) are counted separately from violations.
/// </summary>
public static class FontAuditor
{
    private const string NumberingContext = "numbering";

    public static FontAuditResult AuditDocx(string path, string targetFont = "Times New Roman", bool overrideExceptions = false)
    {
        var package = DocxPackage.Read(path);
        return Audit(package, targetFont, overrideExceptions);
    }

    internal static FontAuditResult Audit(
        DocxPackage package,
        string targetFont,
        bool overrideExceptions,
        IReadOnlyDictionary<string, byte[]>? replacements = null)
    {
        var errors = new List<string>();
        var nonTarget = new Dictionary<string, int>(StringComparer.Ordinal);
        var exceptionFonts = new Dictionary<string, int>(StringComparer.Ordinal);
        var themeAttributes = new List<string>();
        var contexts = new Dictionary<string, int>(StringComparer.Ordinal);
        var themeSlots = new Dictionary<string, string>(StringComparer.Ordinal);

        byte[]? Bytes(string name)
        {
            if (replacements is not null && replacements.TryGetValue(name, out var replaced)) return replaced;
            return package.GetBytes(name);
        }

        var names = package.Entries.Select(e => e.Name).Distinct(StringComparer.Ordinal).ToList();
        var fontParts = names
            .Where(n => PartNames.IsStory(n) || PartNames.IsStylePart(n) || PartNames.IsNumbering(n))
            .OrderBy(n => n, StringComparer.Ordinal)
            .ToList();

        foreach (var name in fontParts)
        {
            XDocument document;
            try
            {
                document = XmlUtil.Parse(Bytes(name)!);
            }
            catch (XmlException ex)
            {
                errors.Add($"{name}: XML parse failed: {ex.Message}");
                continue;
            }

            var isNumbering = PartNames.IsNumbering(name);
            var isStylesLike = PartNames.IsStylePart(name);
            AuditWordFonts(document, name, isNumbering, isStylesLike, targetFont, overrideExceptions, errors, nonTarget, exceptionFonts, themeAttributes, contexts);
        }

        foreach (var name in names.Where(PartNames.IsTheme).OrderBy(n => n, StringComparer.Ordinal))
        {
            try
            {
                AuditTheme(XmlUtil.Parse(Bytes(name)!), name, targetFont, errors, nonTarget, themeSlots);
            }
            catch (XmlException ex)
            {
                errors.Add($"{name}: XML parse failed: {ex.Message}");
            }
        }

        foreach (var name in names.Where(n => PartNames.IsStory(n) || PartNames.IsDrawing(n)).OrderBy(n => n, StringComparer.Ordinal))
        {
            try
            {
                AuditDrawingFonts(XmlUtil.Parse(Bytes(name)!), name, targetFont, errors, nonTarget);
            }
            catch (XmlException ex)
            {
                errors.Add($"{name}: XML parse failed: {ex.Message}");
            }
        }

        return new FontAuditResult(
            errors.Count == 0,
            nonTarget,
            exceptionFonts,
            themeAttributes,
            errors,
            contexts,
            themeSlots);
    }

    private static void AuditWordFonts(
        XDocument document,
        string partName,
        bool isNumbering,
        bool isStylesLike,
        string targetFont,
        bool overrideExceptions,
        List<string> errors,
        Dictionary<string, int> nonTarget,
        Dictionary<string, int> exceptionFonts,
        List<string> themeAttributes,
        Dictionary<string, int> contexts)
    {
        foreach (var rFonts in document.Descendants(Ns.W + "rFonts"))
        {
            var presentTheme = FontFacts.ThemeAttributes.Where(a => rFonts.Attribute(Ns.W + a) is not null).ToList();
            if (presentTheme.Count > 0)
            {
                themeAttributes.Add($"{partName}:{string.Join(',', presentTheme)}");
                errors.Add($"{partName}: theme font attributes still present ({string.Join(',', presentTheme)})");
            }

            var context = "normal";
            foreach (var ancestor in rFonts.Ancestors())
            {
                if (ancestor.Name == Ns.M + "oMath" || ancestor.Name == Ns.M + "oMathPara")
                {
                    context = "math";
                    break;
                }
                if (isNumbering && ancestor.Name == Ns.W + "lvl")
                {
                    context = NumberingContext;
                    break;
                }
            }

            if (!isNumbering && !isStylesLike && context == "normal" && FontFacts.HasSymbolSlot(rFonts))
            {
                context = "symbol";
            }
            if (isNumbering && FontFacts.HasSymbolSlot(rFonts))
            {
                context = "symbol";
            }

            contexts[context] = contexts.TryGetValue(context, out var count) ? count + 1 : 1;

            foreach (var slot in FontFacts.FontSlots)
            {
                var value = ((string?)rFonts.Attribute(Ns.W + slot) ?? string.Empty).Trim();
                if (context == "math")
                {
                    if (value.Length == 0) continue;
                    var allowed = overrideExceptions ? targetFont : FontFacts.CambriaMath;
                    if (!string.Equals(value, allowed, StringComparison.OrdinalIgnoreCase))
                    {
                        errors.Add($"{partName}: math slot {slot} uses '{value}'");
                    }
                    else if (!overrideExceptions)
                    {
                        Increment(exceptionFonts, FontFacts.CambriaMath);
                    }
                    continue;
                }

                if (context == "symbol")
                {
                    if (overrideExceptions)
                    {
                        if (value.Length == 0)
                        {
                            errors.Add($"{partName}: missing slot {slot}");
                        }
                        else if (!string.Equals(value, targetFont, StringComparison.Ordinal))
                        {
                            Increment(nonTarget, value);
                            errors.Add($"{partName}: symbol context slot {slot} still uses '{value}' with override enabled");
                        }
                        continue;
                    }

                    if (value.Length == 0) continue;
                    if (!FontFacts.IsSymbolFont(value))
                    {
                        errors.Add($"{partName}: non-symbol font '{value}' in symbol context");
                    }
                    else if (!isNumbering)
                    {
                        Increment(exceptionFonts, value);
                    }
                    continue;
                }

                // normal + numbering (non-symbol)
                if (value.Length == 0)
                {
                    errors.Add($"{partName}: missing slot {slot}");
                    continue;
                }
                if (!string.Equals(value, targetFont, StringComparison.Ordinal))
                {
                    Increment(nonTarget, value);
                    errors.Add($"{partName}: {context} slot {slot} uses '{value}'");
                }
            }
        }
    }

    private static void AuditTheme(
        XDocument document,
        string partName,
        string targetFont,
        List<string> errors,
        Dictionary<string, int> nonTarget,
        Dictionary<string, string> themeSlots)
    {
        var scheme = document.Descendants(Ns.A + "fontScheme").FirstOrDefault();
        foreach (var (groupName, shortName) in new[] { ("majorFont", "major"), ("minorFont", "minor") })
        {
            var group = scheme?.Element(Ns.A + groupName);
            foreach (var script in new[] { "latin", "ea", "cs" })
            {
                var face = (string?)group?.Element(Ns.A + script)?.Attribute("typeface");
                themeSlots[$"{shortName}/{script}"] = face ?? "<missing>";
                if (!string.Equals(face, targetFont, StringComparison.Ordinal))
                {
                    var key = $"theme:{shortName}:{script}={face ?? "<null>"}";
                    Increment(nonTarget, key);
                    errors.Add($"{partName}: theme {shortName}/{script} is '{face ?? "<null>"}'");
                }
            }
        }
    }

    private static void AuditDrawingFonts(
        XDocument document,
        string partName,
        string targetFont,
        List<string> errors,
        Dictionary<string, int> nonTarget)
    {
        foreach (var element in document.Descendants())
        {
            if (element.Name.Namespace != Ns.A) continue;
            var local = element.Name.LocalName;
            if (local is not ("latin" or "ea" or "cs" or "sym")) continue;
            var fact = (string?)element.Attribute("typeface") ?? string.Empty;
            if (string.Equals(fact, targetFont, StringComparison.Ordinal)) continue;
            Increment(nonTarget, $"a:{local}={fact}");
            errors.Add($"{partName}: a:{local} is '{fact}'");
        }
    }

    private static void Increment(Dictionary<string, int> map, string key)
    {
        map[key] = map.TryGetValue(key, out var count) ? count + 1 : 1;
    }
}
