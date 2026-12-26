using System.Xml.Linq;
using WordKey.Engine.Detection;
using WordKey.Engine.Ooxml;

namespace WordKey.Engine.Normalization;

/// <summary>Counters collected while planning/applying font normalization.</summary>
internal sealed class FontChangeStats
{
    public int DeclarationsChanged;

    public Dictionary<string, int> SourceFontCounts { get; } = new(StringComparer.OrdinalIgnoreCase);

    public int SymbolDeclarationsPreserved;

    public int NumberingSymbolPreserved;

    public IReadOnlyList<string> SourceFonts => SourceFontCounts
        .OrderByDescending(kv => kv.Value)
        .ThenBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase)
        .Select(kv => kv.Key)
        .ToList();

    public void AddSourceFont(string? font)
    {
        if (string.IsNullOrWhiteSpace(font)) return;
        var key = font.Trim();
        if (key.Equals(FontFacts.CambriaMath, StringComparison.OrdinalIgnoreCase) || FontFacts.IsSymbolFont(key)) return;
        SourceFontCounts[key] = SourceFontCounts.TryGetValue(key, out var count) ? count + 1 : 1;
    }
}

/// <summary>
/// Font normalization rules for every OOXML part. The same code is used to plan
/// (analyze) and to apply (fix) so the reported numbers always match the fix.
/// Exceptions (OMML math → Cambria Math, symbol-font runs and symbol bullet levels)
/// are preserved unless <c>overrideExceptions</c> is set.
/// </summary>
internal static class FontNormalizer
{
    public static void NormalizeStoryPart(XDocument document, string targetFont, bool overrideExceptions, FontChangeStats stats)
    {
        foreach (var rFonts in document.Descendants(Ns.W + "rFonts").ToList())
        {
            if (IsInsideMath(rFonts))
            {
                // Math always uses Cambria Math on all four slots (unless the opt-in
                // override rewrites exceptions to the target font as well).
                NormalizeRFonts(rFonts, overrideExceptions ? targetFont : FontFacts.CambriaMath, stats);
                continue;
            }

            if (!overrideExceptions && FontFacts.HasSymbolSlot(rFonts))
            {
                stats.SymbolDeclarationsPreserved++;
                continue;
            }

            NormalizeRFonts(rFonts, targetFont, stats);
        }

        NormalizeDrawingFonts(document, targetFont, stats);
    }

    public static void NormalizeStylesPart(XDocument document, string targetFont, FontChangeStats stats)
    {
        foreach (var rFonts in document.Descendants(Ns.W + "rFonts").ToList())
        {
            NormalizeRFonts(rFonts, targetFont, stats);
        }
    }

    public static void NormalizeNumberingPart(XDocument document, string targetFont, bool overrideExceptions, FontChangeStats stats)
    {
        foreach (var level in document.Descendants(Ns.W + "lvl").ToList())
        {
            var rFonts = level.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts");
            if (rFonts is null) continue;

            if (!overrideExceptions && FontFacts.HasSymbolSlot(rFonts))
            {
                stats.NumberingSymbolPreserved++;
                continue;
            }
            NormalizeRFonts(rFonts, targetFont, stats);
        }
    }

    public static void NormalizeThemePart(XDocument document, string targetFont, FontChangeStats stats)
    {
        foreach (var scheme in document.Descendants(Ns.A + "fontScheme").ToList())
        {
            SetThemeGroup(scheme.Element(Ns.A + "majorFont"), targetFont, stats);
            SetThemeGroup(scheme.Element(Ns.A + "minorFont"), targetFont, stats);
        }
    }

    public static void NormalizeDrawingFonts(XDocument document, string targetFont, FontChangeStats stats)
    {
        foreach (var element in document.Descendants())
        {
            if (element.Name.Namespace != Ns.A) continue;
            var local = element.Name.LocalName;
            if (local is not ("latin" or "ea" or "cs" or "sym")) continue;

            var current = (string?)element.Attribute("typeface");
            if (string.Equals(current, targetFont, StringComparison.Ordinal)) continue;
            if (!string.IsNullOrWhiteSpace(current)) stats.AddSourceFont(current);
            element.SetAttributeValue("typeface", targetFont);
            stats.DeclarationsChanged++;
        }
    }

    public static bool IsInsideMath(XElement element)
    {
        foreach (var ancestor in element.Ancestors())
        {
            if (ancestor.Name == Ns.M + "oMath" || ancestor.Name == Ns.M + "oMathPara") return true;
        }
        return false;
    }

    private static bool NormalizeRFonts(XElement rFonts, string font, FontChangeStats stats)
    {
        var changed = false;
        foreach (var attr in FontFacts.ThemeAttributes)
        {
            var name = Ns.W + attr;
            if (rFonts.Attribute(name) is not null)
            {
                rFonts.SetAttributeValue(name, null);
                changed = true;
            }
        }

        var trackSource = !string.Equals(font, FontFacts.CambriaMath, StringComparison.OrdinalIgnoreCase);
        foreach (var slot in FontFacts.FontSlots)
        {
            var name = Ns.W + slot;
            var current = (string?)rFonts.Attribute(name);
            if (string.Equals(current, font, StringComparison.Ordinal)) continue;
            if (trackSource && !string.IsNullOrWhiteSpace(current)) stats.AddSourceFont(current);
            rFonts.SetAttributeValue(name, font);
            changed = true;
        }

        if (changed) stats.DeclarationsChanged++;
        return changed;
    }

    private static void SetThemeGroup(XElement? group, string targetFont, FontChangeStats stats)
    {
        if (group is null) return;
        foreach (var script in new[] { "latin", "ea", "cs" })
        {
            SetThemeTypeface(group, script, targetFont, stats);
        }
    }

    private static void SetThemeTypeface(XElement group, string local, string targetFont, FontChangeStats stats)
    {
        var element = group.Element(Ns.A + local);
        if (element is null)
        {
            element = new XElement(Ns.A + local, new XAttribute("typeface", targetFont));
            var firstFont = group.Element(Ns.A + "font");
            if (local == "latin")
            {
                group.AddFirst(element);
            }
            else if (firstFont is not null)
            {
                firstFont.AddBeforeSelf(element);
            }
            else
            {
                group.Add(element);
            }
            stats.DeclarationsChanged++;
            return;
        }

        var current = (string?)element.Attribute("typeface");
        if (string.Equals(current, targetFont, StringComparison.Ordinal)) return;
        if (!string.IsNullOrWhiteSpace(current)) stats.AddSourceFont(current);
        element.SetAttributeValue("typeface", targetFont);
        stats.DeclarationsChanged++;
    }
}
