using System.Xml.Linq;
using WordKey.Engine.Models;
using WordKey.Engine.Ooxml;

namespace WordKey.Engine.Detection;

/// <summary>
/// Counts the default exceptions that are preserved: OMML equations (Cambria Math),
/// symbol-font runs (w:sym / symbol font / PUA glyphs) and symbol bullet levels that
/// are actually used by the document (paragraph numPr → style chain → numbering).
/// </summary>
internal static class ExceptionCollector
{
    public const string KindEquation = "equation";
    public const string KindSymbolRun = "symbol-run";
    public const string KindNumberingBullet = "numbering-bullet";

    public static List<ExceptionSummary> Collect(DocxWorkspace workspace)
    {
        var counts = new Dictionary<(string Kind, string Font), int>();

        void Add(string kind, string font)
        {
            var key = (kind, font);
            counts[key] = counts.TryGetValue(key, out var count) ? count + 1 : 1;
        }

        var usedLevels = new HashSet<(string NumId, string Ilvl)>();
        foreach (var part in workspace.StoryParts)
        {
            var document = workspace.Xml[part];

            foreach (var math in document.Descendants(Ns.M + "oMath"))
            {
                if (math.Descendants(Ns.M + "r").Any())
                {
                    Add(KindEquation, FontFacts.CambriaMath);
                }
            }

            foreach (var paragraph in StoryWalker.Enumerate(part, document))
            {
                var numPr = workspace.FontContext.EffectiveNumPr(paragraph.Element);
                if (numPr is not null) usedLevels.Add(numPr.Value);

                foreach (var run in paragraph.Runs)
                {
                    var rFonts = run.Run.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts");
                    var hasSymbolGlyph = StoryWalker.HasSymbolGlyph(run.Run);
                    var hasSymbolFont = FontFacts.HasSymbolSlot(rFonts);
                    if (!hasSymbolGlyph && !hasSymbolFont) continue;
                    if (!hasSymbolGlyph && run.Text.Length == 0) continue;

                    var font = StoryWalker.SymbolRunFont(run.Run);
                    if (font is not null) Add(KindSymbolRun, font);
                }
            }
        }

        if (usedLevels.Count > 0 && workspace.Get(PartNames.Numbering) is { } numbering)
        {
            CollectUsedBulletFonts(numbering, usedLevels, Add);
        }

        return counts
            .OrderBy(kv => KindOrder(kv.Key.Kind))
            .ThenBy(kv => kv.Key.Font, StringComparer.OrdinalIgnoreCase)
            .Select(kv => new ExceptionSummary(kv.Key.Kind, kv.Key.Font, kv.Value))
            .ToList();
    }

    private sealed class LevelFonts
    {
        /// <summary>Symbol font per ilvl in the abstract definition (levels without one are absent).</summary>
        public Dictionary<string, string> Abstract { get; } = new(StringComparer.Ordinal);

        /// <summary>lvlOverride definitions: ilvl → symbol font (null when the override removes it).</summary>
        public Dictionary<string, string?> Overrides { get; } = new(StringComparer.Ordinal);
    }

    private static void CollectUsedBulletFonts(
        XDocument numbering,
        HashSet<(string NumId, string Ilvl)> usedLevels,
        Action<string, string> add)
    {
        var abstractLevels = new Dictionary<string, Dictionary<string, string>>(StringComparer.Ordinal);
        foreach (var abstractNum in numbering.Descendants(Ns.W + "abstractNum"))
        {
            var abstractId = (string?)abstractNum.Attribute(Ns.W + "abstractNumId");
            if (abstractId is null) continue;
            var levels = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var level in abstractNum.Elements(Ns.W + "lvl"))
            {
                var font = FontFacts.FirstSymbolFont(level.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts"));
                if (font is null) continue;
                var ilvl = (string?)level.Attribute(Ns.W + "ilvl") ?? "0";
                levels[ilvl] = font;
            }
            abstractLevels[abstractId] = levels;
        }

        var numDefs = new Dictionary<string, LevelFonts>(StringComparer.Ordinal);
        foreach (var num in numbering.Descendants(Ns.W + "num"))
        {
            var numId = (string?)num.Attribute(Ns.W + "numId");
            var abstractId = (string?)num.Element(Ns.W + "abstractNumId")?.Attribute(Ns.W + "val");
            if (numId is null || abstractId is null) continue;

            var def = new LevelFonts();
            if (abstractLevels.TryGetValue(abstractId, out var abstractFonts))
            {
                foreach (var pair in abstractFonts) def.Abstract[pair.Key] = pair.Value;
            }
            foreach (var lvlOverride in num.Elements(Ns.W + "lvlOverride"))
            {
                var level = lvlOverride.Element(Ns.W + "lvl");
                if (level is null) continue;
                var ilvl = (string?)lvlOverride.Attribute(Ns.W + "ilvl")
                    ?? (string?)level.Attribute(Ns.W + "ilvl")
                    ?? "0";
                def.Overrides[ilvl] = FontFacts.FirstSymbolFont(level.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts"));
            }
            numDefs[numId] = def;
        }

        foreach (var (numId, ilvl) in usedLevels)
        {
            if (!numDefs.TryGetValue(numId, out var def)) continue;
            string? font;
            if (def.Overrides.TryGetValue(ilvl, out var overrideFont))
            {
                font = overrideFont;
            }
            else
            {
                def.Abstract.TryGetValue(ilvl, out font);
            }
            if (font is not null) add(KindNumberingBullet, font);
        }
    }

    private static int KindOrder(string kind) => kind switch
    {
        KindEquation => 0,
        KindSymbolRun => 1,
        KindNumberingBullet => 2,
        _ => 3,
    };
}
