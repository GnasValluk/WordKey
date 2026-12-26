using System.Xml.Linq;

namespace WordKey.Engine.Ooxml;

internal sealed record ThemeFontGroup(string? Latin, string? Ea, string? Cs);

/// <summary>Theme major/minor fonts read from word/theme/theme*.xml.</summary>
internal sealed class ThemeFonts
{
    public static readonly ThemeFonts Empty = new(new ThemeFontGroup(null, null, null), new ThemeFontGroup(null, null, null));

    public ThemeFonts(ThemeFontGroup major, ThemeFontGroup minor)
    {
        Major = major;
        Minor = minor;
    }

    public ThemeFontGroup Major { get; }

    public ThemeFontGroup Minor { get; }

    public static ThemeFonts FromDocument(XDocument? document)
    {
        var scheme = document?.Descendants(Ns.A + "fontScheme").FirstOrDefault();
        if (scheme is null) return Empty;
        return new ThemeFonts(ReadGroup(scheme.Element(Ns.A + "majorFont")), ReadGroup(scheme.Element(Ns.A + "minorFont")));
    }

    private static ThemeFontGroup ReadGroup(XElement? group)
    {
        if (group is null) return new ThemeFontGroup(null, null, null);
        string? Face(string local)
        {
            var value = (string?)group.Element(Ns.A + local)?.Attribute("typeface");
            return string.IsNullOrWhiteSpace(value) ? null : value;
        }
        return new ThemeFontGroup(Face("latin"), Face("ea"), Face("cs"));
    }

    /// <summary>Resolve a w:asciiTheme-like value (majorHAnsi, minorEastAsia, …) to a typeface.</summary>
    public string? ResolveThemeRef(string? themeRef)
    {
        if (string.IsNullOrWhiteSpace(themeRef)) return null;
        var value = themeRef.Trim();
        var isMajor = value.StartsWith("major", StringComparison.OrdinalIgnoreCase);
        var isMinor = value.StartsWith("minor", StringComparison.OrdinalIgnoreCase);
        if (!isMajor && !isMinor) return null;
        var group = isMajor ? Major : Minor;
        if (value.EndsWith("EastAsia", StringComparison.OrdinalIgnoreCase)) return FirstNonEmpty(group.Ea, group.Latin);
        if (value.EndsWith("Bidi", StringComparison.OrdinalIgnoreCase)) return FirstNonEmpty(group.Cs, group.Latin);
        return FirstNonEmpty(group.Latin, group.Ea);
    }

    private static string? FirstNonEmpty(params string?[] values) => values.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v));
}

/// <summary>Parsed w:rFonts attributes (concrete slots and theme references).</summary>
internal sealed class FontSpec
{
    public string? Ascii { get; private init; }
    public string? HAnsi { get; private init; }
    public string? EastAsia { get; private init; }
    public string? Cs { get; private init; }
    public string? AsciiTheme { get; private init; }
    public string? HAnsiTheme { get; private init; }
    public string? EastAsiaTheme { get; private init; }
    public string? CsTheme { get; private init; }

    public static FontSpec? From(XElement? rFonts)
    {
        if (rFonts is null) return null;
        string? Slot(string name) => NullIfEmpty((string?)rFonts.Attribute(Ns.W + name));
        return new FontSpec
        {
            Ascii = Slot("ascii"),
            HAnsi = Slot("hAnsi"),
            EastAsia = Slot("eastAsia"),
            Cs = Slot("cs"),
            AsciiTheme = Slot("asciiTheme"),
            HAnsiTheme = Slot("hAnsiTheme"),
            EastAsiaTheme = Slot("eastAsiaTheme"),
            CsTheme = Slot("cstheme"),
        };
    }

    public string? Resolve(ThemeFonts theme)
    {
        var candidates = new[]
        {
            Ascii,
            theme.ResolveThemeRef(AsciiTheme),
            HAnsi,
            theme.ResolveThemeRef(HAnsiTheme),
            EastAsia,
            theme.ResolveThemeRef(EastAsiaTheme),
            Cs,
            theme.ResolveThemeRef(CsTheme),
        };
        return candidates.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v));
    }

    private static string? NullIfEmpty(string? value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();
}

/// <summary>
/// Resolves the effective font of a run by walking the OOXML inheritance chain:
/// direct rFonts → character style → paragraph style → table style → docDefaults → theme.
/// Used for legacy-font hints; best effort (never required for font normalization).
/// </summary>
internal sealed class DocxFontContext
{
    private sealed class StyleDef
    {
        public string? BasedOn { get; init; }
        public FontSpec? Font { get; init; }
        public string? NumId { get; init; }
        public string? NumIlvl { get; init; }
        public Dictionary<string, FontSpec> ConditionalFonts { get; } = new(StringComparer.Ordinal);
    }

    private readonly Dictionary<string, StyleDef> _styles = new(StringComparer.Ordinal);
    private FontSpec? _docDefaults;
    private string? _defaultParagraphStyleId;
    private string? _defaultTableStyleId;
    private readonly ThemeFonts _theme;

    private DocxFontContext(ThemeFonts theme)
    {
        _theme = theme;
    }

    public ThemeFonts Theme => _theme;

    public static DocxFontContext Build(ThemeFonts theme, XDocument? styles)
    {
        var context = new DocxFontContext(theme);
        var root = styles?.Root;
        if (root is null) return context;

        var defaultsRfonts = root.Element(Ns.W + "docDefaults")?
            .Element(Ns.W + "rPrDefault")?
            .Element(Ns.W + "rPr")?
            .Element(Ns.W + "rFonts");
        context._docDefaults = FontSpec.From(defaultsRfonts);

        foreach (var style in root.Elements(Ns.W + "style"))
        {
            var styleId = (string?)style.Attribute(Ns.W + "styleId");
            if (string.IsNullOrEmpty(styleId)) continue;

            var definition = new StyleDef
            {
                BasedOn = NullIfEmpty((string?)style.Element(Ns.W + "basedOn")?.Attribute(Ns.W + "val")),
                Font = FontSpec.From(style.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts")),
                NumId = NullIfEmpty((string?)style.Element(Ns.W + "pPr")?
                    .Element(Ns.W + "numPr")?
                    .Element(Ns.W + "numId")?
                    .Attribute(Ns.W + "val")),
                NumIlvl = NullIfEmpty((string?)style.Element(Ns.W + "pPr")?
                    .Element(Ns.W + "numPr")?
                    .Element(Ns.W + "ilvl")?
                    .Attribute(Ns.W + "val")),
            };
            foreach (var conditional in style.Elements(Ns.W + "tblStylePr"))
            {
                var type = NullIfEmpty((string?)conditional.Attribute(Ns.W + "type"));
                var font = FontSpec.From(conditional.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts"));
                if (type is not null && font is not null)
                {
                    definition.ConditionalFonts[type] = font;
                }
            }
            context._styles[styleId] = definition;

            var styleType = (string?)style.Attribute(Ns.W + "type");
            var isDefault = IsOn((string?)style.Attribute(Ns.W + "default"));
            if (isDefault && string.Equals(styleType, "paragraph", StringComparison.Ordinal))
            {
                context._defaultParagraphStyleId = styleId;
            }
            else if (isDefault && string.Equals(styleType, "table", StringComparison.Ordinal))
            {
                context._defaultTableStyleId = styleId;
            }
        }
        return context;
    }

    public string? ResolveRunFont(XElement run)
    {
        var rPr = run.Element(Ns.W + "rPr");
        var font = ResolveFontSpec(FontSpec.From(rPr?.Element(Ns.W + "rFonts")));
        if (font is not null) return font;

        var runStyle = NullIfEmpty((string?)rPr?.Element(Ns.W + "rStyle")?.Attribute(Ns.W + "val"));
        font = ResolveStyleChainFont(runStyle);
        if (font is not null) return font;

        var paragraph = run.Ancestors(Ns.W + "p").FirstOrDefault();
        if (paragraph is not null)
        {
            font = ResolveParagraphStyleFont(paragraph);
            if (font is not null) return font;
            font = ResolveTableStyleFont(paragraph);
            if (font is not null) return font;
        }

        font = ResolveFontSpec(_docDefaults);
        if (font is not null) return font;
        return FirstNonEmpty(_theme.Minor.Latin, _theme.Minor.Ea, _theme.Major.Latin);
    }

    public string? ResolveParagraphMarkFont(XElement paragraph)
    {
        var pPr = paragraph.Element(Ns.W + "pPr");
        var font = ResolveFontSpec(FontSpec.From(pPr?.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts")));
        if (font is not null) return font;
        font = ResolveParagraphStyleFont(paragraph);
        if (font is not null) return font;
        font = ResolveTableStyleFont(paragraph);
        if (font is not null) return font;
        font = ResolveFontSpec(_docDefaults);
        if (font is not null) return font;
        return FirstNonEmpty(_theme.Minor.Latin, _theme.Minor.Ea, _theme.Major.Latin);
    }

    /// <summary>Effective numbering id of a paragraph (direct numPr → paragraph style chain).</summary>
    public string? EffectiveNumId(XElement paragraph) => EffectiveNumPr(paragraph)?.NumId;

    /// <summary>
    /// Effective (numId, ilvl) of a paragraph. Direct numPr wins for numId; a direct
    /// ilvl may refine an inherited style numId. numId "0" explicitly disables numbering.
    /// </summary>
    public (string NumId, string Ilvl)? EffectiveNumPr(XElement paragraph)
    {
        var pPr = paragraph.Element(Ns.W + "pPr");
        var directNumPr = pPr?.Element(Ns.W + "numPr");
        var directNum = NullIfEmpty((string?)directNumPr?.Element(Ns.W + "numId")?.Attribute(Ns.W + "val"));
        var directIlvl = NullIfEmpty((string?)directNumPr?.Element(Ns.W + "ilvl")?.Attribute(Ns.W + "val"));
        if (directNum is not null)
        {
            return directNum == "0" ? null : (directNum, directIlvl ?? "0");
        }

        var styleId = NullIfEmpty((string?)pPr?.Element(Ns.W + "pStyle")?.Attribute(Ns.W + "val")) ?? _defaultParagraphStyleId;
        string? styleIlvl = null;
        var guard = 0;
        while (styleId is not null && guard++ < 24 && _styles.TryGetValue(styleId, out var definition))
        {
            if (definition.NumId is not null)
            {
                if (definition.NumId == "0") return null;
                return (definition.NumId, directIlvl ?? definition.NumIlvl ?? styleIlvl ?? "0");
            }
            if (styleIlvl is null && definition.NumIlvl is not null)
            {
                styleIlvl = definition.NumIlvl;
            }
            styleId = definition.BasedOn;
        }
        return null;
    }

    private string? ResolveParagraphStyleFont(XElement paragraph)
    {
        var styleId = NullIfEmpty((string?)paragraph.Element(Ns.W + "pPr")?
            .Element(Ns.W + "pStyle")?
            .Attribute(Ns.W + "val")) ?? _defaultParagraphStyleId;
        return ResolveStyleChainFont(styleId);
    }

    private string? ResolveStyleChainFont(string? styleId)
    {
        var guard = 0;
        while (styleId is not null && guard++ < 24 && _styles.TryGetValue(styleId, out var definition))
        {
            var font = ResolveFontSpec(definition.Font);
            if (font is not null) return font;
            styleId = definition.BasedOn;
        }
        return null;
    }

    private string? ResolveTableStyleFont(XElement paragraph)
    {
        var table = paragraph.Ancestors(Ns.W + "tbl").FirstOrDefault();
        if (table is null) return null;
        var styleId = NullIfEmpty((string?)table.Element(Ns.W + "tblPr")?
            .Element(Ns.W + "tblStyle")?
            .Attribute(Ns.W + "val")) ?? _defaultTableStyleId;
        if (styleId is null) return null;

        // Conditional formatting (e.g. firstRow) wins over the table style base font.
        var conditionalKey = ResolveTableConditionalKey(table, paragraph);
        if (conditionalKey is not null &&
            _styles.TryGetValue(styleId, out var direct) &&
            direct.ConditionalFonts.TryGetValue(conditionalKey, out var conditionalFont))
        {
            var resolved = ResolveFontSpec(conditionalFont);
            if (resolved is not null) return resolved;
        }

        return ResolveStyleChainFont(styleId);
    }

    private static string? ResolveTableConditionalKey(XElement table, XElement paragraph)
    {
        var cell = paragraph.Ancestors(Ns.W + "tc").FirstOrDefault();
        var row = cell?.Ancestors(Ns.W + "tr").FirstOrDefault();
        if (row is null) return null;
        var firstRow = table.Elements(Ns.W + "tr").FirstOrDefault();
        return ReferenceEquals(firstRow, row) ? "firstRow" : null;
    }

    private string? ResolveFontSpec(FontSpec? spec) => spec?.Resolve(_theme);

    private static bool IsOn(string? value) => value is "1" or "true" or "on";

    private static string? NullIfEmpty(string? value) => string.IsNullOrWhiteSpace(value) ? null : value.Trim();

    private static string? FirstNonEmpty(params string?[] values) => values.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v));
}
