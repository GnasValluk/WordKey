using System.Xml.Linq;
using WordKey.Engine.Ooxml;

namespace WordKey.Engine.Detection;

/// <summary>Legacy encoding implied by a font name (hint only, never proof).</summary>
public enum FontHint
{
    None,
    Tcvn3,
    Tcvn3Heading,
    Vni,
    Viscii,
}

/// <summary>Font-name facts shared by detection, normalization and verification.</summary>
public static class FontFacts
{
    public const string CambriaMath = "Cambria Math";

    /// <summary>The four Word font slots carried by w:rFonts.</summary>
    public static readonly string[] FontSlots = { "ascii", "hAnsi", "eastAsia", "cs" };

    /// <summary>The four DrawingML typeface elements.</summary>
    public static readonly string[] DrawingFontElements = { "latin", "ea", "cs", "sym" };

    /// <summary>The four theme attributes on w:rFonts.</summary>
    public static readonly string[] ThemeAttributes = { "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme" };

    public static readonly IReadOnlyList<string> SymbolFontNames = new[]
    {
        "Wingdings",
        "Wingdings 2",
        "Wingdings 3",
        "Webdings",
        "Symbol",
        "Marlett",
        "MT Extra",
    };

    private static readonly HashSet<string> SymbolFonts = new(SymbolFontNames, StringComparer.OrdinalIgnoreCase);

    public static bool IsSymbolFont(string? fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName)) return false;
        return SymbolFonts.Contains(fontName.Trim());
    }

    /// <summary>True when any w:rFonts slot declares a symbol font.</summary>
    public static bool HasSymbolSlot(XElement? rFonts)
    {
        if (rFonts is null) return false;
        foreach (var slot in FontSlots)
        {
            if (IsSymbolFont((string?)rFonts.Attribute(Ns.W + slot))) return true;
        }
        return false;
    }

    /// <summary>First symbol font declared on w:rFonts (ascii, hAnsi, eastAsia, cs order).</summary>
    public static string? FirstSymbolFont(XElement? rFonts)
    {
        if (rFonts is null) return null;
        foreach (var slot in FontSlots)
        {
            var value = (string?)rFonts.Attribute(Ns.W + slot);
            if (IsSymbolFont(value)) return value!.Trim();
        }
        return null;
    }

    /// <summary>Classify a font name as a legacy-font hint.</summary>
    public static FontHint ClassifyHint(string? fontName)
    {
        if (string.IsNullOrWhiteSpace(fontName)) return FontHint.None;
        var name = fontName.Trim().ToLowerInvariant();
        if (name.StartsWith("vni-", StringComparison.Ordinal) || name.StartsWith("vni ", StringComparison.Ordinal) || name == "vni")
        {
            return FontHint.Vni;
        }
        if (name.StartsWith("viscii", StringComparison.Ordinal))
        {
            return FontHint.Viscii;
        }
        if (IsAbcFamily(name))
        {
            return name.EndsWith('h') ? FontHint.Tcvn3Heading : FontHint.Tcvn3;
        }
        return FontHint.None;
    }

    public static bool IsAbcFamily(string lowerName)
    {
        if (lowerName.StartsWith(".vn", StringComparison.Ordinal)) return true;
        if (lowerName.StartsWith("vn", StringComparison.Ordinal) &&
            (lowerName.Contains("time", StringComparison.Ordinal) ||
             lowerName.Contains("arial", StringComparison.Ordinal) ||
             lowerName.Contains("courier", StringComparison.Ordinal) ||
             lowerName.Contains("helvet", StringComparison.Ordinal) ||
             lowerName.Contains("tahoma", StringComparison.Ordinal)))
        {
            return true;
        }
        return false;
    }
}
