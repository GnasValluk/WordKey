using System.Collections.Frozen;

namespace WordKey.Engine.Codecs;

/// <summary>
/// Lightweight heuristic that scores how much a string "looks like Vietnamese".
/// It is used to compare candidate decodings, not as a linguistic spell checker.
/// </summary>
public static class VietnameseScorer
{
    private static readonly FrozenSet<char> AllowedLetters = BuildAllowedLetters();

    private static FrozenSet<char> BuildAllowedLetters()
    {
        var set = new HashSet<char>();
        for (var c = 'a'; c <= 'z'; c++) set.Add(c);
        for (var c = 'A'; c <= 'Z'; c++) set.Add(c);
        foreach (var c in VietnameseCodecs.VietnameseLetters) set.Add(c);
        return set.ToFrozenSet();
    }

    /// <summary>
    /// Score in [0, 1]. ASCII-only text scores 0.55 (valid letters, no Vietnamese
    /// diacritics); text whose letters are all valid Vietnamese chars and that has a
    /// normal diacritic density scores 1.0; foreign/garbled letters are penalized.
    /// Diacritic density saturates at 10% of letters so naturally sparse Vietnamese
    /// sentences (e.g. only a few accented letters) are not penalized.
    /// </summary>
    public static double Score(string? text)
    {
        if (string.IsNullOrEmpty(text)) return 0;

        var letters = 0;
        var allowed = 0;
        var specific = 0;
        foreach (var ch in text)
        {
            if (!char.IsLetter(ch)) continue;
            letters++;
            if (AllowedLetters.Contains(ch))
            {
                allowed++;
                if (ch > 0x7F) specific++;
            }
        }

        if (letters == 0) return 0;
        var allowedRatio = (double)allowed / letters;
        var density = Math.Min(1.0, specific / (letters * 0.10));
        return allowedRatio * (0.55 + 0.45 * density);
    }

    /// <summary>
    /// True when every letter is a valid Vietnamese/ASCII letter and at least one
    /// Vietnamese-specific letter is present. Such text is already Unicode and must
    /// never be "decoded" just because the run still carries a legacy font name.
    /// </summary>
    public static bool IsLikelyCleanVietnamese(string? text)
    {
        if (string.IsNullOrEmpty(text)) return false;
        var letters = 0;
        var specific = 0;
        foreach (var ch in text)
        {
            if (!char.IsLetter(ch)) continue;
            letters++;
            if (!AllowedLetters.Contains(ch)) return false;
            if (ch > 0x7F) specific++;
        }
        return letters > 0 && specific > 0;
    }

    public static int CountVietnameseLetters(string? text)
    {
        if (string.IsNullOrEmpty(text)) return 0;
        var count = 0;
        foreach (var ch in text)
        {
            if (ch > 0x7F && AllowedLetters.Contains(ch)) count++;
        }
        return count;
    }

    public static bool IsAscii(string text)
    {
        foreach (var ch in text)
        {
            if (ch > 0x7F) return false;
        }
        return true;
    }
}
