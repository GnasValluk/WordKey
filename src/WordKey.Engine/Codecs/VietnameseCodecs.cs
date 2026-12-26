using System.Collections.Frozen;
using System.Text;
using System.Text.Json;

namespace WordKey.Engine.Codecs;

/// <summary>
/// Vietnamese codec tables and reference conversions. The 134-entry mapping table
/// (tools/fixtures/vn_legacy_tables.json) is embedded in the assembly and is the
/// single source of truth for TCVN3/ABC, VNI, VISCII and VIQR.
/// </summary>
public static class VietnameseCodecs
{
    private const string ResourceName = "WordKey.Engine.vn_legacy_tables.json";
    private static readonly UTF8Encoding StrictUtf8 = new(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
    private static readonly Lazy<Tables> Data = new(LoadTables, LazyThreadSafetyMode.ExecutionAndPublication);

    private static readonly char?[] Cp1252High =
    {
        '\u20AC', null, '\u201A', '\u0192', '\u201E', '\u2026', '\u2020', '\u2021',
        '\u02C6', '\u2030', '\u0160', '\u2039', '\u0152', null, '\u017D', null,
        null, '\u2018', '\u2019', '\u201C', '\u201D', '\u2022', '\u2013', '\u2014',
        '\u02DC', '\u2122', '\u0161', '\u203A', '\u0153', null, '\u017E', '\u0178',
    };

    private static readonly FrozenDictionary<char, byte> Cp1252Reverse = BuildCp1252Reverse();

    /// <summary>All 134 precomposed Vietnamese letters (used by the scorer).</summary>
    public static IReadOnlySet<char> VietnameseLetters => Data.Value.VietnameseLetters;

    /// <summary>Number of entries loaded from the embedded mapping table.</summary>
    public static int TableEntryCount => Data.Value.EntryCount;

    private static FrozenDictionary<char, byte> BuildCp1252Reverse()
    {
        var map = new Dictionary<char, byte>();
        for (var i = 0; i < Cp1252High.Length; i++)
        {
            if (Cp1252High[i] is { } ch)
            {
                map[ch] = (byte)(0x80 + i);
            }
        }
        return map.ToFrozenDictionary();
    }

    private static Tables LoadTables()
    {
        using var stream = typeof(VietnameseCodecs).Assembly.GetManifestResourceStream(ResourceName)
            ?? throw new InvalidOperationException($"Embedded resource '{ResourceName}' was not found.");
        using var document = JsonDocument.Parse(stream);
        var entries = document.RootElement.GetProperty("entries");

        var encode = new Dictionary<LegacyCodec, Dictionary<char, string>>
        {
            [LegacyCodec.Tcvn3] = new(),
            [LegacyCodec.Vni] = new(),
            [LegacyCodec.Viscii] = new(),
            [LegacyCodec.Viqr] = new(),
        };
        var vietnameseLetters = new HashSet<char>();
        var count = 0;

        foreach (var entry in entries.EnumerateArray())
        {
            var ch = entry.GetProperty("char").GetString()![0];
            count++;
            vietnameseLetters.Add(ch);
            encode[LegacyCodec.Tcvn3][ch] = Surface(entry.GetProperty("tcvn3"));
            encode[LegacyCodec.Vni][ch] = Surface(entry.GetProperty("vni"));
            encode[LegacyCodec.Viscii][ch] = Surface(entry.GetProperty("viscii"));
            encode[LegacyCodec.Viqr][ch] = entry.GetProperty("viqr").GetString()!;
        }

        var decode = new Dictionary<LegacyCodec, (string Seq, char Ch)[]>();
        foreach (var (codec, map) in encode)
        {
            // Greedy longest-match; OrderByDescending is stable so ties keep table order.
            decode[codec] = map
                .Select(kv => (Seq: kv.Value, Ch: kv.Key))
                .OrderByDescending(pair => pair.Seq.Length)
                .ToArray();
        }

        return new Tables(encode, decode, vietnameseLetters.ToFrozenSet(), count);
    }

    private static string Surface(JsonElement bytes) =>
        string.Concat(bytes.EnumerateArray().Select(b => (char)b.GetInt32()));

    private static string Map(string text, LegacyCodec codec, bool encode)
    {
        var tables = Data.Value;
        if (encode)
        {
            text = NormalizeNfc(text);
            var map = tables.Encode[codec];
            var sb = new StringBuilder(text.Length + 8);
            foreach (var ch in text)
            {
                if (map.TryGetValue(ch, out var mapped))
                {
                    sb.Append(mapped);
                }
                else
                {
                    sb.Append(ch);
                }
            }
            return sb.ToString();
        }

        var sequences = tables.Decode[codec];
        var result = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length;)
        {
            var matched = false;
            foreach (var (seq, ch) in sequences)
            {
                if (i + seq.Length <= text.Length && string.CompareOrdinal(text, i, seq, 0, seq.Length) == 0)
                {
                    if (codec == LegacyCodec.Viqr && IsLiteralViqrPunctuation(text, i, seq))
                    {
                        // A sentence-ending '.' or '?' after a vowel is punctuation, not a
                        // dot-below / hook-above mark (e.g. "WordKey." must stay "WordKey.").
                        continue;
                    }
                    result.Append(ch);
                    i += seq.Length;
                    matched = true;
                    break;
                }
            }
            if (!matched)
            {
                result.Append(text[i]);
                i++;
            }
        }
        return NormalizeNfc(result.ToString());
    }

    private static bool IsLiteralViqrPunctuation(string text, int start, string seq)
    {
        var last = seq[^1];
        if (last is not ('.' or '?')) return false;
        // Only a marker at the very end of the run is treated as sentence punctuation:
        // "WordKey." stays "WordKey." and "dda^u?" stays "đâu?". Inside a run, '.' and '?'
        // after a vowel are dot-below / hook-above marks ("ba.n", "chu? nghi~a", "Tu+. do").
        return start + seq.Length - 1 == text.Length - 1;
    }

    public static string Encode(string text, LegacyCodec codec) => Map(text, codec, encode: true);

    /// <summary>Decode a legacy surface / VIQR string to Unicode NFC (greedy longest match).</summary>
    public static string Decode(string surface, LegacyCodec codec) => Map(surface, codec, encode: false);

    /// <summary>Encode lowercase text typed under a TCVN3 heading font (.VnTimeH).</summary>
    public static string EncodeVnTimeH(string lowerText)
    {
        var surface = Encode(lowerText.ToLowerInvariant(), LegacyCodec.Tcvn3);
        var sb = new StringBuilder(surface.Length);
        foreach (var ch in surface)
        {
            sb.Append(ch is >= 'a' and <= 'z' ? (char)(ch - 32) : ch);
        }
        return sb.ToString();
    }

    /// <summary>Decode a .VnTimeH heading surface: TCVN3 decode followed by uppercase.</summary>
    public static string DecodeVnTimeH(string surface) =>
        NormalizeNfc(Decode(surface, LegacyCodec.Tcvn3).ToUpperInvariant());

    public static string NormalizeNfc(string text) => text.IsNormalized(NormalizationForm.FormC)
        ? text
        : text.Normalize(NormalizationForm.FormC);

    public static string NormalizeNfd(string text) => text.IsNormalized(NormalizationForm.FormD)
        ? text
        : text.Normalize(NormalizationForm.FormD);

    /// <summary>UTF-8 text mis-read as Windows-1252 (the classic "Tiáº¿ng Viá»‡t" mojibake).</summary>
    public static string MojibakeFromUtf8Cp1252(string text)
    {
        var bytes = Encoding.UTF8.GetBytes(NormalizeNfc(text));
        var sb = new StringBuilder(bytes.Length);
        foreach (var b in bytes)
        {
            if (b is >= 0x80 and <= 0x9F)
            {
                var mapped = Cp1252High[b - 0x80] ?? throw new InvalidOperationException(
                    $"Byte 0x{b:X2} is not defined in Windows-1252.");
                sb.Append(mapped);
            }
            else
            {
                sb.Append((char)b);
            }
        }
        return sb.ToString();
    }

    /// <summary>
    /// Reverse mojibake: encode as Windows-1252 bytes, decode as strict UTF-8, NFC.
    /// Returns false when the text is not reversible CP1252 mojibake.
    /// </summary>
    public static bool TryUndoMojibakeCp1252(string text, out string decoded)
    {
        decoded = text;
        var bytes = new byte[text.Length];
        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];
            if (ch < 0x80)
            {
                bytes[i] = (byte)ch;
            }
            else if (ch >= 0xA0 && ch <= 0xFF)
            {
                bytes[i] = (byte)ch;
            }
            else if (Cp1252Reverse.TryGetValue(ch, out var b))
            {
                bytes[i] = b;
            }
            else
            {
                return false;
            }
        }

        string result;
        try
        {
            result = StrictUtf8.GetString(bytes);
        }
        catch (DecoderFallbackException)
        {
            return false;
        }

        decoded = NormalizeNfc(result);
        return true;
    }

    private sealed record Tables(
        Dictionary<LegacyCodec, Dictionary<char, string>> Encode,
        Dictionary<LegacyCodec, (string Seq, char Ch)[]> Decode,
        FrozenSet<char> VietnameseLetters,
        int EntryCount);
}
