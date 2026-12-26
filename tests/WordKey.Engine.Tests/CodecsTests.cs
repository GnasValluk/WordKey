using System.Text;
using WordKey.Engine.Codecs;

namespace WordKey.Engine.Tests;

public class CodecsTests
{
    public static IEnumerable<object[]> CodecSamples()
    {
        var samples = new[]
        {
            "Tiếng Việt",
            "Cộng hòa xã hội chủ nghĩa Việt Nam",
            "Độc lập – Tự do – Hạnh phúc",
            "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
        };
        foreach (var codec in new[] { LegacyCodec.Tcvn3, LegacyCodec.Vni, LegacyCodec.Viscii, LegacyCodec.Viqr })
        {
            foreach (var sample in samples)
            {
                yield return new object[] { codec, sample };
            }
        }
    }

    [Fact]
    public void Table_Has_134_Vietnamese_Letters()
    {
        Assert.Equal(134, VietnameseCodecs.TableEntryCount);
        Assert.Equal(134, VietnameseCodecs.VietnameseLetters.Count);
    }

    [Theory]
    [MemberData(nameof(CodecSamples))]
    public void Encode_Then_Decode_RoundTrips(LegacyCodec codec, string sample)
    {
        var encoded = VietnameseCodecs.Encode(sample, codec);
        Assert.Equal(sample, VietnameseCodecs.Decode(encoded, codec));
    }

    [Fact]
    public void Tcvn3_Known_Vector()
    {
        const string unicode = "Báo cáo tổng kết công tác chuyển đổi số năm 2026";
        const string surface = "B¸o c¸o tæng kÕt c«ng t¸c chuyÓn ®æi sè n¨m 2026";
        Assert.Equal(surface, VietnameseCodecs.Encode(unicode, LegacyCodec.Tcvn3));
        Assert.Equal(unicode, VietnameseCodecs.Decode(surface, LegacyCodec.Tcvn3));
        Assert.Equal("TiÕng ViÖt", VietnameseCodecs.Encode("Tiếng Việt", LegacyCodec.Tcvn3));
    }

    [Fact]
    public void Vni_Known_Vector()
    {
        const string unicode = "Báo cáo tổng kết công tác chuyển đổi số năm 2026";
        const string surface = "Baùo caùo toång keát coâng taùc chuyeån ñoåi soá naêm 2026";
        Assert.Equal(surface, VietnameseCodecs.Encode(unicode, LegacyCodec.Vni));
        Assert.Equal(unicode, VietnameseCodecs.Decode(surface, LegacyCodec.Vni));
        Assert.Equal("Tieáng Vieät", VietnameseCodecs.Encode("Tiếng Việt", LegacyCodec.Vni));
    }

    [Fact]
    public void Viscii_Known_Vector()
    {
        const string unicode = "Báo cáo tổng kết công tác chuyển đổi số năm 2026";
        const string surface = "Báo cáo t±ng kªt công tác chuy¬n ð±i s¯ nåm 2026";
        Assert.Equal(surface, VietnameseCodecs.Encode(unicode, LegacyCodec.Viscii));
        Assert.Equal(unicode, VietnameseCodecs.Decode(surface, LegacyCodec.Viscii));
        Assert.Equal("Tiªng Vi®t", VietnameseCodecs.Encode("Tiếng Việt", LegacyCodec.Viscii));
    }

    [Fact]
    public void Viqr_Known_Vectors()
    {
        Assert.Equal("Tie^'ng Vie^.t", VietnameseCodecs.Encode("Tiếng Việt", LegacyCodec.Viqr));
        Assert.Equal("Tiếng Việt", VietnameseCodecs.Decode("Tie^'ng Vie^.t", LegacyCodec.Viqr));
        Assert.Equal(
            "Co^.ng ho`a xa~ ho^.i chu? nghi~a Vie^.t Nam",
            VietnameseCodecs.Encode("Cộng hòa xã hội chủ nghĩa Việt Nam", LegacyCodec.Viqr));
        Assert.Equal(
            "Cộng hòa xã hội chủ nghĩa Việt Nam",
            VietnameseCodecs.Decode("Co^.ng ho`a xa~ ho^.i chu? nghi~a Vie^.t Nam", LegacyCodec.Viqr));
    }

    [Fact]
    public void Viqr_Decode_Keeps_Sentence_Ending_Punctuation()
    {
        const string sentence = "Chào mừng bạn đến với tài liệu WordKey.";
        var surface = VietnameseCodecs.Encode(sentence, LegacyCodec.Viqr);
        Assert.Equal("Cha`o mu+`ng ba.n dde^'n vo+'i ta`i lie^.u WordKey.", surface);
        Assert.Equal(sentence, VietnameseCodecs.Decode(surface, LegacyCodec.Viqr));

        // '.' followed by whitespace is punctuation; '.' followed by a letter is dot-below.
        Assert.Equal("Chào bạn. Thoại", VietnameseCodecs.Decode("Cha`o ba.n. Thoa.i", LegacyCodec.Viqr));
        Assert.Equal(
            "Số điện thoại: 024 3826 1234",
            VietnameseCodecs.Decode("So^' ddie^.n thoa.i: 024 3826 1234", LegacyCodec.Viqr));

        // Trailing '?' is a question mark; medial '?' is hook-above.
        Assert.Equal("chủ nghĩa", VietnameseCodecs.Decode("chu? nghi~a", LegacyCodec.Viqr));
        Assert.Equal("Đi đâu?", VietnameseCodecs.Decode("DDi dda^u?", LegacyCodec.Viqr));
    }

    [Fact]
    public void VnTimeH_RoundTrip()
    {
        const string lower = "cộng hòa xã hội chủ nghĩa việt nam";
        const string surface = "CéNG HßA X· HéI CHñ NGHÜA VIÖT NAM";
        Assert.Equal(surface, VietnameseCodecs.EncodeVnTimeH(lower));
        Assert.Equal("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", VietnameseCodecs.DecodeVnTimeH(surface));
        Assert.Equal("CéNG HßA X· HéI CHñ NGHÜA VIÖT NAM", VietnameseCodecs.EncodeVnTimeH("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM".ToLowerInvariant()));
    }

    [Fact]
    public void Nfc_Nfd_And_Scrambled_Combining_Order()
    {
        const string sample = "Tiếng Việt — Độc lập – Tự do – Hạnh phúc";
        var nfd = VietnameseCodecs.NormalizeNfd(sample);
        Assert.NotEqual(sample, nfd);
        Assert.False(nfd.IsNormalized(NormalizationForm.FormC));
        Assert.Equal(sample, VietnameseCodecs.NormalizeNfc(nfd));
        Assert.Equal(sample, VietnameseCodecs.NormalizeNfc(VietnameseCodecs.NormalizeNfc(sample)));

        // "ệ" with the two marks in non-canonical order (circumflex before dot below).
        Assert.Equal("ệ", VietnameseCodecs.NormalizeNfc("e\u0302\u0323"));

        // Scrambled combining order used by fixture 05 must normalize back to NFC.
        var scrambled = ScrambleCombiningOrder("Chương trình giáo dục phổ thông mới");
        Assert.NotEqual("Chương trình giáo dục phổ thông mới", scrambled);
        Assert.False(scrambled.IsNormalized(NormalizationForm.FormC));
        Assert.Equal("Chương trình giáo dục phổ thông mới", VietnameseCodecs.NormalizeNfc(scrambled));
    }

    [Fact]
    public void Mojibake_RoundTrips_And_Undo_Rejects_Clean_Text()
    {
        const string clean = "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam";
        const string mojibake = "Tiáº¿ng Viá»‡t â€” Cá»™ng hÃ²a xÃ£ há»™i chá»§ nghÄ©a Viá»‡t Nam";
        Assert.Equal(mojibake, VietnameseCodecs.MojibakeFromUtf8Cp1252(clean));
        Assert.True(VietnameseCodecs.TryUndoMojibakeCp1252(mojibake, out var undone));
        Assert.Equal(clean, undone);

        Assert.True(VietnameseCodecs.TryUndoMojibakeCp1252("ChÆ°Æ¡ng trÃ¬nh giÃ¡o dá»¥c phá»• thÃ´ng má»›i", out var undone2));
        Assert.Equal("Chương trình giáo dục phổ thông mới", undone2);

        Assert.False(VietnameseCodecs.TryUndoMojibakeCp1252("Báo cáo tổng kết", out _));
        Assert.False(VietnameseCodecs.TryUndoMojibakeCp1252(clean, out _));
    }

    [Fact]
    public void Cp1258_Mojibake_RoundTrips_And_Is_Distinct_From_Cp1252()
    {
        const string clean = "Báo cáo tổng kết công tác chuyển đổi số năm 2026";
        const string surface = "BĂ¡o cĂ¡o tá»•ng káº¿t cĂ´ng tĂ¡c chuyá»ƒn Ä‘á»•i sá»‘ nÄƒm 2026";
        Assert.Equal(surface, VietnameseCodecs.MojibakeFromUtf8Cp1258(clean));
        Assert.True(VietnameseCodecs.TryUndoMojibakeCp1258(surface, out var undone));
        Assert.Equal(clean, undone);

        // Same prose under CP1252 produces the classic "Ã" surface instead.
        var cp1252Surface = VietnameseCodecs.MojibakeFromUtf8Cp1252(clean);
        Assert.Contains("Ã", cp1252Surface);
        Assert.NotEqual(surface, cp1252Surface);
        Assert.False(VietnameseCodecs.TryUndoMojibakeCp1258(cp1252Surface, out _));
        Assert.False(VietnameseCodecs.TryUndoMojibakeCp1252(surface, out _));
        Assert.True(VietnameseCodecs.TryUndoMojibakeCp1252(cp1252Surface, out var undone1252));
        Assert.Equal(clean, undone1252);

        // Shared subset (no C3/CC/D0/D2/D5/DD/DE/E3/EC/F0/F2/F5/FD/FE bytes): both agree.
        const string shared = "Tiếng Việt";
        var shared1258 = VietnameseCodecs.MojibakeFromUtf8Cp1258(shared);
        Assert.Equal(VietnameseCodecs.MojibakeFromUtf8Cp1252(shared), shared1258);
        Assert.True(VietnameseCodecs.TryUndoMojibakeCp1258(shared1258, out var sharedUndone));
        Assert.Equal(shared, sharedUndone);

        // Clean Vietnamese and CP1258-mojibake-unsafe characters are rejected.
        Assert.False(VietnameseCodecs.TryUndoMojibakeCp1258("Báo cáo tổng kết", out _));
        Assert.False(VietnameseCodecs.TryUndoMojibakeCp1258(shared, out _));
        Assert.Throws<InvalidOperationException>(() => VietnameseCodecs.MojibakeFromUtf8Cp1258("Độc lập"));
    }

    private static string ScrambleCombiningOrder(string text)
    {
        var sb = new StringBuilder();
        foreach (var ch in text.Normalize(NormalizationForm.FormC))
        {
            var parts = ch.ToString().Normalize(NormalizationForm.FormD);
            if (parts.Length > 2)
            {
                // In NFD the dot-below mark (U+0323) precedes the circumflex/breve/horn
                // marks; reversing puts them out of canonical order.
                var marks = parts.Skip(1).ToList();
                if (marks[0] == '\u0323')
                {
                    marks.Reverse();
                    sb.Append(parts[0]).Append(string.Concat(marks));
                    continue;
                }
            }
            sb.Append(parts);
        }
        return sb.ToString();
    }
}
