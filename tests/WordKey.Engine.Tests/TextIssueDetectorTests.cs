using System.Text;
using WordKey.Engine.Codecs;
using WordKey.Engine.Detection;
using WordKey.Engine.Models;

namespace WordKey.Engine.Tests;

public class TextIssueDetectorTests
{
    [Theory]
    [InlineData("Invoice 2026-12-26", FontHint.Tcvn3)]
    [InlineData("BÁO CÁO 2026", FontHint.Tcvn3Heading)]
    [InlineData("Customer: Example Corp.", FontHint.Vni)]
    [InlineData("Email: billing@example.com — Phone: +84 24 3826 1234", FontHint.Vni)]
    [InlineData(" (Q4/2026)", FontHint.Vni)]
    [InlineData("Tổng: 1,250,000 VND", FontHint.Tcvn3)]
    public void Ascii_Or_Safe_Text_In_Legacy_Font_Is_Not_Decoded(string text, FontHint hint)
    {
        var result = TextIssueDetector.Detect(text, hint);
        Assert.Equal(IssueKind.None, result.Kind);
        Assert.Null(result.SuggestedText);
    }

    [Fact]
    public void Tcvn3_Hint_Decodes_Surface()
    {
        var result = TextIssueDetector.Detect("B¸o c¸o tæng kÕt c«ng t¸c chuyÓn ®æi sè n¨m 2026", FontHint.Tcvn3);
        Assert.Equal(IssueKind.Tcvn3, result.Kind);
        Assert.Equal("Báo cáo tổng kết công tác chuyển đổi số năm 2026", result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);
    }

    [Fact]
    public void VnTimeH_Hint_Restores_Uppercase()
    {
        var result = TextIssueDetector.Detect("CéNG HßA X· HéI CHñ NGHÜA VIÖT NAM", FontHint.Tcvn3Heading);
        Assert.Equal(IssueKind.VnTimeH, result.Kind);
        Assert.Equal("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);
    }

    [Fact]
    public void Vni_Hint_Decodes_Surface()
    {
        var result = TextIssueDetector.Detect("Tieáng Vieät", FontHint.Vni);
        Assert.Equal(IssueKind.Vni, result.Kind);
        Assert.Equal("Tiếng Việt", result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);
    }

    [Fact]
    public void Viscii_Hint_Decodes_Surface()
    {
        var result = TextIssueDetector.Detect("Tiªng Vi®t — Cµng hòa xã hµi chü nghîa Vi®t Nam", FontHint.Viscii);
        Assert.Equal(IssueKind.Viscii, result.Kind);
        Assert.Equal("Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam", result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);
    }

    [Theory]
    [InlineData("Tài liệu lưu hành nội bộ.")]
    [InlineData("Đoạn văn này đã đúng Unicode và không cần chuyển mã.")]
    [InlineData(" — Email: lienhe@example.vn")]
    public void Clean_Unicode_Text_Is_Not_Decoded_Even_With_Legacy_Font_Hint(string text)
    {
        var result = TextIssueDetector.Detect(text, FontHint.Tcvn3);
        Assert.Equal(IssueKind.None, result.Kind);
    }

    [Fact]
    public void Nfd_And_Scrambled_Combining_Marks_Become_Nfc()
    {
        const string clean = "Chương trình giáo dục phổ thông mới";
        var nfd = clean.Normalize(NormalizationForm.FormD);
        var result = TextIssueDetector.Detect(nfd, FontHint.None);
        Assert.Equal(IssueKind.Nfd, result.Kind);
        Assert.Equal(clean, result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);

        // Scrambled marks: "ệ" as e + circumflex + dot below.
        var scrambled = "Vie\u0323\u0302t";
        var result2 = TextIssueDetector.Detect(scrambled, FontHint.None);
        Assert.Equal(IssueKind.Nfd, result2.Kind);
        Assert.Equal("Việt", result2.SuggestedText);
    }

    [Theory]
    [InlineData("BÃ¡o cÃ¡o chuyá»ƒn Ä‘á»•i sá»‘", "Báo cáo chuyển đổi số")]
    [InlineData("Tiáº¿ng Viá»‡t â€” Cá»™ng hÃ²a xÃ£ há»™i chá»§ nghÄ©a Viá»‡t Nam", "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam")]
    [InlineData("Kiá»ƒm tra, rÃ\xa0 soÃ¡t vÃ\xa0 chuáº©n hÃ³a toÃ\xa0n bá»™ vÄƒn báº£n.", "Kiểm tra, rà soát và chuẩn hóa toàn bộ văn bản.")]
    [InlineData("ChÆ°Æ¡ng trÃ¬nh giÃ¡o dá»¥c phá»• thÃ´ng má»›i", "Chương trình giáo dục phổ thông mới")]
    public void Mojibake_Is_Undone_Without_Font_Hint(string mojibake, string expected)
    {
        var result = TextIssueDetector.Detect(mojibake, FontHint.None);
        Assert.Equal(IssueKind.MojibakeCp1252, result.Kind);
        Assert.Equal(expected, result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);
    }

    [Theory]
    [InlineData("BĂ¡o cĂ¡o tá»•ng káº¿t cĂ´ng tĂ¡c chuyá»ƒn Ä‘á»•i sá»‘ nÄƒm 2026", "Báo cáo tổng kết công tác chuyển đổi số năm 2026")]
    [InlineData("Cá»™ng hĂ²a xĂ£ há»™i chá»§ nghÄ©a Viá»‡t Nam", "Cộng hòa xã hội chủ nghĩa Việt Nam")]
    [InlineData("ChĂ\u00a0o má»«ng báº¡n Ä‘áº¿n vá»›i tĂ\u00a0i liá»‡u WordKey.", "Chào mừng bạn đến với tài liệu WordKey.")]
    public void Cp1258_Mojibake_Is_Undone_Without_Font_Hint(string mojibake, string expected)
    {
        var result = TextIssueDetector.Detect(mojibake, FontHint.None);
        Assert.Equal(IssueKind.MojibakeCp1258, result.Kind);
        Assert.Equal(expected, result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);
    }

    [Fact]
    public void Clean_Text_With_Dot_And_Breve_Is_Not_Mojibake()
    {
        var result = TextIssueDetector.Detect("Ăn cơm cùng gia đình.", FontHint.None);
        Assert.Equal(IssueKind.None, result.Kind);
    }

    [Theory]
    [InlineData("Tie^'ng Vie^.t", "Tiếng Việt")]
    [InlineData("Co^.ng ho`a xa~ ho^.i chu? nghi~a Vie^.t Nam", "Cộng hòa xã hội chủ nghĩa Việt Nam")]
    [InlineData("Cha`o mu+`ng ba.n dde^'n vo+'i ta`i lie^.u WordKey.", "Chào mừng bạn đến với tài liệu WordKey.")]
    [InlineData("So^' ddie^.n thoa.i: 024 3826 1234", "Số điện thoại: 024 3826 1234")]
    public void Viqr_Is_Detected_Without_Font_Hint(string surface, string expected)
    {
        var result = TextIssueDetector.Detect(surface, FontHint.None);
        Assert.Equal(IssueKind.Viqr, result.Kind);
        Assert.Equal(expected, result.SuggestedText);
        Assert.True(result.Confidence >= TextIssueDetector.AutoFixThreshold);
    }

    [Theory]
    [InlineData("Đoạn văn này đã đúng Unicode và không cần chuyển mã.")]
    [InlineData("Báo cáo tổng kết công tác chuyển đổi số năm 2026")]
    [InlineData("Notes: A1, B2, C3, a4, a5 are plan codes, not Vietnamese marks.")]
    [InlineData("Q4/2026")]
    [InlineData("Tài liệu lưu hành nội bộ.")]
    public void Clean_Text_Produces_No_Issue(string text)
    {
        var result = TextIssueDetector.Detect(text, FontHint.None);
        Assert.Equal(IssueKind.None, result.Kind);
    }

    [Fact]
    public void Legacy_Surface_Without_Font_Hint_Is_Flagged_For_Review()
    {
        // Without a legacy font hint several codecs decode a TCVN3 surface into
        // plausible Vietnamese, so the run must surface codec choices instead of guessing.
        var result = TextIssueDetector.Detect("B¸o c¸o tæng kÕt c«ng t¸c chuyÓn ®æi sè n¨m 2026", FontHint.None);
        Assert.Equal(IssueKind.Ambiguous, result.Kind);
        Assert.Null(result.SuggestedText);
        Assert.True(result.Alternatives.Count >= 2);
        Assert.Contains(result.Alternatives, a => a.Label == "TCVN3/ABC" && a.PreviewText == "Báo cáo tổng kết công tác chuyển đổi số năm 2026");

        // Explicitly choosing TCVN3 yields the correct NFC text.
        var decoded = VietnameseCodecs.Decode("B¸o c¸o tæng kÕt c«ng t¸c chuyÓn ®æi sè n¨m 2026", LegacyCodec.Tcvn3);
        Assert.Equal("Báo cáo tổng kết công tác chuyển đổi số năm 2026", decoded);
    }

    [Fact]
    public void AutoFixThreshold_Is_0_85()
    {
        Assert.Equal(0.85, TextIssueDetector.AutoFixThreshold);
    }
}
