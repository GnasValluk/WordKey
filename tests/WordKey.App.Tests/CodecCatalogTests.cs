using WordKey.App.ViewModels;
using WordKey.Engine.Models;

namespace WordKey.App.Tests;

public class CodecCatalogTests
{
    [Fact]
    public void ConcreteCodecs_RoundTrip_Through_PreviewLabels()
    {
        foreach (var codec in CodecCatalog.ConcreteCodecs)
        {
            var label = CodecCatalog.PreviewLabel(codec);
            Assert.Equal(codec, CodecCatalog.KindFromPreviewLabel(label));
        }
    }

    [Fact]
    public void ConcreteCodecs_Do_Not_Contain_Pseudo_States()
    {
        Assert.DoesNotContain(IssueKind.None, CodecCatalog.ConcreteCodecs);
        Assert.DoesNotContain(IssueKind.Ambiguous, CodecCatalog.ConcreteCodecs);
        Assert.Equal(7, CodecCatalog.ConcreteCodecs.Length);
    }

    [Fact]
    public void ExceptionLine_Uses_Vietnamese_Units()
    {
        Assert.Equal("2 công thức (Cambria Math)", CodecCatalog.ExceptionLine(new ExceptionSummary("equation", "Cambria Math", 2)));
        Assert.Equal("3 ký hiệu (Wingdings)", CodecCatalog.ExceptionLine(new ExceptionSummary("symbol-run", "Wingdings", 3)));
        Assert.Equal("1 ký hiệu đầu dòng (Symbol)", CodecCatalog.ExceptionLine(new ExceptionSummary("numbering-bullet", "Symbol", 1)));
    }

    [Fact]
    public void Location_And_PartDisplay_Are_Vietnamese()
    {
        var issue = new RunIssue(
            "word/header1.xml", 2, 0, IssueKind.Tcvn3, ".VnTime", 0.98, "x", "y", Array.Empty<CodecPreview>());
        Assert.Equal("Đầu trang · đoạn 3", CodecCatalog.Location(issue));
        Assert.Equal("Nội dung · đoạn 1", CodecCatalog.Location(issue with { PartName = "word/document.xml", ParagraphIndex = 0 }));
        Assert.Equal("Chân trang · đoạn 1", CodecCatalog.Location(issue with { PartName = "word/footer2.xml", ParagraphIndex = 0 }));
    }

    [Fact]
    public void ConfidenceText_Is_Invariant_And_Has_Words()
    {
        Assert.Equal("0.62", CodecCatalog.ConfidenceText(0.62));
        Assert.Equal("0.62 · thấp", CodecCatalog.ConfidenceWithWord(0.62));
        Assert.Equal("0.90 · vừa", CodecCatalog.ConfidenceWithWord(0.90));
        Assert.Equal("0.98 · cao", CodecCatalog.ConfidenceWithWord(0.98));
    }

    [Fact]
    public void ErrorMessages_Cover_Key_Codes()
    {
        var doc = ErrorMessages.Describe(WordKey.Engine.WordKeyErrorCode.UnsupportedFormat, @"C:\tmp\BaoCao.docm");
        Assert.Equal("Không hỗ trợ .docm", doc.Title);
        Assert.Equal("Bản này chỉ hỗ trợ .docx và .doc. Không xử lý tệp .docm.", doc.Detail);
        Assert.False(doc.Retryable);

        var generic = ErrorMessages.Describe(WordKey.Engine.WordKeyErrorCode.UnsupportedFormat, @"C:\tmp\a.bin");
        Assert.Equal("Không hỗ trợ tệp này", generic.Title);
        Assert.Equal("Chỉ hỗ trợ tệp .docx và .doc.", generic.Detail);
        Assert.False(generic.Retryable);

        var noWord = ErrorMessages.Describe(WordKey.Engine.WordKeyErrorCode.ConverterUnavailable, @"C:\tmp\a.doc");
        Assert.Equal("Cần Microsoft Word để chuyển .doc", noWord.Title);
        Assert.False(noWord.Retryable);

        var convertFailed = ErrorMessages.Describe(WordKey.Engine.WordKeyErrorCode.ConversionFailed, @"C:\tmp\a.doc");
        Assert.Equal("Không chuyển được tệp .doc", convertFailed.Title);
        Assert.True(convertFailed.Retryable);

        var legacyMacro = ErrorMessages.Describe(
            new WordKey.Engine.WordKeyException(
                WordKey.Engine.WordKeyErrorCode.UnsupportedFormat,
                "Tệp có macro (.doc). Lưu tệp không có macro thành .docx trong Word rồi thử lại.",
                @"C:\tmp\a.doc"),
            @"C:\tmp\a.doc");
        Assert.Equal("Tệp có macro (.doc)", legacyMacro.Title);
        Assert.Contains("macro", legacyMacro.Detail);
        Assert.False(legacyMacro.Retryable);

        var locked = ErrorMessages.Describe(WordKey.Engine.WordKeyErrorCode.FileLocked, @"C:\tmp\a.docx");
        Assert.Equal("Tệp đang được mở khóa", locked.Title);
        Assert.Equal("Tệp đang được mở. Đóng tệp trong Word rồi thử lại.", locked.Detail);
        Assert.True(locked.Retryable);

        var encrypted = ErrorMessages.Describe(WordKey.Engine.WordKeyErrorCode.EncryptedDocument, @"C:\tmp\a.docx");
        Assert.Equal("Tệp được mã hóa", encrypted.Title);
        Assert.Equal("Tệp được mã hóa nên không xử lý được.", encrypted.Detail);
    }
}
