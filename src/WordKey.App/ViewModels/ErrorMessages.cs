using WordKey.Engine;

namespace WordKey.App.ViewModels;

/// <summary>Short, concrete Vietnamese copy for file errors (docs/UI_UX.md §6).</summary>
public static class ErrorMessages
{
    public static (string Title, string Detail, bool Retryable) Describe(WordKeyErrorCode code, string path)
    {
        var ext = Path.GetExtension(path).ToLowerInvariant();
        return code switch
        {
            WordKeyErrorCode.UnsupportedFormat when ext is ".docm" or ".dot" or ".dotm" or ".dotx" =>
                ($"Không hỗ trợ {ext}",
                 $"Bản này chỉ hỗ trợ .docx và .doc. Không xử lý tệp {ext}.",
                 false),
            WordKeyErrorCode.UnsupportedFormat => ("Không hỗ trợ tệp này", "Chỉ hỗ trợ tệp .docx và .doc.", false),
            WordKeyErrorCode.ConverterUnavailable =>
                ("Cần Microsoft Word để chuyển .doc",
                 "Không tìm thấy Microsoft Word trên máy. Mở tệp .doc bằng Word và lưu thành .docx rồi thử lại.",
                 false),
            WordKeyErrorCode.ConversionFailed =>
                ("Không chuyển được tệp .doc",
                 "Không chuyển được tệp .doc sang .docx. Hãy mở tệp bằng Word và lưu thành .docx.",
                 true),
            WordKeyErrorCode.EncryptedDocument => ("Tệp được mã hóa", "Tệp được mã hóa nên không xử lý được.", false),
            WordKeyErrorCode.DigitallySigned => ("Tệp có chữ ký số", "Tệp có chữ ký số nên không xử lý được.", false),
            WordKeyErrorCode.FileLocked => ("Tệp đang được mở khóa", "Tệp đang được mở. Đóng tệp trong Word rồi thử lại.", true),
            WordKeyErrorCode.AccessDenied => ("Không có quyền truy cập", "Không đọc được tệp này. Kiểm tra quyền truy cập rồi thử lại.", true),
            WordKeyErrorCode.FileNotFound => ("Không tìm thấy tệp", "Tệp đã bị di chuyển hoặc xóa.", false),
            WordKeyErrorCode.TooLarge => ("Tệp quá lớn", "Tệp vượt quá giới hạn xử lý.", false),
            WordKeyErrorCode.VerificationFailed => ("Không thể xác minh kết quả", "Không thể xác minh kết quả nên chưa lưu tệp.", true),
            WordKeyErrorCode.IoError => ("Không ghi được vào thư mục", "Không ghi được vào thư mục. Kiểm tra quyền ghi rồi thử lại.", true),
            WordKeyErrorCode.NotADocx => ("Không đọc được tệp", "Không đọc được tệp này.", false),
            WordKeyErrorCode.CorruptDocument => ("Tệp bị hỏng", "Không đọc được tệp này.", false),
            _ => ("Không đọc được tệp", "Không đọc được tệp này.", false),
        };
    }

    public static (string Title, string Detail, bool Retryable) Describe(Exception exception, string path)
    {
        if (exception is not WordKeyException we)
        {
            return ("Không đọc được tệp", "Không đọc được tệp này.", false);
        }

        var ext = Path.GetExtension(path).ToLowerInvariant();
        // A .docx path can still be rejected as unsupported (e.g. macro-enabled content saved with a
        // .docx extension), and a .doc can carry a macro project. The engine message is specific
        // there, so prefer it over the extension copy.
        if (we.Code == WordKeyErrorCode.UnsupportedFormat && ext is ".docx" or ".doc")
        {
            var title = we.Message.Contains("macro", StringComparison.OrdinalIgnoreCase)
                ? ext == ".doc" ? "Tệp có macro (.doc)" : "Tệp có macro (.docm)"
                : "Không hỗ trợ tệp này";
            return (title, we.Message, false);
        }

        return Describe(we.Code, path);
    }
}
