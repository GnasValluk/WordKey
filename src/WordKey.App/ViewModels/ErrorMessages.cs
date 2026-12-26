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
            WordKeyErrorCode.UnsupportedFormat when ext == ".doc" =>
                ("Không hỗ trợ .doc",
                 "Bản này chỉ hỗ trợ .docx. Lưu tệp thành .docx trong Word rồi thử lại.",
                 false),
            WordKeyErrorCode.UnsupportedFormat when ext is ".docm" or ".dot" or ".dotm" or ".dotx" =>
                ($"Không hỗ trợ {ext}",
                 $"Bản này chỉ hỗ trợ .docx. Không xử lý tệp {ext}.",
                 false),
            WordKeyErrorCode.UnsupportedFormat => ("Không hỗ trợ tệp này", "Chỉ hỗ trợ tệp .docx.", false),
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

        // A .docx path can still be rejected as unsupported (e.g. macro-enabled content saved with a
        // .docx extension). The engine message is specific there, so prefer it over the extension copy.
        if (we.Code == WordKeyErrorCode.UnsupportedFormat &&
            Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase))
        {
            var title = we.Message.Contains("macro", StringComparison.OrdinalIgnoreCase)
                ? "Tệp có macro (.docm)"
                : "Không hỗ trợ tệp này";
            return (title, we.Message, false);
        }

        return Describe(we.Code, path);
    }
}
