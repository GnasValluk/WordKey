using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using WordKey.Engine.Ooxml;

namespace WordKey.Engine.Intake;

/// <summary>
/// Intake validation: only plain .docx files are accepted. Legacy/macro/template
/// formats, encrypted or digitally signed packages are rejected with a specific code.
/// </summary>
internal static class DocumentIntake
{
    private static readonly byte[] ZipMagic = { 0x50, 0x4B, 0x03, 0x04 };
    private static readonly byte[] EmptyZipMagic = { 0x50, 0x4B, 0x05, 0x06 };
    private static readonly byte[] CfbMagic = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

    public static DocxPackage Open(string path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            throw new WordKeyException(WordKeyErrorCode.FileNotFound, "Không tìm thấy tệp.");
        }

        string fullPath;
        try
        {
            fullPath = Path.GetFullPath(path);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            throw new WordKeyException(WordKeyErrorCode.FileNotFound, "Đường dẫn tệp không hợp lệ.", path, ex);
        }

        var extension = Path.GetExtension(fullPath).ToLowerInvariant();
        if (extension != ".docx")
        {
            throw extension is ".doc" or ".dot" or ".docm" or ".dotm" or ".dotx"
                ? new WordKeyException(
                    WordKeyErrorCode.UnsupportedFormat,
                    "Bản này chỉ hỗ trợ .docx. Lưu tệp thành .docx trong Word rồi thử lại.",
                    fullPath)
                : new WordKeyException(WordKeyErrorCode.UnsupportedFormat, "Chỉ hỗ trợ tệp .docx.", fullPath);
        }

        var header = new byte[8];
        int headerLength;
        try
        {
            using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read);
            headerLength = stream.ReadAtLeast(header, header.Length, throwOnEndOfStream: false);
        }
        catch (FileNotFoundException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.FileNotFound, $"Không tìm thấy tệp: {Path.GetFileName(fullPath)}", fullPath, ex);
        }
        catch (DirectoryNotFoundException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.FileNotFound, $"Không tìm thấy tệp: {Path.GetFileName(fullPath)}", fullPath, ex);
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.AccessDenied, "Không có quyền đọc tệp này.", fullPath, ex);
        }
        catch (IOException ex)
        {
            throw new WordKeyException(WordKeyErrorCode.FileLocked, "Không đọc được tệp. Tệp có thể đang được mở hoặc bị khóa.", fullPath, ex);
        }

        if (headerLength == 0)
        {
            throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp rỗng hoặc không đọc được.", fullPath);
        }

        if (StartsWith(header, headerLength, CfbMagic))
        {
            // Encrypted OOXML packages are OLE compound files holding EncryptionInfo/EncryptedPackage.
            if (ContainsEncryptedPackageMarker(fullPath))
            {
                throw new WordKeyException(WordKeyErrorCode.EncryptedDocument, "Tệp được mã hóa nên không xử lý được.", fullPath);
            }
            throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp không phải tài liệu Word .docx hợp lệ.", fullPath);
        }

        if (!StartsWith(header, headerLength, ZipMagic) && !StartsWith(header, headerLength, EmptyZipMagic))
        {
            throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp không phải tài liệu Word .docx hợp lệ.", fullPath);
        }

        var package = DocxPackage.Read(fullPath);
        ValidatePackage(package, fullPath);
        return package;
    }

    private static void ValidatePackage(DocxPackage package, string fullPath)
    {
        foreach (var entry in package.Entries)
        {
            var name = entry.Name.Replace('\\', '/');
            if (name.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase))
            {
                throw new WordKeyException(WordKeyErrorCode.DigitallySigned, "Tệp có chữ ký số nên không xử lý được.", fullPath);
            }
            if (name.Equals("EncryptedPackage", StringComparison.OrdinalIgnoreCase) ||
                name.Equals("EncryptionInfo", StringComparison.OrdinalIgnoreCase))
            {
                throw new WordKeyException(WordKeyErrorCode.EncryptedDocument, "Tệp được mã hóa nên không xử lý được.", fullPath);
            }
            if (name.Equals("word/vbaProject.bin", StringComparison.OrdinalIgnoreCase))
            {
                throw new WordKeyException(
                    WordKeyErrorCode.UnsupportedFormat,
                    "Tệp có macro (.docm). Bản này chỉ hỗ trợ .docx.",
                    fullPath);
            }
        }

        if (!package.Contains(PartNames.ContentTypes) || !package.Contains(PartNames.Document))
        {
            throw new WordKeyException(WordKeyErrorCode.NotADocx, "Tệp không phải tài liệu Word .docx hợp lệ.", fullPath);
        }

        try
        {
            var contentTypes = XmlUtil.Parse(package.GetBytes(PartNames.ContentTypes)!);
            var mainOverride = contentTypes.Root?
                .Elements()
                .FirstOrDefault(e => e.Name.LocalName == "Override" &&
                                     string.Equals((string?)e.Attribute("PartName"), "/word/document.xml", StringComparison.OrdinalIgnoreCase));
            var contentType = (string?)mainOverride?.Attribute("ContentType") ?? string.Empty;
            if (contentType.Contains("macroEnabled", StringComparison.OrdinalIgnoreCase))
            {
                throw new WordKeyException(
                    WordKeyErrorCode.UnsupportedFormat,
                    "Tệp có macro (.docm). Bản này chỉ hỗ trợ .docx.",
                    fullPath);
            }
            if (contentType.Contains("template", StringComparison.OrdinalIgnoreCase))
            {
                throw new WordKeyException(
                    WordKeyErrorCode.UnsupportedFormat,
                    "Bản này chỉ hỗ trợ .docx. Lưu tệp thành .docx trong Word rồi thử lại.",
                    fullPath);
            }
        }
        catch (WordKeyException)
        {
            throw;
        }
        catch (Exception ex) when (ex is System.Xml.XmlException or InvalidOperationException)
        {
            throw new WordKeyException(WordKeyErrorCode.CorruptDocument, "Tệp .docx bị hỏng hoặc không đúng định dạng.", fullPath, ex);
        }
    }

    private static bool ContainsEncryptedPackageMarker(string fullPath)
    {
        try
        {
            var info = new FileInfo(fullPath);
            if (info.Length > 256L * 1024 * 1024)
            {
                return false;
            }
            var bytes = File.ReadAllBytes(fullPath);
            // CFB directory entry names are stored as UTF-16LE.
            var text = Encoding.Unicode.GetString(bytes);
            return text.Contains("EncryptedPackage", StringComparison.Ordinal) ||
                   text.Contains("EncryptionInfo", StringComparison.Ordinal);
        }
        catch (IOException)
        {
            return false;
        }
        catch (UnauthorizedAccessException)
        {
            return false;
        }
    }

    private static bool StartsWith(byte[] buffer, int length, byte[] magic)
    {
        if (length < magic.Length) return false;
        for (var i = 0; i < magic.Length; i++)
        {
            if (buffer[i] != magic[i]) return false;
        }
        return true;
    }
}
