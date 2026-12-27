using System.IO.Compression;
using System.Text;

namespace WordKey.Engine.Tests;

public class IntakeTests
{
    private static readonly WordKeyEngine Engine = new();

    [Theory]
    [InlineData("macro.docm")]
    [InlineData("template.dotx")]
    [InlineData("template.dot")]
    [InlineData("notes.txt")]
    [InlineData("archive.zip")]
    [InlineData("noextension")]
    public async Task Unsupported_Extensions_Are_Rejected_With_Short_Message(string fileName)
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, fileName);
        File.WriteAllBytes(path, new byte[] { 1, 2, 3 });

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.UnsupportedFormat, ex.Code);
        Assert.Equal(path, ex.FilePath);
        Assert.False(string.IsNullOrWhiteSpace(ex.Message));
    }

    [Fact]
    public async Task Doc_With_Non_Word_Content_Is_Rejected_As_Not_A_Doc()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "old.doc");
        File.WriteAllBytes(path, new byte[] { 1 });

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
        Assert.Equal(path, ex.FilePath);
        Assert.Contains(".doc", ex.Message);
    }

    [Fact]
    public async Task Missing_File_Is_Reported()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "missing.docx");
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.FileNotFound, ex.Code);
    }

    [Fact]
    public async Task Empty_File_Is_Not_A_Docx()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "empty.docx");
        File.WriteAllBytes(path, Array.Empty<byte>());
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
    }

    [Fact]
    public async Task Plain_Text_Renamed_To_Docx_Is_Not_A_Docx()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "fake.docx");
        File.WriteAllText(path, "This is not a Word document.");
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
    }

    [Fact]
    public async Task Corrupt_Zip_Is_Reported_As_Corrupt_Document()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "corrupt.docx");
        var bytes = new byte[64];
        bytes[0] = 0x50;
        bytes[1] = 0x4B;
        bytes[2] = 0x03;
        bytes[3] = 0x04;
        for (var i = 4; i < bytes.Length; i++) bytes[i] = (byte)(i * 37);
        File.WriteAllBytes(path, bytes);
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.CorruptDocument, ex.Code);
    }

    [Fact]
    public async Task Zip_Without_Word_Document_Is_Not_A_Docx()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "other.docx");
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            WriteEntry(zip, "readme.txt", "hello");
            WriteEntry(zip, "[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");
        }
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
    }

    [Fact]
    public async Task Empty_Zip_Is_Not_A_Docx()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "emptyzip.docx");
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            // No entries.
        }
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
    }

    [Fact]
    public async Task Ole_Compound_File_Is_Not_A_Docx()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "legacy.doc.docx");
        var bytes = new byte[512];
        CfbMagic.CopyTo(bytes, 0);
        File.WriteAllBytes(path, bytes);
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
    }

    [Fact]
    public async Task Encrypted_Package_Is_Rejected_As_Encrypted()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "encrypted.docx");
        var marker = Encoding.Unicode.GetBytes("EncryptedPackage");
        var bytes = new byte[16 + marker.Length + 64];
        CfbMagic.CopyTo(bytes, 0);
        marker.CopyTo(bytes, 16); // UTF-16LE directory entry name, even offset
        File.WriteAllBytes(path, bytes);
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.EncryptedDocument, ex.Code);
    }

    [Fact]
    public async Task Digitally_Signed_Package_Is_Rejected()
    {
        using var ws = new TempWorkspace();
        var path = ws.CopyFixture("01_tcvn3_vntime");
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            WriteEntry(zip, "_xmlsignatures/sig1.xml", "<Signature/>");
        }
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.DigitallySigned, ex.Code);
    }

    [Fact]
    public async Task Macro_Enabled_Package_Is_Rejected()
    {
        using var ws = new TempWorkspace();
        var path = ws.CopyFixture("01_tcvn3_vntime");
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            WriteEntry(zip, "word/vbaProject.bin", "not really a macro");
        }
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.UnsupportedFormat, ex.Code);
    }

    [Fact]
    public async Task Template_Content_Type_Is_Rejected()
    {
        using var ws = new TempWorkspace();
        var path = ws.CopyFixture("01_tcvn3_vntime");
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("[Content_Types].xml")!;
            string content;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
            {
                content = reader.ReadToEnd();
            }
            entry.Delete();
            var replaced = content.Replace("wordprocessingml.document.main+xml", "wordprocessingml.template.main+xml");
            Assert.NotEqual(content, replaced);
            WriteEntry(zip, "[Content_Types].xml", replaced);
        }
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.UnsupportedFormat, ex.Code);
    }

    [Fact]
    public async Task Zip_With_Too_Many_Entries_Is_Rejected()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "bomb.docx");
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            for (var i = 0; i < 5001; i++)
            {
                WriteEntry(zip, $"e{i}.txt", "x");
            }
        }
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.TooLarge, ex.Code);
    }

    [Fact]
    public async Task Locked_File_Is_Reported()
    {
        if (!OperatingSystem.IsWindows()) return;
        using var ws = new TempWorkspace();
        var path = ws.CopyFixture("01_tcvn3_vntime");
        using var exclusive = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(path));
        Assert.Equal(WordKeyErrorCode.FileLocked, ex.Code);
    }

    private static readonly byte[] CfbMagic = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

    private static void WriteEntry(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name);
        using var stream = entry.Open();
        var bytes = Encoding.UTF8.GetBytes(content);
        stream.Write(bytes, 0, bytes.Length);
    }
}
