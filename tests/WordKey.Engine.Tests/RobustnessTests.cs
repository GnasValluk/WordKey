using System.IO.Compression;
using System.Text;

namespace WordKey.Engine.Tests;

/// <summary>M3.3: malformed/corrupted inputs must fail with WordKeyException and never leave temp files behind.</summary>
public class RobustnessTests
{
    private static readonly WordKeyEngine Engine = new();

    private static string Source01 => Path.Combine(Repo.Fixtures, "source", "01_tcvn3_vntime.docx");

    private static string[] TempLeftovers(string dir) =>
        Directory.GetFiles(dir)
            .Select(p => Path.GetFileName(p)!)
            .Where(n => n.StartsWith("~wordkey-", StringComparison.Ordinal))
            .ToArray();

    private static string RewriteEntry(string sourcePath, string destPath, string entryName, byte[] newContent)
    {
        using var source = ZipFile.OpenRead(sourcePath);
        using var dest = ZipFile.Open(destPath, ZipArchiveMode.Create);
        foreach (var entry in source.Entries)
        {
            var newEntry = dest.CreateEntry(entry.FullName);
            using var input = entry.Open();
            using var buffer = new MemoryStream();
            input.CopyTo(buffer);
            var bytes = entry.FullName == entryName ? newContent : buffer.ToArray();
            using var output = newEntry.Open();
            output.Write(bytes, 0, bytes.Length);
        }

        return destPath;
    }

    [Theory]
    [InlineData(0)]
    [InlineData(4)]
    [InlineData(60)]
    [InlineData(512)]
    public async Task Truncated_Docx_Is_Rejected_Cleanly_Without_Temp_Files(int length)
    {
        using var ws = new TempWorkspace();
        var bytes = File.ReadAllBytes(Source01);
        var target = Path.Combine(ws.Directory, "truncated.docx");
        File.WriteAllBytes(target, bytes.AsSpan(0, Math.Min(length, bytes.Length)).ToArray());

        await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(target));
        await Assert.ThrowsAsync<WordKeyException>(() => Engine.FixAsync(target));
        Assert.Empty(TempLeftovers(ws.Directory));
        Assert.Single(ws.FileNames()); // only the rejected input remains
    }

    [Fact]
    public async Task Malformed_Document_Xml_Is_Rejected_Cleanly()
    {
        using var ws = new TempWorkspace();
        var target = RewriteEntry(
            Source01,
            Path.Combine(ws.Directory, "bad.docx"),
            "word/document.xml",
            Encoding.UTF8.GetBytes("<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"));

        await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(target));
        await Assert.ThrowsAsync<WordKeyException>(() => Engine.FixAsync(target));
        Assert.Empty(TempLeftovers(ws.Directory));
        Assert.Single(ws.FileNames());
    }

    [Fact]
    public async Task Random_Byte_Mutations_Never_Escape_As_Unexpected_Exceptions()
    {
        var original = File.ReadAllBytes(Source01);
        var rng = new Random(20261226);
        var unexpected = new List<string>();

        for (var i = 0; i < 40; i++)
        {
            using var ws = new TempWorkspace();
            var bytes = (byte[])original.Clone();
            var flips = rng.Next(1, 5);
            for (var f = 0; f < flips; f++)
            {
                var index = rng.Next(bytes.Length);
                bytes[index] ^= (byte)rng.Next(1, 256);
            }

            var target = Path.Combine(ws.Directory, "fuzz.docx");
            File.WriteAllBytes(target, bytes);

            try
            {
                var analysis = await Engine.AnalyzeAsync(target);
                Assert.NotNull(analysis);
                try
                {
                    var result = await Engine.FixAsync(target);
                    Assert.NotNull(result);
                    if (result.Changed && result.OutputPath is not null)
                    {
                        Assert.True(File.Exists(result.OutputPath));
                    }
                }
                catch (WordKeyException)
                {
                    // A rejected fix is acceptable for a corrupted document.
                }
                catch (Exception ex)
                {
                    unexpected.Add($"fix iteration {i}: {ex.GetType().Name}: {ex.Message}");
                }
            }
            catch (WordKeyException)
            {
                // Expected for corrupted input.
            }
            catch (Exception ex)
            {
                unexpected.Add($"analyze iteration {i}: {ex.GetType().Name}: {ex.Message}");
            }

            if (TempLeftovers(ws.Directory).Length > 0)
            {
                unexpected.Add($"iteration {i}: temporary file left behind");
            }
        }

        Assert.True(unexpected.Count == 0, string.Join(Environment.NewLine, unexpected.Take(10)));
    }

    [Fact]
    public async Task Invalid_Zip_Stream_Data_Is_Reported_As_WordKeyException()
    {
        using var ws = new TempWorkspace();
        // Keep the central directory intact but corrupt payload bytes of word/document.xml.
        var bytes = File.ReadAllBytes(Source01);
        var payloadStart = FindLocalEntryPayload(bytes, "word/document.xml");
        Assert.True(payloadStart > 0);
        for (var k = 0; k < 8; k++) bytes[payloadStart + k] ^= 0x5A;
        var target = Path.Combine(ws.Directory, "badpayload.docx");
        File.WriteAllBytes(target, bytes);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => Engine.AnalyzeAsync(target));
        Assert.True(ex.Code is WordKeyErrorCode.CorruptDocument or WordKeyErrorCode.NotADocx);
        await Assert.ThrowsAsync<WordKeyException>(() => Engine.FixAsync(target));
        Assert.Empty(TempLeftovers(ws.Directory));
    }

    /// <summary>Scans local file headers (PK\x03\x04) for the exact entry name; returns the payload offset.</summary>
    private static int FindLocalEntryPayload(byte[] bytes, string entryName)
    {
        var name = Encoding.ASCII.GetBytes(entryName);
        for (var i = 0; i + 30 + name.Length <= bytes.Length; i++)
        {
            if (bytes[i] != 0x50 || bytes[i + 1] != 0x4B || bytes[i + 2] != 0x03 || bytes[i + 3] != 0x04) continue;
            var nameLen = BitConverter.ToUInt16(bytes, i + 26);
            var extraLen = BitConverter.ToUInt16(bytes, i + 28);
            if (nameLen != name.Length) continue;
            var nameStart = i + 30;
            if (!bytes.AsSpan(nameStart, name.Length).SequenceEqual(name)) continue;
            return nameStart + nameLen + extraLen;
        }
        return -1;
    }
}
