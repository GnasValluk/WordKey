using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using WordKey.Engine.Legacy;
using WordKey.Engine.Models;

namespace WordKey.Engine.Tests;

/// <summary>
/// M4: legacy Word 97-2003 (.doc) support. Uses a fake converter for deterministic cross-platform
/// pipeline tests, handcrafted CFB containers for probe/security tests, and a real Microsoft Word
/// test that returns early when Word is not installed.
/// </summary>
public class LegacyDocTests
{
    private const string ConvertWarning = "Tệp .doc đã được chuyển sang .docx bằng Bộ chuyển thử.";

    private static string LegacyFixturePath(string id) =>
        Path.Combine(Repo.Fixtures, "legacy-doc", id + ".doc");

    private static string SourceDocxPath(string id) =>
        Path.Combine(Repo.Fixtures, "source", id + ".docx");

    private static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    private static string CopyLegacyFixture(TempWorkspace ws, string id, string? fileName = null)
    {
        var target = Path.Combine(ws.Directory, fileName ?? id + ".doc");
        File.Copy(LegacyFixturePath(id), target);
        return target;
    }

    // ----- Probe / CFB validation -----

    [Fact]
    public async Task Crafted_Cfb_With_Valid_Fib_Is_Accepted_And_Converted()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "crafted.doc");
        File.WriteAllBytes(path, BuildCfb());
        var converter = FakeConverter.Copying(SourceDocxPath("13_already_clean"));
        var engine = new WordKeyEngine(converter);

        var analysis = await engine.AnalyzeAsync(path);

        Assert.True(analysis.ConvertedFromLegacy);
        Assert.True(analysis.IsClean);
        Assert.Equal(1, converter.Calls);
    }

    [Fact]
    public async Task Cfb_With_Encrypted_Fib_Flag_Is_Rejected_Before_Conversion()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "encrypted.doc");
        File.WriteAllBytes(path, BuildCfb(fibFlags: 0x0100));
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(path));

        Assert.Equal(WordKeyErrorCode.EncryptedDocument, ex.Code);
        Assert.Equal(path, ex.FilePath);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Cfb_With_Encrypted_Marker_Is_Rejected_Before_Conversion()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "encrypted-marker.doc");
        File.WriteAllBytes(path, BuildCfb(extraEntries: new[] { ("EncryptedPackage", (byte)2) }));
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(path));

        Assert.Equal(WordKeyErrorCode.EncryptedDocument, ex.Code);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Cfb_With_Macro_Storage_Is_Rejected_As_Macro_Unsupported()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "macro.doc");
        File.WriteAllBytes(path, BuildCfb(extraEntries: new[] { ("Macros", (byte)1) }));
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(path));

        Assert.Equal(WordKeyErrorCode.UnsupportedFormat, ex.Code);
        Assert.Equal(path, ex.FilePath);
        Assert.Contains("macro", ex.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Cfb_With_Wrong_Fib_Identifier_Is_Not_A_Word_Doc()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "notword.doc");
        File.WriteAllBytes(path, BuildCfb(fibIdent: 0x1234));
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(path));

        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Cfb_Without_WordDocument_Stream_Is_Not_A_Word_Doc()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "nostream.doc");
        File.WriteAllBytes(path, BuildCfb(includeWordDocument: false));
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(path));

        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Truncated_Cfb_Is_Rejected_As_Corrupt_Document()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "truncated.doc");
        File.WriteAllBytes(path, BuildCfb().AsSpan(0, 512).ToArray());
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(path));

        Assert.Equal(WordKeyErrorCode.CorruptDocument, ex.Code);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Missing_Doc_Is_Reported_As_File_Not_Found()
    {
        using var ws = new TempWorkspace();
        var path = Path.Combine(ws.Directory, "missing.doc");
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.FixAsync(path));

        Assert.Equal(WordKeyErrorCode.FileNotFound, ex.Code);
        Assert.Equal(0, converter.Calls);
    }

    [Theory]
    [InlineData("01_tcvn3_vntime", "01_tcvn3_vntime")]
    [InlineData("05_unicode_nfd", "05_unicode_nfd")]
    [InlineData("12_english_in_legacy_fonts", "12_english_in_legacy_fonts")]
    public async Task Real_Legacy_Fixtures_Pass_Probe_And_Pipeline_With_Fake_Converter(string legacyId, string docxId)
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, legacyId, "BaoCao.doc");
        var originalHash = Sha256(source);
        var converter = FakeConverter.Copying(SourceDocxPath(docxId));
        var engine = new WordKeyEngine(converter);

        var analysis = await engine.AnalyzeAsync(source);
        Assert.True(analysis.ConvertedFromLegacy);
        Assert.True(analysis.NeedsFix);
        Assert.Equal(source, analysis.SourcePath);
        Assert.False(Directory.Exists(Path.GetDirectoryName(converter.LastOutputPath!)));

        var result = await engine.FixAsync(source);

        Assert.True(result.Changed);
        Assert.True(result.ConvertedFromLegacy);
        Assert.Equal(source, result.SourcePath);
        Assert.Equal(ws.PathFor("BaoCao_Unicode.docx"), result.OutputPath);
        Assert.Contains(ConvertWarning, result.Warnings);
        Assert.Equal(originalHash, Sha256(source));
        Assert.False(Directory.Exists(Path.GetDirectoryName(converter.LastOutputPath!)));
        Assert.Empty(Directory.GetFiles(ws.Directory, "~wordkey-*"));
    }

    // ----- Pipeline error / cleanup behavior -----

    [Fact]
    public async Task Legacy_Fix_Publishes_Docx_Next_To_Doc_And_Uses_Collision_Name()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime", "BaoCao.doc");
        var originalHash = Sha256(source);
        var converter = FakeConverter.Copying(SourceDocxPath("01_tcvn3_vntime"));
        var engine = new WordKeyEngine(converter);

        var first = await engine.FixAsync(source);
        var second = await engine.FixAsync(source);

        Assert.Equal(ws.PathFor("BaoCao_Unicode.docx"), first.OutputPath);
        Assert.Equal(ws.PathFor("BaoCao_Unicode (2).docx"), second.OutputPath);
        Assert.Equal(originalHash, Sha256(source));
        Assert.True(File.Exists(first.OutputPath));
        Assert.True(File.Exists(second.OutputPath));
        Assert.Equal(new[] { "BaoCao.doc", "BaoCao_Unicode (2).docx", "BaoCao_Unicode.docx" },
            ws.FileNames().OrderBy(n => n, StringComparer.Ordinal).ToArray());

        var reanalysis = await new WordKeyEngine().AnalyzeAsync(first.OutputPath!);
        Assert.True(reanalysis.IsClean);
        Assert.False(reanalysis.ConvertedFromLegacy);
    }

    [Fact]
    public async Task Clean_Legacy_Doc_Is_No_Op_Without_Output()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime", "Clean.doc");
        var converter = FakeConverter.Copying(SourceDocxPath("13_already_clean"));
        var engine = new WordKeyEngine(converter);

        var analysis = await engine.AnalyzeAsync(source);
        Assert.True(analysis.ConvertedFromLegacy);
        Assert.True(analysis.IsClean);

        var result = await engine.FixAsync(source);
        Assert.False(result.Changed);
        Assert.Null(result.OutputPath);
        Assert.True(result.ConvertedFromLegacy);
        Assert.Contains(ConvertWarning, result.Warnings);
        Assert.Equal(new[] { "Clean.doc" }, ws.FileNames());
    }

    [Fact]
    public async Task Converter_Unavailable_Is_Reported_With_Dedicated_Code()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime");
        var converter = new FakeConverter { IsAvailable = false };
        var engine = new WordKeyEngine(converter);

        var analyzeEx = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(source));
        var fixEx = await Assert.ThrowsAsync<WordKeyException>(() => engine.FixAsync(source));

        Assert.Equal(WordKeyErrorCode.ConverterUnavailable, analyzeEx.Code);
        Assert.Equal(WordKeyErrorCode.ConverterUnavailable, fixEx.Code);
        Assert.Equal(source, analyzeEx.FilePath);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Converter_Failure_Is_Reported_And_Temp_Is_Cleaned()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime");
        var originalHash = Sha256(source);
        var converter = new FakeConverter
        {
            OnConvert = (_, output) =>
            {
                File.WriteAllText(output, "partial output");
                throw new InvalidOperationException("converter exploded");
            },
        };
        var engine = new WordKeyEngine(converter);

        var analyzeEx = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(source));
        Assert.Equal(WordKeyErrorCode.ConversionFailed, analyzeEx.Code);
        Assert.Equal(source, analyzeEx.FilePath);
        Assert.NotNull(analyzeEx.InnerException);
        Assert.False(Directory.Exists(Path.GetDirectoryName(converter.LastOutputPath!)));

        var fixEx = await Assert.ThrowsAsync<WordKeyException>(() => engine.FixAsync(source));
        Assert.Equal(WordKeyErrorCode.ConversionFailed, fixEx.Code);
        Assert.False(Directory.Exists(Path.GetDirectoryName(converter.LastOutputPath!)));
        Assert.Equal(originalHash, Sha256(source));
        Assert.Empty(Directory.GetFiles(ws.Directory, "~wordkey-*"));
    }

    [Fact]
    public async Task Converter_Producing_No_File_Is_Conversion_Failed()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime");
        var converter = new FakeConverter { OnConvert = (_, _) => { } };
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(source));

        Assert.Equal(WordKeyErrorCode.ConversionFailed, ex.Code);
        Assert.False(Directory.Exists(Path.GetDirectoryName(converter.LastOutputPath!)));
    }

    [Fact]
    public async Task Converter_Producing_Corrupt_Docx_Reports_Error_Against_Doc_Path()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime");
        var converter = new FakeConverter
        {
            OnConvert = (_, output) => File.WriteAllText(output, "this is not a docx"),
        };
        var engine = new WordKeyEngine(converter);

        var ex = await Assert.ThrowsAsync<WordKeyException>(() => engine.AnalyzeAsync(source));

        Assert.Equal(WordKeyErrorCode.NotADocx, ex.Code);
        Assert.Equal(source, ex.FilePath);
        Assert.False(Directory.Exists(Path.GetDirectoryName(converter.LastOutputPath!)));
    }

    [Fact]
    public async Task Cancellation_During_Conversion_Cleans_Temp_And_Propagates()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime");
        var converter = new FakeConverter
        {
            OnConvert = (_, output) =>
            {
                File.WriteAllText(output, "partial output");
                throw new OperationCanceledException("cancelled by test");
            },
        };
        var engine = new WordKeyEngine(converter);

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => engine.FixAsync(source));

        Assert.Equal(1, converter.Calls);
        Assert.False(Directory.Exists(Path.GetDirectoryName(converter.LastOutputPath!)));
        Assert.Equal(new[] { "01_tcvn3_vntime.doc" }, ws.FileNames());
    }

    // ----- Real Microsoft Word integration (skips automatically if Word is absent) -----

    [Fact]
    public async Task Real_Word_Converter_Processes_Legacy_Doc_Fixture()
    {
        var converter = new WordComDocConverter();
        if (!converter.IsAvailable) return;

        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime", "BaoCao.doc");
        var originalHash = Sha256(source);
        var engine = new WordKeyEngine(converter);

        var analysis = await engine.AnalyzeAsync(source);
        Assert.True(analysis.ConvertedFromLegacy);
        Assert.True(analysis.NeedsFix);
        Assert.NotEmpty(analysis.Issues);

        var result = await engine.FixAsync(source);

        Assert.True(result.Changed);
        Assert.True(result.ConvertedFromLegacy);
        Assert.Equal(ws.PathFor("BaoCao_Unicode.docx"), result.OutputPath);
        Assert.Contains(result.Warnings, w => w.Contains("Microsoft Word", StringComparison.Ordinal));
        Assert.Equal(originalHash, Sha256(source));
        Assert.True(File.Exists(result.OutputPath));

        var reanalysis = await engine.AnalyzeAsync(result.OutputPath!);
        Assert.True(reanalysis.IsClean);
        Assert.Empty(reanalysis.Issues);
        Assert.Equal(0, reanalysis.FontDeclarationsToChange);
    }

    // ----- Helpers -----

    private sealed class FakeConverter : ILegacyDocConverter
    {
        public bool IsAvailable { get; set; } = true;

        public string DisplayName => "Bộ chuyển thử";

        public int Calls { get; private set; }

        public string? LastOutputPath { get; private set; }

        public Action<string, string>? OnConvert { get; set; }

        public static FakeConverter Copying(string docxPath) => new()
        {
            OnConvert = (_, output) => File.Copy(docxPath, output),
        };

        public void ConvertToDocx(string sourceDocPath, string outputDocxPath, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            Calls++;
            LastOutputPath = outputDocxPath;
            OnConvert?.Invoke(sourceDocPath, outputDocxPath);
        }
    }

    private const uint FreeSect = 0xFFFFFFFF;
    private const uint EndOfChain = 0xFFFFFFFE;
    private const uint FatSect = 0xFFFFFFFD;
    private static readonly byte[] CfbMagic = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

    /// <summary>
    /// Builds a minimal version-3 CFB containing a 4096-byte WordDocument stream (regular FAT
    /// sectors, so no mini stream is needed) and optional extra directory entries.
    /// </summary>
    private static byte[] BuildCfb(
        ushort fibIdent = 0xA5EC,
        ushort fibFlags = 0,
        bool includeWordDocument = true,
        IReadOnlyList<(string Name, byte Type)>? extraEntries = null)
    {
        const int SectorSize = 512;
        const int WordStreamSize = 4096;
        const int WordStreamSectors = WordStreamSize / SectorSize;

        var entries = new List<(string Name, byte Type, uint StartSector, ulong Size)>
        {
            ("Root Entry", (byte)5, EndOfChain, 0),
        };

        var wordIndex = -1;
        if (includeWordDocument)
        {
            wordIndex = entries.Count;
            entries.Add(("WordDocument", (byte)2, 0, WordStreamSize));
        }

        if (extraEntries is not null)
        {
            foreach (var (name, type) in extraEntries)
            {
                entries.Add((name, type, EndOfChain, 0));
            }
        }

        var dirSectors = Math.Max(1, (entries.Count + 3) / 4);
        var dataStart = 1 + dirSectors;
        var wordSectors = includeWordDocument ? WordStreamSectors : 0;
        var totalSectors = dataStart + wordSectors;
        var bytes = new byte[(totalSectors + 1) * SectorSize];

        // Sector 0 is the FAT, directory sectors 1..dirSectors, then the WordDocument stream.
        var wordStartSector = (uint)dataStart;
        if (wordIndex >= 0)
        {
            var entry = entries[wordIndex];
            entries[wordIndex] = (entry.Name, entry.Type, wordStartSector, entry.Size);
        }

        CfbMagic.CopyTo(bytes, 0);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(0x18), 0x003E);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(0x1A), 3);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(0x1C), 0xFFFE);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(0x1E), 9);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(0x20), 6);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x28), 0);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x2C), 1);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x30), 1);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x34), 0);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x38), 4096);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x3C), EndOfChain);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x40), 0);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x44), EndOfChain);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x48), 0);
        for (var i = 0; i < 109; i++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(0x4C + i * 4), i == 0 ? 0u : FreeSect);
        }

        var fat = new uint[SectorSize / 4];
        Array.Fill(fat, FreeSect);
        fat[0] = FatSect;
        for (var i = 0; i < dirSectors; i++)
        {
            var sector = 1 + i;
            fat[sector] = i + 1 < dirSectors ? (uint)(sector + 1) : EndOfChain;
        }
        for (var i = 0; i < wordSectors; i++)
        {
            var sector = dataStart + i;
            fat[sector] = i + 1 < wordSectors ? (uint)(sector + 1) : EndOfChain;
        }
        for (var i = 0; i < fat.Length; i++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(SectorSize + i * 4), fat[i]);
        }

        var directoryStart = (1 + 1) * SectorSize; // header + FAT sector
        for (var i = 0; i < entries.Count; i++)
        {
            WriteDirEntry(bytes.AsSpan(directoryStart + i * 128), entries[i], i == 0 ? (wordIndex >= 0 ? (uint)(wordIndex + 1) : FreeSect) : FreeSect);
        }

        if (wordIndex >= 0)
        {
            var streamOffset = ((int)wordStartSector + 1) * SectorSize;
            BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(streamOffset), fibIdent);
            BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(streamOffset + 0x0A), fibFlags);
        }

        return bytes;
    }

    private static void WriteDirEntry(Span<byte> dest, (string Name, byte Type, uint StartSector, ulong Size) entry, uint child)
    {
        dest.Clear();
        Encoding.Unicode.GetBytes(entry.Name, dest);
        BinaryPrimitives.WriteUInt16LittleEndian(dest.Slice(0x40), (ushort)((entry.Name.Length + 1) * 2));
        dest[0x42] = entry.Type;
        dest[0x43] = 1; // black
        BinaryPrimitives.WriteUInt32LittleEndian(dest.Slice(0x44), FreeSect);
        BinaryPrimitives.WriteUInt32LittleEndian(dest.Slice(0x48), FreeSect);
        BinaryPrimitives.WriteUInt32LittleEndian(dest.Slice(0x4C), child);
        BinaryPrimitives.WriteUInt32LittleEndian(dest.Slice(0x74), entry.StartSector);
        BinaryPrimitives.WriteUInt64LittleEndian(dest.Slice(0x78), entry.Size);
    }
}
