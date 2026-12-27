using System.Security.Cryptography;
using WordKey.App.ViewModels;
using WordKey.Engine;
using WordKey.Engine.Legacy;

namespace WordKey.App.Tests;

/// <summary>
/// M4 UI flow for legacy .doc files. Uses <see cref="FakeLegacyConverter"/> so the tests run
/// headless without Microsoft Word; the real Word converter is covered by engine tests.
/// </summary>
public class LegacyDocAppTests
{
    private static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    private static string CopyLegacyFixture(TempWorkspace ws, string id, string fileName)
    {
        var target = ws.PathFor(fileName);
        File.Copy(Repo.LegacyDocFixturePath(id), target);
        return target;
    }

    [Fact]
    public async Task Legacy_Doc_Is_Analysed_With_Conversion_Note_And_Fixed_To_Docx()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime", "BaoCao.doc");
        var sourceHash = Sha256(source);
        var converter = new FakeLegacyConverter { SourceDocxPath = Repo.FixturePath("01_tcvn3_vntime") };
        var (vm, shell, engine) = TestHelpers.CreateViewModel(FakeEngine.WithLegacyConverter(converter));

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal("BaoCao.doc", item.FileName);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
        Assert.True(item.ShowLegacyConversionNote);
        Assert.Contains("Microsoft Word", item.LegacyConversionNote);
        Assert.Contains(".doc", item.LegacyConversionNote);
        Assert.False(item.HasResultWarnings);
        Assert.Equal(1, converter.Calls);

        await vm.FixAllAsync();

        var output = ws.PathFor("BaoCao_Unicode.docx");
        Assert.True(File.Exists(output));
        Assert.Equal(sourceHash, Sha256(source));
        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.Equal("Đã lưu BaoCao_Unicode.docx", item.Subline);
        Assert.Equal(PrimaryActionMode.OpenFile, vm.PrimaryMode);
        Assert.False(item.ShowLegacyConversionNote);
        Assert.True(item.HasResultWarnings);
        var warning = Assert.Single(item.ResultWarnings);
        Assert.Contains(".doc", warning);
        Assert.Contains("Bộ chuyển thử", warning);
        Assert.Equal(output, item.OutputPath);

        vm.PrimaryCommand.Execute(null);
        Assert.Equal(new[] { output }, shell.OpenedFiles);

        var reanalysis = await new WordKeyEngine().AnalyzeAsync(output);
        Assert.True(reanalysis.IsClean);
        Assert.False(reanalysis.ConvertedFromLegacy);
    }

    [Fact]
    public async Task Legacy_Doc_With_Font_Only_Change_Is_Ready_And_Source_Stays_Untouched()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "12_english_in_legacy_fonts", "English.doc");
        var sourceHash = Sha256(source);
        var converter = new FakeLegacyConverter { SourceDocxPath = Repo.FixturePath("12_english_in_legacy_fonts") };
        var (vm, _, _) = TestHelpers.CreateViewModel(FakeEngine.WithLegacyConverter(converter));

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.True(item.ShowLegacyConversionNote);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.Equal(ws.PathFor("English_Unicode.docx"), item.OutputPath);
        Assert.Equal(sourceHash, Sha256(source));
        Assert.Single(item.ResultWarnings);
    }

    [Fact]
    public async Task Legacy_Doc_When_Microsoft_Word_Is_Missing_Shows_Non_Retryable_Error()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime", "BaoCao.doc");
        var converter = new FakeLegacyConverter { IsAvailable = false };
        var (vm, _, _) = TestHelpers.CreateViewModel(FakeEngine.WithLegacyConverter(converter));

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Error, item.State);
        Assert.Equal("Cần Microsoft Word để chuyển .doc", item.ErrorTitle);
        Assert.Contains("lưu thành .docx", item.ErrorDetail);
        Assert.False(item.IsRetryable);
        Assert.Equal("Cần Microsoft Word để chuyển .doc", item.Subline);
        Assert.Equal(0, converter.Calls);
        Assert.Equal("Sửa 0 tệp", vm.PrimaryLabel);

        await vm.RetryItemAsync(item);
        Assert.Equal(FileItemState.Error, item.State);
        Assert.Equal(0, converter.Calls);
    }

    [Fact]
    public async Task Legacy_Doc_Conversion_Failure_Is_Retryable_And_Retry_Succeeds()
    {
        using var ws = new TempWorkspace();
        var source = CopyLegacyFixture(ws, "01_tcvn3_vntime", "BaoCao.doc");
        var converter = new FakeLegacyConverter
        {
            OnConvert = (_, _) => throw new InvalidOperationException("Word crashed"),
        };
        var (vm, _, _) = TestHelpers.CreateViewModel(FakeEngine.WithLegacyConverter(converter));

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Error, item.State);
        Assert.Equal("Không chuyển được tệp .doc", item.ErrorTitle);
        Assert.True(item.IsRetryable);
        Assert.Equal(new[] { "BaoCao.doc" }, ws.FileNames());

        // Next conversion succeeds; Retry re-runs analysis and the item becomes Ready.
        converter.OnConvert = null;
        converter.SourceDocxPath = Repo.FixturePath("01_tcvn3_vntime");
        await vm.RetryItemAsync(item);

        Assert.Equal(FileItemState.Ready, item.State);
        Assert.True(item.ShowLegacyConversionNote);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
    }

    [Fact]
    public async Task Legacy_Doc_With_Macro_Is_Shown_As_Macro_File()
    {
        using var ws = new TempWorkspace();
        var source = ws.PathFor("Macro.doc");
        File.WriteAllBytes(source, new byte[] { 1, 2, 3 });
        var engine = new FakeEngine
        {
            AnalyzeHandler = (path, _, _) => throw new WordKeyException(
                WordKeyErrorCode.UnsupportedFormat,
                "Tệp có macro (.doc). Lưu tệp không có macro thành .docx trong Word rồi thử lại.",
                path),
        };
        var (vm, _, _) = TestHelpers.CreateViewModel(engine);

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Error, item.State);
        Assert.Equal("Tệp có macro (.doc)", item.ErrorTitle);
        Assert.Contains("macro", item.ErrorDetail);
        Assert.False(item.IsRetryable);
    }

    [Fact]
    public async Task Legacy_Doc_With_Junk_Content_Shows_Cannot_Read_Error()
    {
        using var ws = new TempWorkspace();
        var source = ws.PathFor("Old.doc");
        File.WriteAllBytes(source, new byte[] { 1, 2, 3 });
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Error, item.State);
        Assert.Equal("Không đọc được tệp", item.ErrorTitle);
        Assert.False(item.IsRetryable);
        Assert.False(item.ShowLegacyConversionNote);
    }

    [Fact]
    public async Task Folder_Drop_Accepts_Docx_And_Doc_Top_Level_Only()
    {
        using var ws = new TempWorkspace();
        ws.CopyFixture("13_already_clean", "clean.docx");
        CopyLegacyFixture(ws, "01_tcvn3_vntime", "legacy.doc");
        var nested = Path.Combine(ws.Directory, "nested");
        Directory.CreateDirectory(nested);
        File.Copy(Repo.LegacyDocFixturePath("01_tcvn3_vntime"), Path.Combine(nested, "nested.doc"));
        File.WriteAllBytes(ws.PathFor("macro.docm"), new byte[] { 1 });

        var converter = new FakeLegacyConverter { SourceDocxPath = Repo.FixturePath("13_already_clean") };
        var (vm, _, engine) = TestHelpers.CreateViewModel(FakeEngine.WithLegacyConverter(converter));

        await vm.AddPathsAsync(new[] { ws.Directory });

        Assert.Equal(2, vm.Files.Count);
        Assert.Equal("clean.docx", vm.Files[0].FileName);
        Assert.Equal(FileItemState.Clean, vm.Files[0].State);
        Assert.Equal("legacy.doc", vm.Files[1].FileName);
        Assert.Equal(FileItemState.Clean, vm.Files[1].State);
        Assert.DoesNotContain(vm.Files, f => f.FileName == "nested.doc");
        Assert.DoesNotContain(vm.Files, f => f.FileName == "macro.docm");
        Assert.Equal(2, engine.AnalyzeCalls.Count);
        Assert.Equal(1, converter.Calls);
    }
}
