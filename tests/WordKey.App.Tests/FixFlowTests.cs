using System.Security.Cryptography;
using WordKey.App.ViewModels;
using WordKey.Engine;
using WordKey.Engine.Models;

namespace WordKey.App.Tests;

public class FixFlowTests
{
    private static string Sha256(string path)
    {
        using var stream = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(stream));
    }

    [Fact]
    public async Task Fix_Single_Tcvn3_File_Produces_Output_And_Open_File_Cta()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var sourceHash = Sha256(source);
        var (vm, shell, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        await vm.FixAllAsync();

        var output = ws.PathFor("01_tcvn3_vntime_Unicode.docx");
        Assert.True(File.Exists(output));
        Assert.Equal(sourceHash, Sha256(source));
        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.True(item.IsFixed);
        Assert.Equal("Đã sửa", item.BadgeText);
        Assert.Equal("Đã lưu 01_tcvn3_vntime_Unicode.docx", item.Subline);
        Assert.Equal("01_tcvn3_vntime_Unicode.docx", item.DetailTitle);
        Assert.Equal(output, item.TargetFilePath);
        Assert.Equal(output, item.OutputPath);
        Assert.Equal("01_tcvn3_vntime_Unicode.docx", item.ResultOutputFileName);
        Assert.True(item.ShowFixedSection);
        Assert.False(item.ShowPlanSections);
        Assert.False(item.IsSelected == false);
        Assert.True(item.CanOpenTarget);
        Assert.True(item.IsSelected);
        Assert.Equal("Đã sửa 1 tệp", vm.StatusText);
        Assert.Equal("1 tệp · 1 đã sửa", vm.SummaryText);
        Assert.False(vm.IsProgressVisible);
        Assert.Equal(PrimaryActionMode.OpenFile, vm.PrimaryMode);
        Assert.Equal("Mở tệp", vm.PrimaryLabel);
        Assert.True(vm.IsCtaVisible);
        Assert.True(vm.IsCtaPrimary);
        Assert.True(vm.IsSecondaryActionVisible);
        Assert.Equal("Mở thư mục", vm.SecondaryActionText);

        Assert.False(engine.FixCalls[0].Options.OverrideExceptions);
        Assert.Empty(engine.FixCalls[0].Options.Selections);
        Assert.Equal(NormalizationPreset.UnicodeNfcTimesNewRoman, engine.FixCalls[0].Options.Preset);

        Assert.Equal("Đã sửa 6 đoạn · 6 run · font .VnTime, Calibri +4 → Times New Roman", item.FixedSummaryLine);
        Assert.True(item.HasFixedSummary);
        Assert.False(item.HasFixedExceptions);
        Assert.Empty(item.FixedExceptionItems);
        Assert.False(item.HasResultWarnings);

        // Primary → open result file; secondary → reveal result file in folder.
        Assert.True(vm.PrimaryCommand.CanExecute(null));
        vm.PrimaryCommand.Execute(null);
        Assert.Equal(new[] { output }, shell.OpenedFiles);
        Assert.True(vm.SecondaryActionCommand.CanExecute(null));
        vm.SecondaryActionCommand.Execute(null);
        Assert.Equal(new[] { output }, shell.OpenedFolders);

        // Enter on a fixed selected file opens it as well.
        await vm.ExecuteEnterAsync();
        Assert.Equal(2, shell.OpenedFiles.Count);
        Assert.Equal(output, shell.OpenedFiles[^1]);

        // In-panel buttons use the same shell service.
        item.OpenFileCommand.Execute(null);
        item.OpenFolderCommand.Execute(null);
        Assert.Equal(3, shell.OpenedFiles.Count);
        Assert.Equal(2, shell.OpenedFolders.Count);
    }

    [Fact]
    public async Task Fix_Second_Time_Uses_Collision_Name()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var (vm, _, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        await vm.FixAllAsync();
        var first = Assert.Single(vm.Files).OutputPath!;
        Assert.Equal(ws.PathFor("01_tcvn3_vntime_Unicode.docx"), first);

        // Remove the fixed row and add the source again → second output gets " (2)".
        vm.RemoveFile(vm.Files[0]);
        Assert.True(vm.IsEmpty);
        await vm.AddPathsAsync(new[] { source });
        await vm.FixAllAsync();

        var second = Assert.Single(vm.Files).OutputPath!;
        Assert.Equal(ws.PathFor("01_tcvn3_vntime_Unicode (2).docx"), second);
        Assert.True(File.Exists(first));
        Assert.True(File.Exists(second));
        Assert.Contains("Đã lưu 01_tcvn3_vntime_Unicode (2).docx", vm.Files[0].Subline);
    }

    [Fact]
    public async Task Fix_Multiple_Files_Uses_Open_Folder_Cta_And_Tracks_Selected_Fixed_File()
    {
        using var ws = new TempWorkspace();
        var first = ws.CopyFixture("01_tcvn3_vntime");
        var second = ws.CopyFixture("02_vni_times");
        var clean = ws.CopyFixture("13_already_clean");
        var (vm, shell, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { first, second, clean });

        Assert.Equal("3 tệp · 2 cần sửa", vm.SummaryText);
        Assert.Equal("Sửa 2 tệp", vm.PrimaryLabel);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, vm.Files[0].State);
        Assert.Equal(FileItemState.Fixed, vm.Files[1].State);
        Assert.Equal(FileItemState.Clean, vm.Files[2].State);
        Assert.Equal("3 tệp · 2 đã sửa", vm.SummaryText);
        Assert.Equal("Đã sửa 2 tệp", vm.StatusText);
        Assert.Equal(PrimaryActionMode.OpenFolder, vm.PrimaryMode);
        Assert.Equal("Mở thư mục", vm.PrimaryLabel);
        Assert.True(vm.IsSecondaryActionVisible);
        Assert.Equal("Mở tệp", vm.SecondaryActionText);

        var firstOutput = ws.PathFor("01_tcvn3_vntime_Unicode.docx");
        var secondOutput = ws.PathFor("02_vni_times_Unicode.docx");
        Assert.True(File.Exists(firstOutput));
        Assert.True(File.Exists(secondOutput));
        Assert.Equal("Đã lưu 02_vni_times_Unicode.docx", vm.Files[1].Subline);

        // First row is selected and fixed: primary reveals its output folder, secondary opens it.
        vm.PrimaryCommand.Execute(null);
        Assert.Equal(new[] { firstOutput }, shell.OpenedFolders);
        vm.SecondaryActionCommand.Execute(null);
        Assert.Equal(new[] { firstOutput }, shell.OpenedFiles);

        // Selecting the second fixed row retargets both actions.
        vm.SelectedFile = vm.Files[1];
        Assert.True(vm.Files[1].IsSelected);
        Assert.False(vm.Files[0].IsSelected);
        vm.PrimaryCommand.Execute(null);
        Assert.Equal(secondOutput, shell.OpenedFolders[^1]);
        vm.SecondaryActionCommand.Execute(null);
        Assert.Equal(secondOutput, shell.OpenedFiles[^1]);

        // Selecting the clean row: multi-fix primary still opens the results folder; no fixed selection → no secondary.
        vm.SelectedFile = vm.Files[2];
        Assert.Equal("Mở thư mục", vm.PrimaryLabel);
        Assert.False(vm.IsSecondaryActionVisible);
        Assert.False(vm.SecondaryActionCommand.CanExecute(null));
        vm.PrimaryCommand.Execute(null);
        Assert.Equal(firstOutput, shell.OpenedFolders[^1]);

        // Adding a fresh file later resets the status summary but keeps fixed rows.
        var third = ws.CopyFixture("03_viqr_plain", "third.docx");
        await vm.AddPathsAsync(new[] { third });
        Assert.Equal(4, vm.Files.Count);
        Assert.Equal("4 tệp · 1 cần sửa · 2 đã sửa", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
    }

    [Fact]
    public async Task Fix_Single_Fixed_Plus_Clean_Files_Keeps_Open_File_Cta()
    {
        using var ws = new TempWorkspace();
        var a = ws.CopyFixture("02_vni_times");
        var b = ws.CopyFixture("13_already_clean", "clean.docx");
        var (vm, shell, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { a, b });
        Assert.Equal("2 tệp · 1 cần sửa", vm.SummaryText);

        await vm.FixAllAsync();

        Assert.Equal("2 tệp · 1 đã sửa", vm.SummaryText);
        Assert.Equal("Đã sửa 1 tệp", vm.StatusText);
        Assert.Equal(PrimaryActionMode.OpenFile, vm.PrimaryMode);
        Assert.Equal("Mở tệp", vm.PrimaryLabel);
        Assert.Equal("Mở thư mục", vm.SecondaryActionText);
        vm.SecondaryActionCommand.Execute(null);
        Assert.Equal(new[] { ws.PathFor("02_vni_times_Unicode.docx") }, shell.OpenedFolders);
    }

    [Fact]
    public async Task Fix_FontOnly_File_Is_Reported_As_Font_Normalization()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("12_english_in_legacy_fonts");
        var (vm, _, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.Equal("12_english_in_legacy_fonts_Unicode.docx", item.ResultOutputFileName);
        Assert.Equal("Đã chuẩn hóa font Calibri, Courier +4 → Times New Roman", item.FixedSummaryLine);
        Assert.Equal("Đã sửa 1 tệp", vm.StatusText);
        Assert.Equal(PrimaryActionMode.OpenFile, vm.PrimaryMode);
    }

    [Fact]
    public async Task Fix_Fixture10_Preserves_And_Reports_Exceptions_By_Default()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("10_equations_symbols");
        var (vm, _, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        Assert.True(item.HasExceptions);
        Assert.Equal(5, item.ExceptionLines.Count);
        Assert.StartsWith("Giữ nguyên: ", item.ExceptionsSummaryLine);
        Assert.Contains("1 công thức (Cambria Math)", item.ExceptionsSummaryLine);
        Assert.Contains("2 ký hiệu (Wingdings)", item.ExceptionsSummaryLine);
        Assert.False(item.ShowOverrideNote);

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.True(item.HasFixedExceptions);
        var fixedItems = item.FixedExceptionItems;
        Assert.Equal(5, fixedItems.Count);
        Assert.Contains("1 công thức (Cambria Math)", fixedItems);
        Assert.Contains("1 ký hiệu (Symbol)", fixedItems);
        Assert.Contains("2 ký hiệu (Wingdings)", fixedItems);
        Assert.Contains("1 ký hiệu đầu dòng (Symbol)", fixedItems);
        Assert.Contains("1 ký hiệu đầu dòng (Wingdings)", fixedItems);
        Assert.StartsWith("Giữ nguyên: ", item.FixedExceptionsLine);
        Assert.Equal("Đã chuẩn hóa font Calibri, Arial +3 → Times New Roman", item.FixedSummaryLine);
        Assert.Equal("Đã sửa 1 tệp", vm.StatusText);
        Assert.True(File.Exists(item.OutputPath));
    }

    [Fact]
    public async Task Override_Toggle_Reanalyzes_And_Fix_Drops_Exceptions()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("10_equations_symbols");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        Assert.Equal(FileItemState.Ready, item.State);
        Assert.False(vm.OverrideExceptions);
        Assert.Equal("Bật ghi đè ngoại lệ", vm.OverrideToggleLabel);
        Assert.True(vm.CanToggleOverride);
        Assert.False(item.IsOverrideActive);
        Assert.Single(engine.AnalyzeCalls);
        Assert.False(engine.AnalyzeCalls[0].OverrideExceptions);

        await vm.SetOverrideExceptionsAsync(true);

        Assert.True(vm.OverrideExceptions);
        Assert.Equal("Tắt ghi đè ngoại lệ", vm.OverrideToggleLabel);
        Assert.Equal(2, engine.AnalyzeCalls.Count);
        Assert.True(engine.AnalyzeCalls[^1].OverrideExceptions);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.True(item.IsOverrideActive);
        Assert.True(item.ShowOverrideNote);
        Assert.False(item.HasExceptions);
        Assert.Empty(item.ExceptionLines);
        Assert.Equal(string.Empty, item.ExceptionsSummaryLine);
        Assert.True(vm.CanToggleOverride);

        await vm.FixAllAsync();

        var call = Assert.Single(engine.FixCalls);
        Assert.True(call.Options.OverrideExceptions);
        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.False(item.HasFixedExceptions);
        Assert.Empty(item.FixedExceptionItems);
        Assert.Equal("Đã chuẩn hóa font Calibri, Arial +3 → Times New Roman", item.FixedSummaryLine);
        var output = ws.PathFor("10_equations_symbols_Unicode.docx");
        Assert.Equal(output, item.OutputPath);
        Assert.True(File.Exists(output));

        // Turning the override off does not touch files that are already fixed.
        await vm.SetOverrideExceptionsAsync(false);
        Assert.False(vm.OverrideExceptions);
        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.Equal(2, engine.AnalyzeCalls.Count);
    }

    [Fact]
    public async Task Override_Toggle_Off_Restores_Exception_Reporting()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("10_equations_symbols");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        await vm.SetOverrideExceptionsAsync(true);
        Assert.False(item.HasExceptions);
        await vm.SetOverrideExceptionsAsync(false);

        Assert.Equal(FileItemState.Ready, item.State);
        Assert.True(item.HasExceptions);
        Assert.Equal(5, item.ExceptionLines.Count);
        Assert.False(item.ShowOverrideNote);
        Assert.Equal(3, engine.AnalyzeCalls.Count);
        Assert.False(engine.AnalyzeCalls[^1].OverrideExceptions);
        Assert.Empty(engine.FixCalls);
    }

    [Fact]
    public async Task KeepOriginal_For_All_Text_Issues_Normalizes_Fonts_Only()
    {
        using var ws = new TempWorkspace();
        var fixture = ws.CopyFixture("01_tcvn3_vntime", "keep.docx");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { fixture });
        var item = Assert.Single(vm.Files);
        var originalTexts = item.Issues.Select(i => i.OriginalText).ToList();

        foreach (var issue in item.Issues)
        {
            issue.SelectedOption = issue.Options[^1]; // Giữ nguyên
        }

        Assert.All(item.Issues, i => Assert.True(i.IsOverridden));
        Assert.Empty(item.IssueGroups);
        Assert.Equal("Font .VnTime, Calibri +4 → Times New Roman", item.Subline);
        Assert.Equal(FileItemState.Ready, item.State);

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, item.State);
        var selections = engine.FixCalls[0].Options.Selections;
        Assert.Equal(6, selections.Count);
        Assert.All(selections, s => Assert.True(s.KeepOriginal));
        Assert.Equal("Đã chuẩn hóa font .VnTime, Calibri +4 → Times New Roman", item.FixedSummaryLine);
        Assert.DoesNotContain("Đã sửa", item.FixedSummaryLine);
        var output = item.OutputPath!;
        Assert.True(File.Exists(output));
        var xml = TestDocx.ReadEntry(output, "word/document.xml");
        Assert.All(originalTexts, text => Assert.Contains(text, xml));
    }

    [Fact]
    public async Task Cancel_With_Cta_Cancel_Button_Keeps_Finished_Files_And_Restores_Pending_Ones()
    {
        using var ws = new TempWorkspace();
        var first = ws.CopyFixture("01_tcvn3_vntime", "a.docx");
        var second = ws.CopyFixture("02_vni_times", "b.docx");
        var third = ws.CopyFixture("03_viqr_plain", "c.docx");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { first, second });
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var blockSecondFile = true;
        engine.FixHandler = async (path, options, ct) =>
        {
            if (Path.GetFileName(path) == "a.docx" || !blockSecondFile)
            {
                return await engine.FixRealAsync(path, options, ct);
            }

            blockSecondFile = false;
            started.TrySetResult();
            var never = new TaskCompletionSource<FixResult>(TaskCreationOptions.RunContinuationsAsynchronously);
            using var registration = ct.Register(() => never.TrySetCanceled(ct));
            return await never.Task;
        };

        var fixTask = vm.FixAllAsync();
        await started.Task.WaitAsync(TimeSpan.FromSeconds(5));

        Assert.True(vm.IsFixing);
        Assert.Equal(FileItemState.Fixed, vm.Files[0].State);
        Assert.Equal(FileItemState.Fixing, vm.Files[1].State);
        Assert.Equal("Đang sửa 2/2…", vm.StatusText);
        Assert.True(vm.IsProgressVisible);
        Assert.Equal(PrimaryActionMode.Cancel, vm.PrimaryMode);
        Assert.Equal("Hủy", vm.PrimaryLabel);
        Assert.True(vm.IsCtaSecondary);
        Assert.False(vm.IsCtaPrimary);
        Assert.False(vm.AddFilesCommand.CanExecute(null));
        Assert.False(vm.ToggleOverrideCommand.CanExecute(null));
        Assert.False(vm.CanToggleOverride);
        Assert.False(vm.IsSecondaryActionVisible);

        // Guards while fixing: add / remove / override are ignored.
        await vm.AddPathsAsync(new[] { third });
        vm.RemoveFile(vm.Files[0]);
        await vm.SetOverrideExceptionsAsync(true);
        Assert.Equal(2, vm.Files.Count);
        Assert.False(vm.OverrideExceptions);

        // Primary CTA is now "Hủy".
        Assert.True(vm.PrimaryCommand.CanExecute(null));
        vm.PrimaryCommand.Execute(null);
        await fixTask.WaitAsync(TimeSpan.FromSeconds(5));

        Assert.False(vm.IsFixing);
        Assert.Equal(FileItemState.Fixed, vm.Files[0].State);
        Assert.Equal(FileItemState.Ready, vm.Files[1].State);
        Assert.Equal("Đã hủy · đã sửa 1 tệp", vm.StatusText);
        Assert.True(vm.IsProgressVisible == false);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
        Assert.Equal("2 tệp · 1 cần sửa · 1 đã sửa", vm.SummaryText);
        Assert.True(File.Exists(ws.PathFor("a_Unicode.docx")));
        Assert.False(File.Exists(ws.PathFor("b_Unicode.docx")));
        Assert.Equal(1, vm.FixedCount);
        Assert.Equal(1, vm.ReadyCount);
        Assert.True(vm.AddFilesCommand.CanExecute(null));
        Assert.True(vm.ToggleOverrideCommand.CanExecute(null));

        // The pending file is intact and can be fixed afterwards.
        await vm.FixAllAsync();
        Assert.Equal(FileItemState.Fixed, vm.Files[1].State);
        Assert.True(File.Exists(ws.PathFor("b_Unicode.docx")));
        Assert.Equal("2 tệp · 2 đã sửa", vm.SummaryText);
        Assert.Equal("Đã sửa 1 tệp", vm.StatusText);
        Assert.Equal(PrimaryActionMode.OpenFolder, vm.PrimaryMode);
    }

    [Fact]
    public async Task Cancel_Only_File_Reports_Canceled_And_Returns_To_Ready()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        engine.FixHandler = async (path, options, ct) =>
        {
            started.TrySetResult();
            var never = new TaskCompletionSource<FixResult>(TaskCreationOptions.RunContinuationsAsynchronously);
            using var registration = ct.Register(() => never.TrySetCanceled(ct));
            return await never.Task;
        };

        var fixTask = vm.FixAllAsync();
        await started.Task.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.Equal("Đang sửa 1/1…", vm.StatusText);
        vm.CancelFix();
        await fixTask.WaitAsync(TimeSpan.FromSeconds(5));

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Equal("Đã hủy", vm.StatusText);
        Assert.Equal("1 tệp · 1 cần sửa", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
        Assert.DoesNotContain(ws.FileNames(), n => n.Contains("_Unicode"));
    }

    [Fact]
    public async Task Analyze_Error_Is_Retryable_And_Retry_Reanalyzes()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("13_already_clean");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        var shouldFail = true;
        engine.AnalyzeHandler = (path, options, ct) => shouldFail
            ? Task.FromException<DocumentAnalysis>(
                new WordKeyException(WordKeyErrorCode.FileLocked, "Không đọc được tệp. Tệp có thể đang được mở hoặc bị khóa.", path))
            : engine.AnalyzeRealAsync(path, options);

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Error, item.State);
        Assert.Equal("Tệp đang được mở khóa", item.ErrorTitle);
        Assert.Equal("Tệp đang được mở. Đóng tệp trong Word rồi thử lại.", item.ErrorDetail);
        Assert.True(item.IsRetryable);
        Assert.Equal("Tệp đang được mở khóa", item.Subline);
        Assert.Equal("1 tệp · 1 lỗi", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.Disabled, vm.PrimaryMode);
        Assert.Equal("Sửa 0 tệp", vm.PrimaryLabel);
        Assert.False(vm.PrimaryCommand.CanExecute(null));

        shouldFail = false;
        await vm.RetryItemAsync(item);

        Assert.Equal(FileItemState.Clean, item.State);
        Assert.False(item.IsRetryable);
        Assert.Equal(2, engine.AnalyzeCalls.Count);
        Assert.Equal("Tất cả tệp đã đúng chuẩn.", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Hidden, vm.PrimaryMode);
    }

    [Fact]
    public async Task Fix_Error_For_One_File_Does_Not_Block_Others_And_Can_Be_Retried()
    {
        using var ws = new TempWorkspace();
        var first = ws.CopyFixture("01_tcvn3_vntime", "a.docx");
        var second = ws.CopyFixture("02_vni_times", "b.docx");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { first, second });
        var attempts = 0;
        engine.FixHandler = (path, options, ct) =>
        {
            if (Path.GetFileName(path) == "a.docx" && Interlocked.Increment(ref attempts) == 1)
            {
                return Task.FromException<FixResult>(
                    new WordKeyException(WordKeyErrorCode.IoError, "Không ghi được vào thư mục.", path));
            }

            return engine.FixRealAsync(path, options, ct);
        };

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Error, vm.Files[0].State);
        Assert.Equal("Không ghi được vào thư mục", vm.Files[0].ErrorTitle);
        Assert.Equal("Không ghi được vào thư mục. Kiểm tra quyền ghi rồi thử lại.", vm.Files[0].ErrorDetail);
        Assert.True(vm.Files[0].IsRetryable);
        Assert.False(File.Exists(ws.PathFor("a_Unicode.docx")));
        Assert.Equal(FileItemState.Fixed, vm.Files[1].State);
        Assert.True(File.Exists(ws.PathFor("b_Unicode.docx")));
        Assert.Equal("Đã sửa 1 tệp", vm.StatusText);
        Assert.Equal("2 tệp · 1 đã sửa · 1 lỗi", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.OpenFile, vm.PrimaryMode);
        Assert.Equal("Mở tệp", vm.PrimaryLabel);
        Assert.Equal("Mở thư mục", vm.SecondaryActionText);

        await vm.RetryItemAsync(vm.Files[0]);

        Assert.Equal(FileItemState.Ready, vm.Files[0].State);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
        Assert.Equal("2 tệp · 1 cần sửa · 1 đã sửa", vm.SummaryText);

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, vm.Files[0].State);
        Assert.Equal(2, vm.FixedCount);
        Assert.True(File.Exists(ws.PathFor("a_Unicode.docx")));
        Assert.Equal("2 tệp · 2 đã sửa", vm.SummaryText);
        Assert.Equal("Đã sửa 1 tệp", vm.StatusText);
        Assert.Equal(PrimaryActionMode.OpenFolder, vm.PrimaryMode);
        Assert.Equal("Mở thư mục", vm.PrimaryLabel);
        Assert.Equal("Mở tệp", vm.SecondaryActionText);
    }

    [Fact]
    public async Task Fix_Result_With_Changed_False_Becomes_Clean_Without_Copy()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);
        engine.FixHandler = (path, options, ct) => Task.FromResult(new FixResult(
            path, null, false, 0, 0, Array.Empty<ExceptionSummary>(), Array.Empty<string>()));

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Clean, item.State);
        Assert.Null(item.OutputPath);
        Assert.Equal("Không có lỗi · Times New Roman", item.Subline);
        Assert.Equal("Tất cả tệp đã đúng chuẩn.", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Hidden, vm.PrimaryMode);
        Assert.Equal("1 tệp", vm.SummaryText);
        Assert.Equal(new[] { "01_tcvn3_vntime.docx" }, ws.FileNames());
    }

    [Fact]
    public async Task Warning_From_Fix_Result_Is_Surfaced()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("13_already_clean", "warn.docx");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);
        var fakeAnalysis = new DocumentAnalysis(
            source,
            NeedsFix: false,
            RequiresReview: false,
            Issues: Array.Empty<RunIssue>(),
            Exceptions: Array.Empty<ExceptionSummary>(),
            SourceFonts: new[] { "Calibri" },
            AffectedParagraphCount: 0,
            FontDeclarationsToChange: 1);
        item.BeginAnalyze(false);
        item.ApplyAnalysis(fakeAnalysis, false);
        Assert.Equal(FileItemState.Ready, item.State);
        engine.FixHandler = (path, options, ct) => Task.FromResult(new FixResult(
            path, ws.PathFor("warn_Unicode.docx"), true, 0, 1, Array.Empty<ExceptionSummary>(),
            new[] { "Một số nội dung đồ họa không được chuẩn hóa." }));
        File.Copy(source, ws.PathFor("warn_Unicode.docx"));

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.True(item.HasResultWarnings);
        Assert.Equal(new[] { "Một số nội dung đồ họa không được chuẩn hóa." }, item.ResultWarnings);
        Assert.True(item.CanOpenTarget);
    }
}
