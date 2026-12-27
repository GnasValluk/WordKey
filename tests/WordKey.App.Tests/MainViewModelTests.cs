using WordKey.App.ViewModels;
using WordKey.Engine.Models;

namespace WordKey.App.Tests;

public class MainViewModelTests
{
    [Fact]
    public void Fresh_ViewModel_Is_Empty()
    {
        var (vm, _, _) = TestHelpers.CreateViewModel();

        Assert.True(vm.IsEmpty);
        Assert.False(vm.HasFiles);
        Assert.Empty(vm.Files);
        Assert.Null(vm.SelectedFile);
        Assert.Equal(string.Empty, vm.SummaryText);
        Assert.Equal(string.Empty, vm.StatusText);
        Assert.Equal("Unicode NFC · Times New Roman", vm.PresetLabel);
        Assert.Equal(PrimaryActionMode.Disabled, vm.PrimaryMode);
        Assert.Equal("Sửa 0 tệp", vm.PrimaryLabel);
        Assert.False(vm.PrimaryCommand.CanExecute(null));
        Assert.False(vm.IsSecondaryActionVisible);
        Assert.False(vm.IsProgressVisible);
        Assert.False(vm.IsHintVisible);
        Assert.False(vm.IsAnyOverlayOpen);
    }

    [Fact]
    public async Task Analyze_Tcvn3_Fixture_Becomes_Ready_With_Summary_And_Cta()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Same(item, vm.SelectedFile);
        Assert.True(item.IsSelected);
        Assert.True(vm.HasSelection);
        Assert.False(vm.IsEmpty);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.True(item.IsReady);
        Assert.Equal("01_tcvn3_vntime.docx", item.FileName);
        Assert.Equal("Sẵn sàng", item.BadgeText);
        Assert.True(item.HasBadge);
        Assert.Equal("TCVN3 · 6 đoạn · 1.00", item.Subline);
        Assert.Equal("1 tệp · 1 cần sửa", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
        Assert.True(vm.IsCtaVisible);
        Assert.True(vm.IsCtaPrimary);
        Assert.False(vm.IsCtaSecondary);
        Assert.True(vm.PrimaryCommand.CanExecute(null));
        Assert.False(vm.IsProgressVisible);
        Assert.Equal(string.Empty, vm.StatusText);
        Assert.True(vm.AddFilesCommand.CanExecute(null));

        // Detail panel: one grouped text issue line, 4 of 6 source fonts listed + overflow.
        var group = Assert.Single(item.IssueGroups);
        Assert.Equal("TCVN3", group.Label);
        Assert.Equal("6 đoạn, 6 run", group.Detail);
        Assert.Equal("Tin cậy thấp nhất 1.00", group.ConfidenceText);
        Assert.Equal(6, item.Issues.Count);
        Assert.Empty(item.Choices);
        Assert.True(item.ShowPlanSections);
        Assert.True(item.HasIssueGroups);
        Assert.Equal(4, item.FontSwaps.Count);
        Assert.Equal(".VnTime → Times New Roman", item.FontSwaps[0]);
        Assert.True(item.HasExtraFonts);
        Assert.Equal("+2 font khác", item.ExtraFontsText);
        Assert.False(item.HasExceptions);
        Assert.False(item.HasChoices);
        Assert.True(item.ShowDetailsToggle);
        Assert.False(item.IsDetailsExpanded);
        Assert.Equal("Xem chi tiết ▾", item.DetailsToggleText);

        item.ToggleDetailsCommand.Execute(null);
        Assert.True(item.IsDetailsExpanded);
        Assert.Equal("Thu gọn ▴", item.DetailsToggleText);
        item.ToggleDetailsCommand.Execute(null);
        Assert.False(item.IsDetailsExpanded);

        // First inline issue detail carries the location, confidence and codec options.
        var issue = item.Issues[0];
        Assert.Contains("Nội dung · đoạn", issue.Location);
        Assert.Contains("·", issue.ConfidenceText);
        Assert.Equal(9, issue.Options.Count); // Auto + 7 concrete codecs + Keep
        Assert.Equal("Tự động", issue.Options[0].Label);
        Assert.Equal("Giữ nguyên", issue.Options[^1].Label);
        Assert.True(issue.IsAuto);
        Assert.False(issue.IsOverridden);
        Assert.Equal(issue.Issue.SuggestedText, issue.SuggestedText);
        Assert.NotEqual(issue.Issue.OriginalText, issue.SuggestedText);
        Assert.Equal("TCVN3/ABC", issue.PreviewCaption);
    }

    [Fact]
    public async Task Analyze_Clean_Fixture_Hides_Cta_And_Shows_All_Clean_Status()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("13_already_clean");
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Clean, item.State);
        Assert.True(item.IsClean);
        Assert.Equal("Đã chuẩn", item.BadgeText);
        Assert.Equal("Không có lỗi · Times New Roman", item.Subline);
        Assert.Equal("1 tệp", vm.SummaryText);
        Assert.Equal("Tất cả tệp đã đúng chuẩn.", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Hidden, vm.PrimaryMode);
        Assert.False(vm.IsCtaVisible);
        Assert.Equal(string.Empty, vm.PrimaryLabel);
        Assert.False(vm.PrimaryCommand.CanExecute(null));
        Assert.False(vm.IsSecondaryActionVisible);
        Assert.True(item.ShowCleanMessage);
        Assert.False(item.ShowPlanSections);
        Assert.Equal("Tệp đã đúng Unicode NFC và Times New Roman.", item.CleanMessage);
        Assert.False(item.ShowDetailsToggle);
        Assert.False(vm.IsProgressVisible);
    }

    [Fact]
    public async Task Analyze_FontOnly_Fixture_Is_Ready_For_Font_Normalization()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("12_english_in_legacy_fonts");
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Equal("Font Calibri, Courier +4 → Times New Roman", item.Subline);
        Assert.Empty(item.IssueGroups);
        Assert.Empty(item.Issues);
        Assert.False(item.HasIssues);
        Assert.False(item.ShowDetailsToggle);
        Assert.Equal(4, item.FontSwaps.Count);
        Assert.Equal("+2 font khác", item.ExtraFontsText);
        Assert.Equal("1 tệp · 1 cần sửa", vm.SummaryText);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
    }

    [Fact]
    public async Task Analyze_Mixed_Codecs_Shows_Combined_Subline_And_Groups()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("07_mixed_codecs");
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Equal("TCVN3 + VNI + VIQR + VISCII + Mojibake CP1252 + NFD · 3 đoạn · 0.99", item.Subline);
        Assert.Equal(6, item.IssueGroups.Count);
        var viqr = item.IssueGroups.Single(g => g.Label == "VIQR");
        Assert.Equal("2 đoạn, 2 run", viqr.Detail);
        Assert.StartsWith("Tin cậy thấp nhất ", viqr.ConfidenceText);
        Assert.All(item.IssueGroups, g => Assert.Contains("đoạn, ", g.Detail));
        Assert.Equal(7, item.Issues.Count);
    }

    [Fact]
    public async Task Unsupported_Word_Extensions_Create_Error_Rows_And_Other_Files_Show_Hint()
    {
        using var ws = new TempWorkspace();
        var docx = ws.CopyFixture("13_already_clean", "BaoCao.docx");
        var doc = ws.PathFor("BaoCao.doc");
        var docm = ws.PathFor("Macro.docm");
        var pdf = ws.PathFor("scan.pdf");
        var txt = ws.PathFor("note.txt");
        File.WriteAllBytes(doc, new byte[] { 1, 2, 3 });
        File.WriteAllBytes(docm, new byte[] { 1, 2, 3 });
        File.WriteAllBytes(pdf, new byte[] { 1, 2, 3 });
        File.WriteAllBytes(txt, new byte[] { 1, 2, 3 });
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { docx, pdf, doc, docm, txt });

        Assert.Equal(3, vm.Files.Count);
        Assert.Equal(FileItemState.Clean, vm.Files[0].State);
        Assert.Equal("BaoCao.docx", vm.Files[0].FileName);

        // A .doc is accepted for analysis; junk bytes fail the CFB/FIB probe (no Word conversion attempted).
        var docItem = vm.Files[1];
        Assert.Equal(FileItemState.Error, docItem.State);
        Assert.True(docItem.IsError);
        Assert.Equal("Không đọc được tệp", docItem.ErrorTitle);
        Assert.Equal("Không đọc được tệp này.", docItem.ErrorDetail);
        Assert.False(docItem.IsRetryable);
        Assert.False(docItem.HasBadge);
        Assert.False(docItem.ShowPlanSections);

        var docmItem = vm.Files[2];
        Assert.Equal(FileItemState.Error, docmItem.State);
        Assert.Equal("Không hỗ trợ .docm", docmItem.ErrorTitle);
        Assert.Equal("Bản này chỉ hỗ trợ .docx và .doc. Không xử lý tệp .docm.", docmItem.ErrorDetail);
        Assert.False(docmItem.IsRetryable);

        Assert.Equal("Chỉ hỗ trợ .docx và .doc.", vm.HintText);
        Assert.True(vm.IsHintVisible);
        Assert.Equal("3 tệp · 2 lỗi", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.Disabled, vm.PrimaryMode);
        Assert.Equal("Sửa 0 tệp", vm.PrimaryLabel);
        Assert.False(vm.PrimaryCommand.CanExecute(null));
        Assert.False(vm.IsSecondaryActionVisible);

        // Non-retryable rows ignore RetryItemAsync.
        await vm.RetryItemAsync(docItem);
        Assert.Equal(FileItemState.Error, docItem.State);
    }

    [Fact]
    public async Task Unsupported_File_Hint_Disappears_After_Three_Seconds()
    {
        using var ws = new TempWorkspace();
        var pdf = ws.PathFor("scan.pdf");
        File.WriteAllBytes(pdf, new byte[] { 1 });
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { pdf });
        Assert.Empty(vm.Files);
        Assert.True(vm.IsHintVisible);
        Assert.Equal("Chỉ hỗ trợ .docx và .doc.", vm.HintText);

        await TestHelpers.WaitUntilAsync(() => !vm.IsHintVisible, timeoutMs: 4500);
        Assert.False(vm.IsHintVisible);
        Assert.Equal(string.Empty, vm.HintText);
    }

    [Fact]
    public async Task Duplicate_Paths_Are_Ignored()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("13_already_clean");
        var doc = ws.PathFor("legacy.doc");
        File.WriteAllBytes(doc, new byte[] { 1 });
        var (vm, _, engine) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { source, source, doc, doc, source.ToUpperInvariant() });
        await vm.AddPathsAsync(new[] { source, doc });

        Assert.Equal(2, vm.Files.Count);
        Assert.Single(engine.AnalyzeCalls, c => c.Path.EndsWith("13_already_clean.docx", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public async Task Folder_Drop_Adds_Top_Level_Word_Files_Only_Non_Recursive()
    {
        using var ws = new TempWorkspace();
        ws.CopyFixture("13_already_clean", "top.docx");
        var nestedDir = Path.Combine(ws.Directory, "nested");
        Directory.CreateDirectory(nestedDir);
        File.Copy(Repo.FixturePath("01_tcvn3_vntime"), Path.Combine(nestedDir, "nested.docx"));
        File.WriteAllText(Path.Combine(ws.Directory, "readme.txt"), "x");
        File.WriteAllBytes(Path.Combine(ws.Directory, "legacy.doc"), new byte[] { 1 });
        File.WriteAllBytes(Path.Combine(ws.Directory, "top.docx.bak"), new byte[] { 1 });
        var (vm, _, engine) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { ws.Directory });

        Assert.Equal(2, vm.Files.Count);
        var top = vm.Files[0];
        Assert.Equal("legacy.doc", top.FileName);
        Assert.Equal(FileItemState.Error, top.State);
        var docx = vm.Files[1];
        Assert.Equal("top.docx", docx.FileName);
        Assert.Equal(FileItemState.Clean, docx.State);
        Assert.DoesNotContain(vm.Files, f => f.FileName == "nested.docx");
        Assert.Equal(2, engine.AnalyzeCalls.Count);
    }

    [Fact]
    public async Task Picker_Adds_Files_And_Enter_On_Ready_Starts_Fix()
    {
        using var ws = new TempWorkspace();
        var picked = ws.CopyFixture("01_tcvn3_vntime", "picked.docx");
        var (vm, shell, _) = TestHelpers.CreateViewModel();
        shell.PickResult = new[] { picked };

        await vm.AddFilesCommand.ExecuteAsync();

        Assert.Equal(1, shell.PickCount);
        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);

        await vm.ExecuteEnterAsync();

        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.True(File.Exists(ws.PathFor("picked_Unicode.docx")));
        Assert.Equal(PrimaryActionMode.OpenFile, vm.PrimaryMode);
    }

    [Fact]
    public async Task Empty_Picker_Result_Adds_Nothing()
    {
        var (vm, shell, _) = TestHelpers.CreateViewModel();
        shell.PickResult = Array.Empty<string>();

        await vm.AddFilesCommand.ExecuteAsync();

        Assert.Equal(1, shell.PickCount);
        Assert.Empty(vm.Files);
        Assert.True(vm.IsEmpty);
    }

    [Fact]
    public void Drag_State_Toggles()
    {
        var (vm, _, _) = TestHelpers.CreateViewModel();
        Assert.False(vm.IsDragOver);
        vm.SetDragOver(true);
        Assert.True(vm.IsDragOver);
        vm.SetDragOver(true);
        Assert.True(vm.IsDragOver);
        vm.SetDragOver(false);
        Assert.False(vm.IsDragOver);
    }

    [Fact]
    public async Task Removing_Analyzing_File_Cancels_Its_Analysis()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("13_already_clean");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        var started = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var cancelled = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        engine.AnalyzeHandler = async (path, options, ct) =>
        {
            started.TrySetResult();
            try
            {
                await Task.Delay(Timeout.Infinite, ct);
            }
            catch (OperationCanceledException)
            {
                cancelled.TrySetResult();
                throw;
            }

            throw new InvalidOperationException("unreachable");
        };

        var addTask = vm.AddPathsAsync(new[] { source });
        await started.Task.WaitAsync(TimeSpan.FromSeconds(5));
        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Analyzing, item.State);
        Assert.Equal("Đang phân tích…", item.Subline);
        Assert.True(vm.IsProgressVisible);
        Assert.Equal("Đang phân tích 1/1…", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Disabled, vm.PrimaryMode);
        Assert.False(vm.ToggleOverrideCommand.CanExecute(null));

        item.RemoveCommand.Execute(null);

        await cancelled.Task.WaitAsync(TimeSpan.FromSeconds(5));
        await addTask.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.Empty(vm.Files);
        Assert.True(vm.IsEmpty);
        Assert.False(vm.IsProgressVisible);
        Assert.Equal(string.Empty, vm.StatusText);
        Assert.True(vm.ToggleOverrideCommand.CanExecute(null));
    }

    [Fact]
    public async Task Folder_Path_That_Contains_Original_Fixture_Does_Not_Throw()
    {
        using var ws = new TempWorkspace();
        ws.CopyFixture("13_already_clean", "a.docx");
        ws.CopyFixture("13_already_clean", "b.docx");
        var (vm, _, _) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { ws.Directory });

        Assert.Equal(2, vm.Files.Count);
        Assert.All(vm.Files, f => Assert.Equal(FileItemState.Clean, f.State));
        Assert.Equal("2 tệp", vm.SummaryText);
        Assert.Equal("Tất cả tệp đã đúng chuẩn.", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Hidden, vm.PrimaryMode);
    }
}
