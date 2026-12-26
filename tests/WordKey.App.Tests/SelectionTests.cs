using System.Security.Cryptography;
using WordKey.App.ViewModels;
using WordKey.Engine;
using WordKey.Engine.Models;

namespace WordKey.App.Tests;

public class SelectionTests
{
    private static string Sha256(string path)
    {
        using var stream = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(stream));
    }

    [Fact]
    public async Task Ambiguous_Run_Requires_Choice_Then_Becomes_Ready_And_Fixes_With_Chosen_Codec()
    {
        using var ws = new TempWorkspace();
        var source = TestDocx.CreateAmbiguousDocx(ws);
        var sourceHash = Sha256(source);
        var (vm, _, engine) = TestHelpers.CreateViewModel();

        await vm.AddPathsAsync(new[] { source });

        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.NeedsChoice, item.State);
        Assert.True(item.IsNeedsChoice);
        Assert.Equal("Cần chọn", item.BadgeText);
        Assert.Equal("Chưa chắc bảng mã · chọn bảng mã cho 1 đoạn", item.Subline);
        Assert.Equal("1 tệp · 1 cần chọn", vm.SummaryText);
        Assert.Equal(1, vm.NeedsChoiceCount);
        Assert.Equal(1, vm.PendingChoiceCount);
        Assert.Equal(PrimaryActionMode.Disabled, vm.PrimaryMode);
        Assert.Equal("Sửa 0 tệp", vm.PrimaryLabel);
        Assert.False(vm.PrimaryCommand.CanExecute(null));
        Assert.True(vm.IsChoiceLinkVisible);
        Assert.Equal("1 tệp cần chọn", vm.ChoiceLinkText);
        Assert.True(vm.FocusNeedsChoiceCommand.CanExecute(null));
        Assert.True(item.ShowPlanSections);
        Assert.False(item.HasIssues);
        Assert.Empty(item.Issues);
        Assert.True(item.HasChoices);
        Assert.True(item.HasPendingChoices);
        Assert.Equal(1, item.PendingChoiceCount);
        Assert.Contains("Chọn cách đọc đúng", item.ChoicesGuidance);

        var choice = Assert.Single(item.Choices);
        Assert.Equal("word/document.xml#0#0", choice.Key);
        Assert.Equal(TestDocx.AmbiguousSurface, choice.OriginalText);
        Assert.Contains("Nội dung · đoạn 1", choice.Title);
        Assert.Contains("Times New Roman", choice.Title);
        Assert.False(choice.HasSelection);
        Assert.Contains("Chọn cách đọc đúng", choice.Guidance);

        var tcvn = choice.Options.Single(o => o.Label == "TCVN3/ABC");
        Assert.Equal(IssueKind.Tcvn3, tcvn.Codec);
        Assert.Equal(TestDocx.AmbiguousDecoded, tcvn.PreviewText);
        Assert.Equal("0.88", tcvn.ConfidenceText);
        Assert.True(tcvn.ShowConfidence);
        Assert.False(tcvn.IsSelected);
        Assert.True(choice.Options.Count >= 3); // TCVN3 + VNI + VISCII + keep original

        var keep = choice.Options[^1];
        Assert.True(keep.KeepOriginal);
        Assert.Null(keep.Codec);
        Assert.Equal("Giữ nguyên nội dung", keep.Label);
        Assert.Equal(TestDocx.AmbiguousSurface, keep.PreviewText);
        Assert.False(keep.ShowConfidence);

        // Choosing a codec updates the row and CTA immediately.
        tcvn.SelectCommand.Execute(null);

        Assert.True(tcvn.IsSelected);
        Assert.False(keep.IsSelected);
        Assert.True(choice.HasSelection);
        Assert.Equal(TestDocx.AmbiguousDecoded, choice.SelectedPreview);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Equal("Sẵn sàng", item.BadgeText);
        Assert.Equal("TCVN3 · 1 đoạn · 0.88", item.Subline);
        Assert.False(item.HasPendingChoices);
        Assert.Equal(0, item.PendingChoiceCount);
        Assert.Contains("Đã chọn bảng mã", item.ChoicesGuidance);
        Assert.Equal("1 tệp · 1 cần sửa", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
        Assert.True(vm.PrimaryCommand.CanExecute(null));
        Assert.False(vm.IsChoiceLinkVisible);

        var group = Assert.Single(item.IssueGroups);
        Assert.Equal("TCVN3", group.Label);
        Assert.Equal("1 đoạn, 1 run", group.Detail);
        Assert.Equal("Tin cậy thấp nhất 0.88", group.ConfidenceText);

        await vm.FixAllAsync();

        var output = ws.PathFor("ambiguous_Unicode.docx");
        Assert.Equal(FileItemState.Fixed, item.State);
        Assert.Equal(output, item.OutputPath);
        Assert.Equal("Đã lưu ambiguous_Unicode.docx", item.Subline);
        Assert.Equal("Đã sửa 1 đoạn · 1 run", item.FixedSummaryLine);
        Assert.True(File.Exists(output));
        Assert.Equal(sourceHash, Sha256(source));

        var call = Assert.Single(engine.FixCalls);
        var selection = Assert.Single(call.Options.Selections);
        Assert.Equal("word/document.xml#0#0", selection.Key);
        Assert.Equal(IssueKind.Tcvn3, selection.Codec);
        Assert.False(selection.KeepOriginal);

        var xml = TestDocx.ReadEntry(output, "word/document.xml");
        Assert.Contains(TestDocx.AmbiguousDecoded, xml);
        Assert.DoesNotContain(TestDocx.AmbiguousSurface, xml);
    }

    [Fact]
    public async Task Ambiguous_Run_Kept_Original_Becomes_Clean_And_Is_Not_Fixed()
    {
        using var ws = new TempWorkspace();
        var source = TestDocx.CreateAmbiguousDocx(ws, "ambiguous_keep.docx");
        var sourceHash = Sha256(source);
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        var keep = item.Choices.Single().Options.Single(o => o.KeepOriginal);
        keep.SelectCommand.Execute(null);

        Assert.True(keep.IsSelected);
        Assert.Equal(FileItemState.Clean, item.State);
        Assert.Equal("Đã chuẩn", item.BadgeText);
        Assert.Equal("Không có lỗi · Times New Roman", item.Subline);
        Assert.Equal("1 tệp", vm.SummaryText);
        Assert.Equal("Tất cả tệp đã đúng chuẩn.", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Hidden, vm.PrimaryMode);
        Assert.False(vm.IsCtaVisible);
        Assert.False(vm.IsChoiceLinkVisible);
        Assert.False(vm.FocusNeedsChoiceCommand.CanExecute(null));

        await vm.FixAllAsync();

        Assert.Empty(engine.FixCalls);
        Assert.Equal(new[] { "ambiguous_keep.docx" }, ws.FileNames());
        Assert.Equal(sourceHash, Sha256(source));
        Assert.Equal(FileItemState.Clean, item.State);
    }

    [Fact]
    public async Task Ambiguous_File_Mixed_With_Ready_File_Uses_Choice_Link_And_Fixes_Both_After_Choice()
    {
        using var ws = new TempWorkspace();
        var ready = ws.CopyFixture("01_tcvn3_vntime");
        var ambiguous = TestDocx.CreateAmbiguousDocx(ws, "ambiguous.docx");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { ready, ambiguous });

        Assert.Equal("2 tệp · 1 cần sửa · 1 cần chọn", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
        Assert.True(vm.IsChoiceLinkVisible);
        Assert.Equal("1 tệp cần chọn", vm.ChoiceLinkText);
        Assert.Same(vm.Files[0], vm.SelectedFile);

        vm.FocusNeedsChoiceCommand.Execute(null);
        Assert.Same(vm.Files[1], vm.SelectedFile);
        Assert.True(vm.Files[1].IsSelected);

        var choice = vm.Files[1].Choices.Single();
        choice.Options.Single(o => o.Label == "TCVN3/ABC").SelectCommand.Execute(null);

        Assert.Equal("2 tệp · 2 cần sửa", vm.SummaryText);
        Assert.Equal("Sửa 2 tệp", vm.PrimaryLabel);
        Assert.False(vm.IsChoiceLinkVisible);

        await vm.FixAllAsync();

        Assert.Equal(FileItemState.Fixed, vm.Files[0].State);
        Assert.Equal(FileItemState.Fixed, vm.Files[1].State);
        Assert.Equal("Đã sửa 2 tệp", vm.StatusText);
        Assert.Equal("2 tệp · 2 đã sửa", vm.SummaryText);
        Assert.Equal(PrimaryActionMode.OpenFolder, vm.PrimaryMode);
        Assert.Equal("Mở thư mục", vm.PrimaryLabel);
        var call = Assert.Single(engine.FixCalls, c => c.Path.EndsWith("ambiguous.docx", StringComparison.OrdinalIgnoreCase));
        Assert.Equal(IssueKind.Tcvn3, Assert.Single(call.Options.Selections).Codec);
        Assert.Contains(TestDocx.AmbiguousDecoded, TestDocx.ReadEntry(ws.PathFor("ambiguous_Unicode.docx"), "word/document.xml"));
    }

    [Fact]
    public async Task Inline_Codec_Selector_Updates_Preview_Groups_And_Subline()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var (vm, _, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        var before = Assert.Single(item.IssueGroups);
        Assert.Equal("TCVN3", before.Label);
        Assert.Equal("6 đoạn, 6 run", before.Detail);
        Assert.Equal("TCVN3 · 6 đoạn · 1.00", item.Subline);

        var issue = item.Issues[0];
        Assert.Equal(issue.Issue.SuggestedText, issue.SuggestedText);

        // Keep original for one run: it is excluded from the plan but fonts still need work.
        issue.SelectedOption = issue.Options[^1];
        Assert.True(issue.IsOverridden);
        Assert.False(issue.IsAuto);
        Assert.Equal("Giữ nguyên nội dung", issue.PreviewCaption);
        Assert.Equal(issue.Issue.OriginalText, issue.SuggestedText);
        var afterKeep = Assert.Single(item.IssueGroups);
        Assert.Equal("5 đoạn, 5 run", afterKeep.Detail);
        Assert.Equal("TCVN3 · 5 đoạn · 1.00", item.Subline);
        Assert.Equal(FileItemState.Ready, item.State);

        // Pick another codec for the same run: live preview and a second codec group.
        var vni = issue.Options.Single(o => o.Codec == IssueKind.Vni);
        issue.SelectedOption = vni;
        Assert.Equal("VNI", issue.PreviewCaption);
        Assert.Equal(WordKeyEngine.PreviewCodec(issue.Issue.OriginalText, IssueKind.Vni), issue.SuggestedText);
        Assert.Equal(2, item.IssueGroups.Count);
        var vniGroup = item.IssueGroups.Single(g => g.Label == "VNI");
        Assert.Equal("1 đoạn, 1 run", vniGroup.Detail);
        Assert.Equal("VNI + TCVN3 · 6 đoạn · 1.00", item.Subline);
        Assert.Equal(FileItemState.Ready, item.State);

        // Back to automatic detection.
        issue.SelectedOption = issue.Options[0];
        Assert.True(issue.IsAuto);
        Assert.False(issue.IsOverridden);
        Assert.Equal("TCVN3/ABC", issue.PreviewCaption);
        Assert.Equal(issue.Issue.SuggestedText, issue.SuggestedText);
        Assert.Single(item.IssueGroups);
        Assert.Equal("TCVN3 · 6 đoạn · 1.00", item.Subline);

        // Survives a re-analysis (override toggle) because selections are stored by run key.
        issue.SelectedOption = vni;
        await vm.SetOverrideExceptionsAsync(true);
        var reloaded = Assert.Single(vm.Files);
        var reloadedIssue = reloaded.Issues[0];
        Assert.Equal(IssueKind.Vni, reloadedIssue.SelectedOption.Codec);
        Assert.Equal("VNI", reloadedIssue.PreviewCaption);
        Assert.Contains("VNI", reloaded.Subline);
    }
}
