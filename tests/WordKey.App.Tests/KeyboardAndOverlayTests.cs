using WordKey.App.ViewModels;
using WordKey.Engine.Models;

namespace WordKey.App.Tests;

public class KeyboardAndOverlayTests
{
    [Fact]
    public async Task Selection_Navigation_And_Removal_Work()
    {
        using var ws = new TempWorkspace();
        var a = ws.CopyFixture("13_already_clean", "a.docx");
        var b = ws.CopyFixture("13_already_clean", "b.docx");
        var c = ws.CopyFixture("13_already_clean", "c.docx");
        var (vm, shell, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { a, b, c });

        Assert.Same(vm.Files[0], vm.SelectedFile);
        Assert.True(vm.Files[0].IsSelected);
        Assert.False(vm.Files[1].IsSelected);

        vm.MoveSelection(1);
        Assert.Same(vm.Files[1], vm.SelectedFile);
        Assert.True(vm.Files[1].IsSelected);
        Assert.False(vm.Files[0].IsSelected);
        vm.MoveSelection(99);
        Assert.Same(vm.Files[2], vm.SelectedFile);
        vm.MoveSelection(-1);
        Assert.Same(vm.Files[1], vm.SelectedFile);
        vm.MoveSelection(-5);
        Assert.Same(vm.Files[0], vm.SelectedFile);

        // Enter on a clean file opens the original (never a copy).
        await vm.ExecuteEnterAsync();
        Assert.Equal(new[] { a }, shell.OpenedFiles);

        vm.SelectedFile = vm.Files[1];
        vm.Files[1].RemoveCommand.Execute(null);
        Assert.Equal(2, vm.Files.Count);
        Assert.DoesNotContain(vm.Files, f => f.FileName == "b.docx");
        Assert.Same(vm.Files[1], vm.SelectedFile);
        Assert.True(vm.Files[1].IsSelected);
        Assert.False(vm.Files[0].IsSelected);

        vm.RemoveFile(vm.Files[1]);
        Assert.Same(vm.Files[0], vm.SelectedFile);
        Assert.True(vm.Files[0].IsSelected);

        vm.RemoveFile(vm.Files[0]);
        Assert.Empty(vm.Files);
        Assert.Null(vm.SelectedFile);
        Assert.True(vm.IsEmpty);
        Assert.False(vm.HasSelection);
        Assert.Equal(string.Empty, vm.SummaryText);
        Assert.Equal(string.Empty, vm.StatusText);
        Assert.Equal(PrimaryActionMode.Disabled, vm.PrimaryMode);
        Assert.Equal("Sửa 0 tệp", vm.PrimaryLabel);

        // MoveSelection on an empty list is a no-op.
        vm.MoveSelection(1);
        Assert.Null(vm.SelectedFile);
    }

    [Fact]
    public async Task Overlays_Toggle_Close_And_Exit_Through_Shell()
    {
        using var ws = new TempWorkspace();
        var a = ws.CopyFixture("13_already_clean");
        var (vm, shell, _) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { a });

        Assert.False(vm.IsAnyOverlayOpen);
        vm.ToggleShortcutsCommand.Execute(null);
        Assert.True(vm.IsShortcutsOpen);
        Assert.False(vm.IsAboutOpen);
        Assert.False(vm.IsOverridePanelOpen);
        Assert.True(vm.IsAnyOverlayOpen);

        // Esc closes the overlay first, selection stays.
        vm.HandleEscape();
        Assert.False(vm.IsAnyOverlayOpen);
        Assert.Same(vm.Files[0], vm.SelectedFile);

        vm.OpenAboutCommand.Execute(null);
        Assert.True(vm.IsAboutOpen);
        Assert.True(vm.IsAnyOverlayOpen);
        vm.OpenOverridePanelCommand.Execute(null);
        Assert.True(vm.IsOverridePanelOpen);
        Assert.False(vm.IsAboutOpen);
        Assert.False(vm.IsShortcutsOpen);
        vm.CloseOverlaysCommand.Execute(null);
        Assert.False(vm.IsAnyOverlayOpen);

        // Toggle command closes on second press.
        vm.ToggleShortcutsCommand.Execute(null);
        vm.ToggleShortcutsCommand.Execute(null);
        Assert.False(vm.IsShortcutsOpen);

        vm.ExitCommand.Execute(null);
        Assert.Equal(1, shell.ExitCount);

        // Helpers that call ToggleOverlay(Override) are reachable via the menu command as well.
        Assert.False(vm.IsAnyOverlayOpen);
    }

    [Fact]
    public async Task Escape_Collapses_Details_Then_Deselects_And_Cancels_Fix_First()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        var item = Assert.Single(vm.Files);

        // Nothing expanded: Esc deselects.
        vm.HandleEscape();
        Assert.Null(vm.SelectedFile);
        Assert.False(item.IsSelected);

        // Expanded details: first Esc collapses, second deselects.
        vm.SelectedFile = item;
        item.ToggleDetailsCommand.Execute(null);
        Assert.True(item.IsDetailsExpanded);
        vm.HandleEscape();
        Assert.Same(item, vm.SelectedFile);
        Assert.False(item.IsDetailsExpanded);
        vm.HandleEscape();
        Assert.Null(vm.SelectedFile);

        // Overlay open + details expanded: overlay closes first.
        vm.SelectedFile = item;
        item.ToggleDetailsCommand.Execute(null);
        vm.ToggleShortcutsCommand.Execute(null);
        vm.HandleEscape();
        Assert.False(vm.IsAnyOverlayOpen);
        Assert.Same(item, vm.SelectedFile);
        Assert.True(item.IsDetailsExpanded);

        // Start a fix that blocks until canceled, then Esc cancels it.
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
        Assert.True(vm.IsFixing);
        Assert.Equal("Đang sửa 1/1…", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Cancel, vm.PrimaryMode);

        vm.HandleEscape();
        await fixTask.WaitAsync(TimeSpan.FromSeconds(5));

        Assert.False(vm.IsFixing);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Equal("Đã hủy", vm.StatusText);
        Assert.Equal(PrimaryActionMode.Fix, vm.PrimaryMode);
        Assert.Same(item, vm.SelectedFile);

        // After cancel, details are still expanded (state restored): Esc collapses, then deselects.
        Assert.True(item.IsDetailsExpanded);
        vm.HandleEscape();
        Assert.False(item.IsDetailsExpanded);
        Assert.Same(item, vm.SelectedFile);
        vm.HandleEscape();
        Assert.Null(vm.SelectedFile);
    }

    [Fact]
    public async Task Escape_Cancels_Fix_Before_Closing_Overlay_Only_When_No_Overlay()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("01_tcvn3_vntime");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { source });
        vm.SelectedFile = null;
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

        // With an overlay open, Esc closes the overlay and leaves the fix running.
        vm.ToggleShortcutsCommand.Execute(null);
        vm.HandleEscape();
        Assert.False(vm.IsAnyOverlayOpen);
        Assert.True(vm.IsFixing);
        Assert.False(fixTask.IsCompleted);

        vm.HandleEscape();
        await fixTask.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.False(vm.IsFixing);
        Assert.Equal("Đã hủy", vm.StatusText);
    }

    [Fact]
    public async Task Toggle_Override_Command_Reanalyzes_All_NonFixed_Files()
    {
        using var ws = new TempWorkspace();
        var a = ws.CopyFixture("10_equations_symbols", "eq.docx");
        var b = ws.CopyFixture("13_already_clean", "clean.docx");
        var (vm, _, engine) = TestHelpers.CreateViewModel();
        await vm.AddPathsAsync(new[] { a, b });
        Assert.Equal(2, engine.AnalyzeCalls.Count);

        vm.ToggleOverrideCommand.Execute(null);
        await TestHelpers.WaitUntilAsync(() => vm.OverrideExceptions && vm.CanToggleOverride);

        Assert.True(vm.OverrideExceptions);
        Assert.Equal(4, engine.AnalyzeCalls.Count);
        Assert.Equal(2, engine.AnalyzeCalls.Count(c => c.OverrideExceptions));
        var eq = vm.Files.Single(f => f.FileName == "eq.docx");
        Assert.Equal(FileItemState.Ready, eq.State);
        Assert.False(eq.HasExceptions);
        Assert.True(eq.ShowOverrideNote);
        Assert.True(eq.IsOverrideActive);
        // Fixture 13 is clean only under default exceptions: overriding normalizes its Symbol bullets too.
        var clean = vm.Files.Single(f => f.FileName == "clean.docx");
        Assert.Equal(FileItemState.Ready, clean.State);
        Assert.True(clean.IsOverrideActive);
        Assert.True(clean.ShowOverrideNote);
        Assert.False(clean.HasExceptions);

        // The toggle is ignored while another analysis is in flight.
        var gate = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var reentered = 0;
        engine.AnalyzeHandler = async (path, options, ct) =>
        {
            Interlocked.Increment(ref reentered);
            await gate.Task.WaitAsync(TimeSpan.FromSeconds(5));
            return await engine.AnalyzeRealAsync(path, options);
        };
        var addTask = vm.AddPathsAsync(new[] { ws.CopyFixture("02_vni_times", "vni.docx") });
        await TestHelpers.WaitUntilAsync(() => vm.IsAnalyzingAny);
        Assert.False(vm.CanToggleOverride);
        Assert.False(vm.ToggleOverrideCommand.CanExecute(null));
        await vm.SetOverrideExceptionsAsync(false);
        Assert.True(vm.OverrideExceptions);

        gate.SetResult();
        await addTask.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.Equal(1, reentered);
        Assert.True(vm.OverrideExceptions);
        Assert.True(vm.CanToggleOverride);
    }

    [Fact]
    public async Task AddFiles_With_Picker_Uses_Fake_Shell_And_Updates_Selection()
    {
        using var ws = new TempWorkspace();
        var picked = ws.CopyFixture("02_vni_times", "picked.docx");
        var (vm, shell, _) = TestHelpers.CreateViewModel();
        shell.PickResult = new[] { picked };

        vm.AddFilesCommand.Execute(null); // async void path
        await TestHelpers.WaitUntilAsync(() => vm.Files.Count == 1 && vm.ReadyCount == 1 && vm.AddFilesCommand.CanExecute(null));

        Assert.Equal(1, shell.PickCount);
        var item = Assert.Single(vm.Files);
        Assert.Equal(FileItemState.Ready, item.State);
        Assert.Same(item, vm.SelectedFile);
        Assert.Equal("Sửa 1 tệp", vm.PrimaryLabel);
    }
}
