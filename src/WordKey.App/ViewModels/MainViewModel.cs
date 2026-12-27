using System.Collections.Concurrent;
using System.Collections.ObjectModel;
using WordKey.App.Services;
using WordKey.Engine;
using WordKey.Engine.Models;

namespace WordKey.App.ViewModels;

public enum PrimaryActionMode
{
    Hidden,
    Disabled,
    Fix,
    Cancel,
    OpenFile,
    OpenFolder,
}

/// <summary>Main screen view model: file queue, analysis, fix batch, summary and CTA state.</summary>
public sealed class MainViewModel : ObservableObject
{
    private static readonly string[] ComputedProperties =
    {
        nameof(IsEmpty),
        nameof(HasFiles),
        nameof(IsFixing),
        nameof(ReadyCount),
        nameof(NeedsChoiceCount),
        nameof(PendingChoiceCount),
        nameof(FixedCount),
        nameof(CleanCount),
        nameof(ErrorCount),
        nameof(AnalyzingCount),
        nameof(IsAnalyzingAny),
        nameof(SummaryText),
        nameof(StatusText),
        nameof(IsProgressVisible),
        nameof(IsChoiceLinkVisible),
        nameof(ChoiceLinkText),
        nameof(PrimaryLabel),
        nameof(PrimaryMode),
        nameof(IsCtaVisible),
        nameof(IsCtaPrimary),
        nameof(IsCtaSecondary),
        nameof(IsSecondaryActionVisible),
        nameof(SecondaryActionText),
        nameof(IsHintVisible),
        nameof(OverrideExceptions),
        nameof(OverrideToggleLabel),
        nameof(CanToggleOverride),
        nameof(IsAnyOverlayOpen),
        nameof(HasSelection),
    };

    private readonly IWordKeyEngine _engine;
    private readonly IShellService _shell;
    private readonly object _queueLock = new();
    private readonly Queue<FileItemViewModel> _analysisQueue = new();
    private readonly Dictionary<FileItemViewModel, TaskCompletionSource> _analysisCompletions = new();
    private readonly ConcurrentDictionary<FileItemViewModel, CancellationTokenSource> _analysisTokens = new();
    private bool _pumping;
    private int _analysisTotal;
    private int _analysisDone;

    private FileItemViewModel? _selectedFile;
    private CancellationTokenSource? _fixCts;
    private bool _isFixing;
    private int _fixCurrent;
    private int _fixTotal;
    private int _fixFixedCount;
    private bool _fixCanceled;
    private string? _lastFixSummary;

    private bool _overrideExceptions;
    private bool _isShortcutsOpen;
    private bool _isAboutOpen;
    private bool _isOverridePanelOpen;
    private bool _isDragOver;
    private string _hintText = string.Empty;
    private CancellationTokenSource? _hintCts;

    public MainViewModel(IWordKeyEngine engine, IShellService shell)
    {
        _engine = engine;
        _shell = shell;

        AddFilesCommand = new AsyncRelayCommand(AddFilesFromPickerAsync, () => !IsFixing);
        PrimaryCommand = new RelayCommand(() => _ = ExecutePrimaryAsync(), () => PrimaryCanExecute);
        SecondaryActionCommand = new RelayCommand(ExecuteSecondaryAction, () => IsSecondaryActionVisible);
        FocusNeedsChoiceCommand = new RelayCommand(FocusNeedsChoice, () => PendingChoiceCount > 0 && !IsFixing);
        OpenResultsFolderCommand = new RelayCommand(OpenResultsFolder, () => FixedCount > 0);
        ToggleOverrideCommand = new RelayCommand(ToggleOverride, () => CanToggleOverride);
        OpenOverridePanelCommand = new RelayCommand(() => OpenOverlay(OverlayKind.Override));
        ToggleShortcutsCommand = new RelayCommand(() => ToggleOverlay(OverlayKind.Shortcuts));
        OpenAboutCommand = new RelayCommand(() => OpenOverlay(OverlayKind.About));
        CloseOverlaysCommand = new RelayCommand(CloseOverlays);
        ExitCommand = new RelayCommand(() => _shell.Exit());
    }

    public ObservableCollection<FileItemViewModel> Files { get; } = new();

    public string PresetLabel => NormalizationPreset.UnicodeNfcTimesNewRoman.Name;

    public string AppVersionText => $"Phiên bản {typeof(MainViewModel).Assembly.GetName().Version?.ToString(3) ?? "1.0.0"}";

    public AsyncRelayCommand AddFilesCommand { get; }

    public RelayCommand PrimaryCommand { get; }

    public RelayCommand SecondaryActionCommand { get; }

    public RelayCommand FocusNeedsChoiceCommand { get; }

    public RelayCommand OpenResultsFolderCommand { get; }

    public RelayCommand ToggleOverrideCommand { get; }

    public RelayCommand OpenOverridePanelCommand { get; }

    public RelayCommand ToggleShortcutsCommand { get; }

    public RelayCommand OpenAboutCommand { get; }

    public RelayCommand CloseOverlaysCommand { get; }

    public RelayCommand ExitCommand { get; }

    // ----- Selection -----

    public FileItemViewModel? SelectedFile
    {
        get => _selectedFile;
        set
        {
            if (ReferenceEquals(_selectedFile, value)) return;
            if (_selectedFile is not null) _selectedFile.IsSelected = false;
            _selectedFile = value;
            if (_selectedFile is not null) _selectedFile.IsSelected = true;
            OnPropertyChanged();
            UpdateAll();
        }
    }

    public bool HasSelection => _selectedFile is not null;

    public bool IsEmpty => Files.Count == 0;

    public bool HasFiles => Files.Count > 0;

    // ----- Counts -----

    public int ReadyCount => Files.Count(f => f.State == FileItemState.Ready);

    public int NeedsChoiceCount => Files.Count(f => f.State == FileItemState.NeedsChoice);

    public int PendingChoiceCount => NeedsChoiceCount;

    public int FixedCount => Files.Count(f => f.State == FileItemState.Fixed);

    public int CleanCount => Files.Count(f => f.State == FileItemState.Clean);

    public int ErrorCount => Files.Count(f => f.State == FileItemState.Error);

    public int AnalyzingCount => Files.Count(f => f.State == FileItemState.Analyzing);

    public bool IsAnalyzingAny => AnalyzingCount > 0;

    public bool IsFixing => _isFixing;

    // ----- Summary / status / CTA -----

    public string SummaryText
    {
        get
        {
            if (Files.Count == 0) return string.Empty;
            var parts = new List<string> { $"{Files.Count} tệp" };
            if (ReadyCount > 0) parts.Add($"{ReadyCount} cần sửa");
            if (PendingChoiceCount > 0) parts.Add($"{PendingChoiceCount} cần chọn");
            if (FixedCount > 0) parts.Add($"{FixedCount} đã sửa");
            if (ErrorCount > 0) parts.Add($"{ErrorCount} lỗi");
            return string.Join(" · ", parts);
        }
    }

    public string StatusText
    {
        get
        {
            if (_isFixing) return $"Đang sửa {_fixCurrent}/{_fixTotal}…";
            if (AnalyzingCount > 0) return $"Đang phân tích {Math.Min(_analysisDone + 1, Math.Max(_analysisTotal, 1))}/{Math.Max(_analysisTotal, 1)}…";
            if (!string.IsNullOrEmpty(_lastFixSummary)) return _lastFixSummary!;
            if (Files.Count > 0 && Files.All(f => f.State == FileItemState.Clean)) return "Tất cả tệp đã đúng chuẩn.";
            return string.Empty;
        }
    }

    public bool IsProgressVisible => _isFixing || AnalyzingCount > 0;

    public bool IsChoiceLinkVisible => !_isFixing && PendingChoiceCount > 0;

    public string ChoiceLinkText => PendingChoiceCount == 1 ? "1 tệp cần chọn" : $"{PendingChoiceCount} tệp cần chọn";

    public PrimaryActionMode PrimaryMode
    {
        get
        {
            if (_isFixing) return PrimaryActionMode.Cancel;
            if (ReadyCount > 0) return PrimaryActionMode.Fix;
            if (FixedCount > 0) return FixedCount == 1 ? PrimaryActionMode.OpenFile : PrimaryActionMode.OpenFolder;
            if (Files.Count > 0 && Files.All(f => f.State == FileItemState.Clean)) return PrimaryActionMode.Hidden;
            return PrimaryActionMode.Disabled;
        }
    }

    public string PrimaryLabel => PrimaryMode switch
    {
        PrimaryActionMode.Fix => $"Sửa {ReadyCount} tệp",
        PrimaryActionMode.Cancel => "Hủy",
        PrimaryActionMode.OpenFile => "Mở tệp",
        PrimaryActionMode.OpenFolder => "Mở thư mục",
        PrimaryActionMode.Disabled => "Sửa 0 tệp",
        _ => string.Empty,
    };

    public bool IsCtaVisible => PrimaryMode != PrimaryActionMode.Hidden;

    public bool IsCtaPrimary => PrimaryMode is PrimaryActionMode.Fix or PrimaryActionMode.OpenFile or PrimaryActionMode.OpenFolder;

    public bool IsCtaSecondary => PrimaryMode == PrimaryActionMode.Cancel;

    private bool PrimaryCanExecute => PrimaryMode switch
    {
        PrimaryActionMode.Fix => !_isFixing,
        PrimaryActionMode.Cancel => _isFixing,
        PrimaryActionMode.OpenFile or PrimaryActionMode.OpenFolder => PrimaryFixedTarget is not null,
        _ => false,
    };

    private FileItemViewModel? PrimaryFixedTarget
    {
        get
        {
            var fixedItems = FixedItems;
            if (fixedItems.Count == 0) return null;
            if (fixedItems.Count == 1) return fixedItems[0];
            return SelectedFile is { State: FileItemState.Fixed, OutputPath: not null } selected ? selected : fixedItems[0];
        }
    }

    private List<FileItemViewModel> FixedItems =>
        Files.Where(f => f.State == FileItemState.Fixed && f.OutputPath is not null).ToList();

    public bool IsSecondaryActionVisible => SecondarySpec.Text is not null;

    public string SecondaryActionText => SecondarySpec.Text ?? string.Empty;

    private (string? Text, bool OpenFile, FileItemViewModel? Target) SecondarySpec
    {
        get
        {
            if (_isFixing || ReadyCount > 0 || FixedCount == 0) return (null, false, null);
            var fixedItems = FixedItems;
            if (fixedItems.Count == 1) return ("Mở thư mục", false, fixedItems[0]);
            if (SelectedFile is { State: FileItemState.Fixed, OutputPath: not null } selected) return ("Mở tệp", true, selected);
            return (null, false, null);
        }
    }

    // ----- Hint / drag state -----

    public string HintText => _hintText;

    public bool IsHintVisible => !string.IsNullOrEmpty(_hintText);

    public bool IsDragOver => _isDragOver;

    public void SetDragOver(bool value)
    {
        if (_isDragOver == value) return;
        _isDragOver = value;
        OnPropertyChanged(nameof(IsDragOver));
    }

    // ----- Override exceptions / overlays -----

    public bool OverrideExceptions => _overrideExceptions;

    public string OverrideToggleLabel => _overrideExceptions ? "Tắt ghi đè ngoại lệ" : "Bật ghi đè ngoại lệ";

    public bool CanToggleOverride => !_isFixing && !IsAnalyzingAny;

    public bool IsShortcutsOpen => _isShortcutsOpen;

    public bool IsAboutOpen => _isAboutOpen;

    public bool IsOverridePanelOpen => _isOverridePanelOpen;

    public bool IsAnyOverlayOpen => _isShortcutsOpen || _isAboutOpen || _isOverridePanelOpen;

    private enum OverlayKind
    {
        Shortcuts,
        About,
        Override,
    }

    // ----- File ingestion -----

    private async Task AddFilesFromPickerAsync()
    {
        if (IsFixing) return;
        var paths = await _shell.PickFilesAsync();
        if (paths.Count > 0) await AddPathsAsync(paths);
    }

    /// <summary>Adds dropped/picked paths: .docx/.doc files are analysed, other Word macro/template formats become error rows, others are ignored with a hint.</summary>
    public async Task AddPathsAsync(IEnumerable<string> paths)
    {
        if (IsFixing) return;

        var pending = new List<Task>();
        var addedAny = false;
        var ignoredAny = false;
        var input = paths as IReadOnlyList<string> ?? paths.ToList();

        foreach (var raw in input)
        {
            if (string.IsNullOrWhiteSpace(raw)) continue;
            string full;
            try
            {
                full = Path.GetFullPath(raw);
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
            {
                ignoredAny = true;
                continue;
            }

            if (Directory.Exists(full))
            {
                string[] entries;
                try
                {
                    entries = Directory.GetFiles(full, "*", SearchOption.TopDirectoryOnly);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    SetHint("Không đọc được thư mục.");
                    continue;
                }

                foreach (var entry in entries.OrderBy(e => Path.GetFileName(e), StringComparer.OrdinalIgnoreCase))
                {
                    if (IsSupportedWordExtension(Path.GetExtension(entry)) &&
                        TryAddFileForAnalysis(entry, out var task))
                    {
                        pending.Add(task!);
                        addedAny = true;
                    }
                }

                continue;
            }

            var extension = Path.GetExtension(full).ToLowerInvariant();
            if (IsSupportedWordExtension(extension))
            {
                if (TryAddFileForAnalysis(full, out var task))
                {
                    pending.Add(task!);
                    addedAny = true;
                }
            }
            else if (extension is ".docm" or ".dot" or ".dotm" or ".dotx")
            {
                if (Files.Any(f => string.Equals(f.SourcePath, full, StringComparison.OrdinalIgnoreCase))) continue;
                var item = new FileItemViewModel(this, full, FileItemState.Error);
                var (title, detail, retryable) = ErrorMessages.Describe(WordKeyErrorCode.UnsupportedFormat, full);
                item.Changed += OnItemChanged;
                item.SetErrorInfo(title, detail, retryable);
                Files.Add(item);
                addedAny = true;
            }
            else
            {
                ignoredAny = true;
            }
        }

        if (addedAny)
        {
            _lastFixSummary = null;
            if (SelectedFile is null)
            {
                SelectedFile = Files.FirstOrDefault();
            }

            UpdateAll();
        }

        if (ignoredAny) SetHint("Chỉ hỗ trợ .docx và .doc.");
        if (pending.Count > 0) await Task.WhenAll(pending);
        UpdateAll();
    }

    private static bool IsSupportedWordExtension(string extension) =>
        extension.Equals(".docx", StringComparison.OrdinalIgnoreCase) ||
        extension.Equals(".doc", StringComparison.OrdinalIgnoreCase);

    private bool TryAddFileForAnalysis(string path, out Task? analysisTask)
    {
        analysisTask = null;
        string full;
        try
        {
            full = Path.GetFullPath(path);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return false;
        }

        if (Files.Any(f => string.Equals(f.SourcePath, full, StringComparison.OrdinalIgnoreCase))) return false;

        var item = new FileItemViewModel(this, full);
        item.Changed += OnItemChanged;
        Files.Add(item);
        analysisTask = EnqueueAnalysis(item);
        return true;
    }

    private Task EnqueueAnalysis(FileItemViewModel item)
    {
        var tcs = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var startPump = false;
        lock (_queueLock)
        {
            if (!_pumping && _analysisQueue.Count == 0)
            {
                _analysisTotal = 0;
                _analysisDone = 0;
            }

            _analysisTotal++;
            _analysisQueue.Enqueue(item);
            _analysisCompletions[item] = tcs;
            if (!_pumping)
            {
                _pumping = true;
                startPump = true;
            }
        }

        if (startPump) _ = PumpAnalysisAsync();
        UpdateAll();
        return tcs.Task;
    }

    private async Task PumpAnalysisAsync()
    {
        while (true)
        {
            FileItemViewModel? item;
            lock (_queueLock)
            {
                if (_analysisQueue.Count == 0)
                {
                    _pumping = false;
                    break;
                }

                item = _analysisQueue.Dequeue();
            }

            try
            {
                if (Files.Contains(item) && item.State == FileItemState.Analyzing)
                {
                    OnPropertyChanged(nameof(StatusText));
                    await AnalyzeItemAsync(item);
                }
            }
            finally
            {
                TaskCompletionSource? tcs;
                lock (_queueLock)
                {
                    _analysisDone++;
                    _analysisCompletions.Remove(item, out tcs);
                }

                tcs?.TrySetResult();
                UpdateAll();
            }
        }

        UpdateAll();
    }

    private async Task AnalyzeItemAsync(FileItemViewModel item)
    {
        var cts = new CancellationTokenSource();
        _analysisTokens[item] = cts;
        try
        {
            var options = new FixOptions
            {
                Preset = NormalizationPreset.UnicodeNfcTimesNewRoman,
                OverrideExceptions = _overrideExceptions,
            };
            var analysis = await _engine.AnalyzeAsync(item.SourcePath, options, cts.Token);
            if (cts.IsCancellationRequested) return;
            item.ApplyAnalysis(analysis, _overrideExceptions);
        }
        catch (OperationCanceledException)
        {
            // Item was removed while it was being analysed.
        }
        catch (Exception ex)
        {
            if (!cts.IsCancellationRequested) item.SetError(ex, duringFix: false);
        }
        finally
        {
            _analysisTokens.TryRemove(item, out _);
            cts.Dispose();
        }
    }

    // ----- Removal / selection -----

    public void RemoveFile(FileItemViewModel item)
    {
        if (IsFixing) return;
        var index = Files.IndexOf(item);
        if (index < 0) return;

        Files.RemoveAt(index);
        if (_analysisTokens.TryGetValue(item, out var cts))
        {
            try
            {
                cts.Cancel();
            }
            catch (ObjectDisposedException)
            {
                // Analysis finished at the same moment.
            }
        }

        if (ReferenceEquals(_selectedFile, item))
        {
            SelectedFile = Files.Count == 0 ? null : Files[Math.Min(index, Files.Count - 1)];
        }

        if (FixedCount == 0) _lastFixSummary = null;
        UpdateAll();
    }

    public void MoveSelection(int delta)
    {
        if (Files.Count == 0) return;
        var index = _selectedFile is null ? -1 : Files.IndexOf(_selectedFile);
        if (index < 0)
        {
            SelectedFile = Files[0];
            return;
        }

        var next = Math.Clamp(index + delta, 0, Files.Count - 1);
        if (next != index) SelectedFile = Files[next];
    }

    public void FocusNeedsChoice()
    {
        var first = Files.FirstOrDefault(f => f.State == FileItemState.NeedsChoice);
        if (first is not null) SelectedFile = first;
    }

    // ----- Retry / override -----

    public async Task RetryItemAsync(FileItemViewModel item)
    {
        if (IsFixing) return;
        if (!Files.Contains(item)) return;
        if (item.State != FileItemState.Error || !item.IsRetryable) return;

        item.BeginAnalyze(_overrideExceptions);
        UpdateAll();
        await EnqueueAnalysis(item);
        UpdateAll();
    }

    /// <summary>Enables/disables the opt-in exception override and re-analyses all non-fixed files.</summary>
    public async Task SetOverrideExceptionsAsync(bool value)
    {
        if (_isFixing || IsAnalyzingAny) return;
        if (_overrideExceptions == value) return;

        _overrideExceptions = value;
        OnPropertyChanged(nameof(OverrideExceptions));
        OnPropertyChanged(nameof(OverrideToggleLabel));
        await ReanalyzeNonFixedAsync();
        UpdateAll();
    }

    private async Task ReanalyzeNonFixedAsync()
    {
        var targets = Files.Where(f => f.State is FileItemState.Ready or FileItemState.NeedsChoice or FileItemState.Clean).ToList();
        if (targets.Count == 0) return;

        var tasks = new List<Task>();
        foreach (var item in targets)
        {
            item.BeginAnalyze(_overrideExceptions);
            tasks.Add(EnqueueAnalysis(item));
        }

        UpdateAll();
        await Task.WhenAll(tasks);
        UpdateAll();
    }

    // ----- Fixing -----

    public async Task FixAllAsync()
    {
        if (_isFixing) return;
        var targets = Files.Where(f => f.State == FileItemState.Ready).ToList();
        if (targets.Count == 0) return;

        _fixCts?.Dispose();
        _fixCts = new CancellationTokenSource();
        var token = _fixCts.Token;
        _isFixing = true;
        _fixTotal = targets.Count;
        _fixCurrent = 0;
        _fixFixedCount = 0;
        _fixCanceled = false;
        _lastFixSummary = null;
        UpdateAll();

        try
        {
            for (var i = 0; i < targets.Count; i++)
            {
                if (token.IsCancellationRequested)
                {
                    _fixCanceled = true;
                    break;
                }

                var item = targets[i];
                if (!Files.Contains(item) || item.State != FileItemState.Ready) continue;

                _fixCurrent = i + 1;
                item.MarkFixing();
                UpdateAll();

                try
                {
                    var options = new FixOptions
                    {
                        Preset = NormalizationPreset.UnicodeNfcTimesNewRoman,
                        OverrideExceptions = _overrideExceptions,
                        Selections = item.BuildSelections(),
                    };
                    var result = await _engine.FixAsync(item.SourcePath, options, token);
                    item.ApplyFixResult(result);
                    if (result.Changed) _fixFixedCount++;
                }
                catch (OperationCanceledException)
                {
                    item.RestoreAfterCancel();
                    _fixCanceled = true;
                    break;
                }
                catch (Exception ex)
                {
                    item.SetError(ex, duringFix: true);
                }

                UpdateAll();
            }
        }
        finally
        {
            _isFixing = false;
            _fixCts?.Dispose();
            _fixCts = null;

            if (_fixCanceled)
            {
                _lastFixSummary = _fixFixedCount > 0 ? $"Đã hủy · đã sửa {_fixFixedCount} tệp" : "Đã hủy";
            }
            else if (_fixFixedCount > 0)
            {
                _lastFixSummary = $"Đã sửa {_fixFixedCount} tệp";
            }

            UpdateAll();
        }
    }

    public void CancelFix()
    {
        if (!_isFixing) return;
        try
        {
            _fixCts?.Cancel();
        }
        catch (ObjectDisposedException)
        {
            // Fix batch finished at the same moment.
        }
    }

    // ----- Primary / secondary actions -----

    private async Task ExecutePrimaryAsync()
    {
        switch (PrimaryMode)
        {
            case PrimaryActionMode.Fix:
                await FixAllAsync();
                break;
            case PrimaryActionMode.Cancel:
                CancelFix();
                break;
            case PrimaryActionMode.OpenFile:
            case PrimaryActionMode.OpenFolder:
                if (PrimaryFixedTarget is { } target) ExecuteOpenForMode(PrimaryMode, target);
                break;
        }
    }

    private void ExecuteSecondaryAction()
    {
        var spec = SecondarySpec;
        if (spec.Target is null || spec.Text is null) return;
        ExecuteOpenForMode(spec.OpenFile ? PrimaryActionMode.OpenFile : PrimaryActionMode.OpenFolder, spec.Target);
    }

    private static void ExecuteOpenForMode(PrimaryActionMode mode, FileItemViewModel target)
    {
        if (mode == PrimaryActionMode.OpenFile) target.OpenFileCommand.Execute(null);
        else target.OpenFolderCommand.Execute(null);
    }

    public void OpenFileFor(FileItemViewModel item)
    {
        _shell.OpenFile(item.TargetFilePath);
    }

    public void OpenFolderFor(FileItemViewModel item)
    {
        _shell.OpenFolder(item.TargetFilePath);
    }

    private void OpenResultsFolder()
    {
        if (FixedCount == 0) return;
        var target = PrimaryFixedTarget;
        if (target is not null) OpenFolderFor(target);
    }

    // ----- Keyboard actions -----

    public async Task ExecuteEnterAsync()
    {
        if (IsAnyOverlayOpen || IsFixing) return;
        if (ReadyCount > 0)
        {
            await FixAllAsync();
            return;
        }

        if (SelectedFile is { State: FileItemState.Fixed or FileItemState.Clean })
        {
            OpenFileFor(SelectedFile);
        }
    }

    public void HandleEscape()
    {
        if (IsAnyOverlayOpen)
        {
            CloseOverlays();
            return;
        }

        if (_isFixing)
        {
            CancelFix();
            return;
        }

        if (SelectedFile is not null)
        {
            if (SelectedFile.IsDetailsExpanded)
            {
                SelectedFile.ToggleDetailsCommand.Execute(null);
                return;
            }

            SelectedFile = null;
        }
    }

    // ----- Overlays / menu -----

    private void OpenOverlay(OverlayKind kind)
    {
        _isShortcutsOpen = kind == OverlayKind.Shortcuts;
        _isAboutOpen = kind == OverlayKind.About;
        _isOverridePanelOpen = kind == OverlayKind.Override;
        OnPropertyChanged(nameof(IsShortcutsOpen));
        OnPropertyChanged(nameof(IsAboutOpen));
        OnPropertyChanged(nameof(IsOverridePanelOpen));
        OnPropertyChanged(nameof(IsAnyOverlayOpen));
    }

    private void ToggleOverlay(OverlayKind kind)
    {
        var isOpen = kind switch
        {
            OverlayKind.Shortcuts => _isShortcutsOpen,
            OverlayKind.About => _isAboutOpen,
            OverlayKind.Override => _isOverridePanelOpen,
            _ => false,
        };
        if (isOpen) CloseOverlays();
        else OpenOverlay(kind);
    }

    public void CloseOverlays()
    {
        if (!IsAnyOverlayOpen) return;
        _isShortcutsOpen = false;
        _isAboutOpen = false;
        _isOverridePanelOpen = false;
        OnPropertyChanged(nameof(IsShortcutsOpen));
        OnPropertyChanged(nameof(IsAboutOpen));
        OnPropertyChanged(nameof(IsOverridePanelOpen));
        OnPropertyChanged(nameof(IsAnyOverlayOpen));
    }

    private void ToggleOverride()
    {
        if (!CanToggleOverride) return;
        CloseOverlays();
        _ = SetOverrideExceptionsAsync(!_overrideExceptions);
    }

    private void SetHint(string text)
    {
        _hintCts?.Cancel();
        _hintCts?.Dispose();
        var cts = new CancellationTokenSource();
        _hintCts = cts;
        _hintText = text;
        OnPropertyChanged(nameof(HintText));
        OnPropertyChanged(nameof(IsHintVisible));
        _ = ClearHintLaterAsync(cts);
    }

    private async Task ClearHintLaterAsync(CancellationTokenSource cts)
    {
        try
        {
            await Task.Delay(TimeSpan.FromSeconds(3), cts.Token);
        }
        catch (OperationCanceledException)
        {
            return;
        }

        if (!ReferenceEquals(_hintCts, cts)) return;
        _hintText = string.Empty;
        OnPropertyChanged(nameof(HintText));
        OnPropertyChanged(nameof(IsHintVisible));
    }

    // ----- Change propagation -----

    private void OnItemChanged(FileItemViewModel item) => UpdateAll();

    private void UpdateAll()
    {
        foreach (var name in ComputedProperties)
        {
            OnPropertyChanged(name);
        }

        AddFilesCommand.RaiseCanExecuteChanged();
        PrimaryCommand.RaiseCanExecuteChanged();
        SecondaryActionCommand.RaiseCanExecuteChanged();
        FocusNeedsChoiceCommand.RaiseCanExecuteChanged();
        OpenResultsFolderCommand.RaiseCanExecuteChanged();
        ToggleOverrideCommand.RaiseCanExecuteChanged();
    }
}
