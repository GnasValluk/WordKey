using System.Collections.ObjectModel;
using System.Globalization;
using WordKey.Engine;
using WordKey.Engine.Models;

namespace WordKey.App.ViewModels;

public enum FileItemState
{
    Analyzing,
    Ready,
    NeedsChoice,
    Clean,
    Error,
    Fixing,
    Fixed,
}

/// <summary>Grouped text issue line shown in the detail panel (e.g. "TCVN3 · 12 đoạn, 48 run").</summary>
public sealed record IssueGroup(string Label, string Detail, string ConfidenceText);

/// <summary>One analysed file in the list, with its detail-panel state and user codec choices.</summary>
public sealed class FileItemViewModel : ObservableObject
{
    private static readonly string[] ComputedProperties =
    {
        nameof(State),
        nameof(IsAnalyzing),
        nameof(IsReady),
        nameof(IsNeedsChoice),
        nameof(IsClean),
        nameof(IsError),
        nameof(IsFixing),
        nameof(IsFixed),
        nameof(IsFixedOrClean),
        nameof(ShowPlanSections),
        nameof(ShowLegacyConversionNote),
        nameof(IsBusy),
        nameof(IsSelected),
        nameof(Subline),
        nameof(BadgeText),
        nameof(HasBadge),
        nameof(ShowCleanMessage),
        nameof(CleanMessage),
        nameof(ShowFixedSection),
        nameof(HasPendingChoices),
        nameof(PendingChoiceCount),
        nameof(ChoicesGuidance),
        nameof(IsOverrideActive),
        nameof(ShowOverrideNote),
        nameof(HasChoices),
        nameof(HasIssues),
        nameof(ShowDetailsToggle),
        nameof(DetailsToggleText),
        nameof(IsDetailsExpanded),
        nameof(DetailTitle),
        nameof(DetailPath),
        nameof(DetailPathDisplay),
        nameof(CanOpenTarget),
        nameof(HasIssueGroups),
        nameof(HasFontSwaps),
        nameof(ExtraFontsText),
        nameof(HasExtraFonts),
        nameof(HasExceptions),
        nameof(ExceptionsSummaryLine),
        nameof(FixedExceptionsLine),
        nameof(HasFixedExceptions),
        nameof(FixedSummaryLine),
        nameof(HasFixedSummary),
        nameof(HasResultWarnings),
        nameof(ErrorTitle),
        nameof(ErrorDetail),
        nameof(IsRetryable),
        nameof(TargetFilePath),
        nameof(OutputPath),
        nameof(ResultOutputFileName),
        nameof(RowAccessibleName),
        nameof(RemoveAccessibleName),
        nameof(FullPathTooltip),
    };

    private readonly MainViewModel _owner;
    private readonly Dictionary<string, CodecSelection> _selections = new(StringComparer.Ordinal);
    private DocumentAnalysis? _analysis;
    private FixResult? _result;
    private FileItemState _state;
    private string _errorTitle = string.Empty;
    private string _errorDetail = string.Empty;
    private bool _errorRetryable;
    private bool _detailsExpanded;
    private bool _isSelected;
    private bool _isOverrideActive;
    private int _fixedParagraphCount;

    public FileItemViewModel(MainViewModel owner, string sourcePath, FileItemState initialState = FileItemState.Analyzing)
    {
        _owner = owner;
        SourcePath = Path.GetFullPath(sourcePath);
        FileName = Path.GetFileName(SourcePath);
        FolderPath = Path.GetDirectoryName(SourcePath) ?? string.Empty;
        _state = initialState;

        RemoveCommand = new RelayCommand(() => _owner.RemoveFile(this));
        OpenFileCommand = new RelayCommand(() => _owner.OpenFileFor(this));
        OpenFolderCommand = new RelayCommand(() => _owner.OpenFolderFor(this));
        RetryCommand = new RelayCommand(() => _ = _owner.RetryItemAsync(this));
        ToggleDetailsCommand = new RelayCommand(ToggleDetails);
    }

    /// <summary>Raised whenever state or details that affect the window summary / CTA change.</summary>
    public event Action<FileItemViewModel>? Changed;

    public string SourcePath { get; }

    public string FileName { get; }

    public string FolderPath { get; }

    public string FullPathTooltip => SourcePath;

    public string RemoveAccessibleName => $"Xóa {FileName} khỏi danh sách";

    public string RowAccessibleName => $"{FileName}, {BadgeText switch { "" => "Đang xử lý", var b => b }}";

    public ObservableCollection<IssueDetailViewModel> Issues { get; } = new();

    public ObservableCollection<RunChoiceViewModel> Choices { get; } = new();

    public ObservableCollection<IssueGroup> IssueGroups { get; } = new();

    public ObservableCollection<string> FontSwaps { get; } = new();

    public ObservableCollection<string> ExceptionLines { get; } = new();

    public ObservableCollection<string> ResultWarnings { get; } = new();

    public RelayCommand RemoveCommand { get; }

    public RelayCommand OpenFileCommand { get; }

    public RelayCommand OpenFolderCommand { get; }

    public RelayCommand RetryCommand { get; }

    public RelayCommand ToggleDetailsCommand { get; }

    public FileItemState State => _state;

    public bool IsAnalyzing => _state == FileItemState.Analyzing;

    public bool IsReady => _state == FileItemState.Ready;

    public bool IsNeedsChoice => _state == FileItemState.NeedsChoice;

    public bool IsClean => _state == FileItemState.Clean;

    public bool IsError => _state == FileItemState.Error;

    public bool IsFixing => _state == FileItemState.Fixing;

    public bool IsFixed => _state == FileItemState.Fixed;

    public bool IsFixedOrClean => _state is FileItemState.Fixed or FileItemState.Clean;

    public bool IsBusy => _state is FileItemState.Analyzing or FileItemState.Fixing;

    /// <summary>True for the plan sections shown before fixing ("Kết quả sẽ áp dụng" …).</summary>
    public bool ShowPlanSections => _state is FileItemState.Ready or FileItemState.NeedsChoice;

    public bool ShowLegacyConversionNote => _analysis?.ConvertedFromLegacy == true && ShowPlanSections;

    public string LegacyConversionNote => "Tệp .doc sẽ được chuyển sang .docx bằng Microsoft Word trước khi sửa.";

    public bool IsSelected
    {
        get => _isSelected;
        internal set => SetProperty(ref _isSelected, value);
    }

    public bool IsOverrideActive => _isOverrideActive;

    public bool ShowOverrideNote => _isOverrideActive && ShowPlanSections;

    // ----- Detail panel data -----

    public string? OutputPath => _result?.Changed == true ? _result.OutputPath : null;

    public string? ResultOutputFileName => OutputPath is { } path ? Path.GetFileName(path) : null;

    public string TargetFilePath => _state == FileItemState.Fixed && OutputPath is { } output ? output : SourcePath;

    public string DetailTitle => ResultOutputFileName ?? FileName;

    public string DetailPath => TargetFilePath;

    public string DetailPathDisplay => ShortenPath(DetailPath);

    public bool CanOpenTarget => File.Exists(TargetFilePath);

    public string CleanMessage => "Tệp đã đúng Unicode NFC và Times New Roman.";

    public bool ShowCleanMessage => _state == FileItemState.Clean;

    public bool ShowFixedSection => _state == FileItemState.Fixed;

    public bool HasBadge => !string.IsNullOrEmpty(BadgeText);

    public string BadgeText => _state switch
    {
        FileItemState.Ready => "Sẵn sàng",
        FileItemState.NeedsChoice => "Cần chọn",
        FileItemState.Clean => "Đã chuẩn",
        FileItemState.Fixed => "Đã sửa",
        _ => string.Empty,
    };

    public string Subline => _state switch
    {
        FileItemState.Analyzing => "Đang phân tích…",
        FileItemState.NeedsChoice => BuildNeedsChoiceSubline(),
        FileItemState.Ready => BuildReadySubline(),
        FileItemState.Clean => "Không có lỗi · Times New Roman",
        FileItemState.Error => _errorTitle,
        FileItemState.Fixing => "Đang sửa…",
        FileItemState.Fixed => ResultOutputFileName is { } name ? $"Đã lưu {name}" : "Đã sửa",
        _ => string.Empty,
    };

    public int PendingChoiceCount =>
        _analysis?.Issues.Count(i => i.NeedsReview && !_selections.ContainsKey(i.Key)) ?? 0;

    public bool HasPendingChoices => PendingChoiceCount > 0;

    public bool HasChoices => Choices.Count > 0;

    public string ChoicesGuidance => HasPendingChoices
        ? "Chưa chắc bảng mã. Chọn cách đọc đúng cho đoạn này:"
        : "Đã chọn bảng mã. Có thể đổi lại nếu cần:";

    public bool HasIssues => Issues.Count > 0;

    public bool ShowDetailsToggle => Issues.Count > 0;

    public string DetailsToggleText => _detailsExpanded ? "Thu gọn ▴" : "Xem chi tiết ▾";

    public bool IsDetailsExpanded => _detailsExpanded;

    public bool HasIssueGroups => IssueGroups.Count > 0;

    public bool HasFontSwaps => FontSwaps.Count > 0;

    public string ExtraFontsText
    {
        get
        {
            var count = _analysis?.SourceFonts.Count ?? 0;
            return count > 4 ? $"+{count - 4} font khác" : string.Empty;
        }
    }

    public bool HasExtraFonts => (_analysis?.SourceFonts.Count ?? 0) > 4;

    public bool HasExceptions => ExceptionLines.Count > 0;

    public string ExceptionsSummaryLine =>
        ExceptionLines.Count == 0 ? string.Empty : "Giữ nguyên: " + string.Join(", ", ExceptionLines);

    public bool HasFixedExceptions => FixedExceptionItems.Count > 0;

    public IReadOnlyList<string> FixedExceptionItems =>
        _result?.ExceptionsPreserved.Select(CodecCatalog.ExceptionLine).ToList() ?? (IReadOnlyList<string>)Array.Empty<string>();

    public string FixedExceptionsLine => HasFixedExceptions ? "Giữ nguyên: " + string.Join(", ", FixedExceptionItems) : string.Empty;

    public bool HasFixedSummary => _state == FileItemState.Fixed && !string.IsNullOrEmpty(FixedSummaryLine);

    public string FixedSummaryLine
    {
        get
        {
            if (_result is null) return string.Empty;
            var parts = new List<string>();
            if (_result.RunsFixed > 0)
            {
                parts.Add($"Đã sửa {_fixedParagraphCount} đoạn · {_result.RunsFixed} run");
            }

            var fontNames = ShortFontList(_analysis?.SourceFonts ?? Array.Empty<string>());
            var fontChanged = _result.FontDeclarationsChanged > 0 || (_analysis?.FontDeclarationsToChange ?? 0) > 0;
            if (fontChanged && fontNames.Length > 0)
            {
                parts.Add(_result.RunsFixed > 0
                    ? $"font {fontNames} → Times New Roman"
                    : $"Đã chuẩn hóa font {fontNames} → Times New Roman");
            }
            else if (fontChanged && _result.RunsFixed == 0)
            {
                parts.Add($"Đã chuẩn hóa {_result.FontDeclarationsChanged} khai báo font → Times New Roman");
            }

            return parts.Count > 0 ? string.Join(" · ", parts) : "Đã chuẩn hóa tài liệu.";
        }
    }

    public bool HasResultWarnings => ResultWarnings.Count > 0;

    public string ErrorTitle => _errorTitle;

    public string ErrorDetail => _errorDetail;

    public bool IsRetryable => _errorRetryable;

    // ----- Mutations driven by MainViewModel -----

    public IReadOnlyList<CodecSelection> BuildSelections() => _selections.Values.ToList();

    public void BeginAnalyze(bool overrideActive)
    {
        _isOverrideActive = overrideActive;
        _analysis = null;
        _result = null;
        _fixedParagraphCount = 0;
        _errorTitle = string.Empty;
        _errorDetail = string.Empty;
        _errorRetryable = false;
        _detailsExpanded = false;
        _state = FileItemState.Analyzing;
        Issues.Clear();
        Choices.Clear();
        IssueGroups.Clear();
        FontSwaps.Clear();
        ExceptionLines.Clear();
        ResultWarnings.Clear();
        RetryCommand.RaiseCanExecuteChanged();
        NotifyComputed();
        Changed?.Invoke(this);
    }

    public void ApplyAnalysis(DocumentAnalysis analysis, bool overrideActive)
    {
        _isOverrideActive = overrideActive;
        _analysis = analysis;
        _result = null;
        _fixedParagraphCount = 0;
        _errorTitle = string.Empty;
        _errorDetail = string.Empty;
        _errorRetryable = false;

        // Drop decisions that no longer match an issue key.
        var keys = analysis.Issues.Select(i => i.Key).ToHashSet(StringComparer.Ordinal);
        foreach (var stale in _selections.Keys.Where(k => !keys.Contains(k)).ToList())
        {
            _selections.Remove(stale);
        }

        Issues.Clear();
        Choices.Clear();
        foreach (var issue in analysis.Issues)
        {
            _selections.TryGetValue(issue.Key, out var stored);
            if (issue.NeedsReview)
            {
                Choices.Add(new RunChoiceViewModel(this, issue, stored));
            }
            else if (issue.IsAutoFixable)
            {
                Issues.Add(new IssueDetailViewModel(this, issue, stored));
            }
        }

        _state = ComputeReviewState(analysis);
        RebuildDetailCollections();
        NotifyComputed();
        Changed?.Invoke(this);
    }

    public void MarkFixing()
    {
        _result = null;
        _errorTitle = string.Empty;
        _errorDetail = string.Empty;
        _errorRetryable = false;
        _state = FileItemState.Fixing;
        NotifyComputed();
        Changed?.Invoke(this);
    }

    public void ApplyFixResult(FixResult result)
    {
        _fixedParagraphCount = ActiveTextIssues().Select(i => (i.PartName, i.ParagraphIndex)).Distinct().Count();
        _result = result;
        _errorTitle = string.Empty;
        _errorDetail = string.Empty;
        _errorRetryable = false;
        _state = result.Changed ? FileItemState.Fixed : FileItemState.Clean;
        _detailsExpanded = false;
        ResultWarnings.Clear();
        if (result.Changed)
        {
            foreach (var warning in result.Warnings) ResultWarnings.Add(warning);
        }
        NotifyComputed();
        Changed?.Invoke(this);
    }

    public void RestoreAfterCancel()
    {
        _result = null;
        _errorTitle = string.Empty;
        _errorDetail = string.Empty;
        _errorRetryable = false;
        _state = _analysis is null ? FileItemState.Ready : ComputeReviewState(_analysis);
        NotifyComputed();
        Changed?.Invoke(this);
    }

    public void SetError(Exception exception, bool duringFix)
    {
        var (title, detail, retryable) = ErrorMessages.Describe(exception, SourcePath);
        SetErrorInfo(title, detail, duringFix || retryable);
    }

    public void SetErrorInfo(string title, string detail, bool retryable)
    {
        _result = null;
        _errorTitle = title;
        _errorDetail = detail;
        _errorRetryable = retryable;
        _state = FileItemState.Error;
        NotifyComputed();
        Changed?.Invoke(this);
    }

    /// <summary>Called by inline codec selectors / ambiguous-run choices.</summary>
    public void ApplySelection(string key, CodecSelection? selection)
    {
        if (selection is null)
        {
            _selections.Remove(key);
        }
        else
        {
            _selections[key] = selection;
        }

        if (_analysis is not null && _state is FileItemState.Ready or FileItemState.NeedsChoice or FileItemState.Clean)
        {
            _state = ComputeReviewState(_analysis);
        }

        RebuildDetailCollections();
        NotifyComputed();
        Changed?.Invoke(this);
    }

    private void ToggleDetails()
    {
        _detailsExpanded = !_detailsExpanded;
        OnPropertyChanged(nameof(IsDetailsExpanded));
        OnPropertyChanged(nameof(DetailsToggleText));
    }

    // ----- State computation -----

    private FileItemState ComputeReviewState(DocumentAnalysis analysis)
    {
        if (analysis.Issues.Any(i => i.NeedsReview && !_selections.ContainsKey(i.Key)))
        {
            return FileItemState.NeedsChoice;
        }

        return HasEffectiveWork(analysis) ? FileItemState.Ready : FileItemState.Clean;
    }

    private bool HasEffectiveWork(DocumentAnalysis analysis)
    {
        if (analysis.FontDeclarationsToChange > 0) return true;
        return ActiveTextIssues().Count > 0;
    }

    private List<RunIssue> ActiveTextIssues()
    {
        var result = new List<RunIssue>();
        if (_analysis is null) return result;

        foreach (var issue in _analysis.Issues)
        {
            if (_selections.TryGetValue(issue.Key, out var selection))
            {
                if (selection.KeepOriginal) continue;
                var preview = WordKeyEngine.PreviewCodec(issue.OriginalText, selection.Codec);
                if (!string.Equals(preview, issue.OriginalText, StringComparison.Ordinal)) result.Add(issue);
            }
            else if (issue.IsAutoFixable)
            {
                var suggested = issue.SuggestedText ?? issue.OriginalText;
                if (!string.Equals(suggested, issue.OriginalText, StringComparison.Ordinal)) result.Add(issue);
            }
        }

        return result;
    }

    private string EffectiveCodecLabel(RunIssue issue)
    {
        if (_selections.TryGetValue(issue.Key, out var selection) && !selection.KeepOriginal)
        {
            return CodecCatalog.InputCodecLabel(selection.Codec);
        }

        return CodecCatalog.InputCodecLabel(issue.Kind);
    }

    private double EffectiveConfidence(RunIssue issue)
    {
        if (_selections.TryGetValue(issue.Key, out var selection) && !selection.KeepOriginal)
        {
            var label = CodecCatalog.PreviewLabel(selection.Codec);
            var match = issue.Alternatives.FirstOrDefault(a => a.Label == label);
            if (match is not null) return match.Confidence;
        }

        return issue.Confidence;
    }

    private void RebuildDetailCollections()
    {
        IssueGroups.Clear();
        FontSwaps.Clear();
        ExceptionLines.Clear();
        if (_analysis is null) return;

        foreach (var group in ActiveTextIssues().GroupBy(EffectiveCodecLabel))
        {
            var items = group.ToList();
            var paragraphs = items.Select(i => (i.PartName, i.ParagraphIndex)).Distinct().Count();
            var minConfidence = items.Min(EffectiveConfidence);
            IssueGroups.Add(new IssueGroup(
                group.Key,
                $"{paragraphs} đoạn, {items.Count} run",
                $"Tin cậy thấp nhất {minConfidence.ToString("0.00", CultureInfo.InvariantCulture)}"));
        }

        foreach (var font in _analysis.SourceFonts.Take(4))
        {
            FontSwaps.Add($"{font} → Times New Roman");
        }

        foreach (var exception in _analysis.Exceptions)
        {
            ExceptionLines.Add(CodecCatalog.ExceptionLine(exception));
        }
    }

    private string BuildReadySubline()
    {
        var active = ActiveTextIssues();
        if (active.Count > 0)
        {
            var codecs = string.Join(" + ", active.Select(EffectiveCodecLabel).Distinct());
            var paragraphs = active.Select(i => (i.PartName, i.ParagraphIndex)).Distinct().Count();
            var minConfidence = active.Min(EffectiveConfidence).ToString("0.00", CultureInfo.InvariantCulture);
            return $"{codecs} · {paragraphs} đoạn · {minConfidence}";
        }

        var fonts = _analysis?.SourceFonts ?? Array.Empty<string>();
        if (fonts.Count > 0)
        {
            return $"Font {ShortFontList(fonts)} → Times New Roman";
        }

        if ((_analysis?.FontDeclarationsToChange ?? 0) > 0)
        {
            return "Chuẩn hóa font → Times New Roman";
        }

        return "Không có lỗi · Times New Roman";
    }

    private string BuildNeedsChoiceSubline() =>
        $"Chưa chắc bảng mã · chọn bảng mã cho {PendingChoiceCount} đoạn";

    private static string ShortFontList(IReadOnlyList<string> fonts)
    {
        if (fonts.Count == 0) return string.Empty;
        var names = string.Join(", ", fonts.Take(2));
        return fonts.Count > 2 ? $"{names} +{fonts.Count - 2}" : names;
    }

    private static string ShortenPath(string path)
    {
        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        if (!string.IsNullOrEmpty(home) && path.StartsWith(home, StringComparison.OrdinalIgnoreCase))
        {
            return "~" + path[home.Length..];
        }

        return path;
    }

    private void NotifyComputed()
    {
        foreach (var name in ComputedProperties)
        {
            OnPropertyChanged(name);
        }

        RetryCommand.RaiseCanExecuteChanged();
    }
}
