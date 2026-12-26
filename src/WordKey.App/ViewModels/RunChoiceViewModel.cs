using System.Collections.ObjectModel;
using WordKey.Engine.Models;

namespace WordKey.App.ViewModels;

/// <summary>One radio-like codec choice for an ambiguous run.</summary>
public sealed class RunChoiceOption : ObservableObject
{
    private readonly Action<RunChoiceOption> _select;
    private bool _isSelected;

    public RunChoiceOption(
        string label,
        string previewText,
        double confidence,
        IssueKind? codec,
        bool keepOriginal,
        Action<RunChoiceOption> select)
    {
        Label = label;
        PreviewText = previewText;
        Confidence = confidence;
        Codec = codec;
        KeepOriginal = keepOriginal;
        _select = select;
        SelectCommand = new RelayCommand(() => _select(this));
    }

    public string Label { get; }

    public string PreviewText { get; }

    public double Confidence { get; }

    public IssueKind? Codec { get; }

    public bool KeepOriginal { get; }

    public string ConfidenceText => CodecCatalog.ConfidenceText(Confidence);

    public bool ShowConfidence => !KeepOriginal && Confidence > 0;

    public RelayCommand SelectCommand { get; }

    public bool IsSelected
    {
        get => _isSelected;
        internal set => SetProperty(ref _isSelected, value);
    }
}

/// <summary>Low-confidence run: the user must pick a codec (or keep original) before fixing.</summary>
public sealed class RunChoiceViewModel : ObservableObject
{
    private readonly FileItemViewModel _file;
    private readonly RunIssue _issue;
    private bool _hasSelection;
    private string _selectedPreview;

    public RunChoiceViewModel(FileItemViewModel file, RunIssue issue, CodecSelection? stored)
    {
        _file = file;
        _issue = issue;
        _selectedPreview = issue.OriginalText;

        Options = new ObservableCollection<RunChoiceOption>();
        foreach (var alternative in issue.Alternatives)
        {
            var kind = CodecCatalog.KindFromPreviewLabel(alternative.Label);
            if (kind is null) continue;
            Options.Add(new RunChoiceOption(
                alternative.Label,
                alternative.PreviewText,
                alternative.Confidence,
                kind,
                keepOriginal: false,
                Select));
        }
        Options.Add(new RunChoiceOption("Giữ nguyên nội dung", issue.OriginalText, 0, null, keepOriginal: true, Select));

        if (stored is not null)
        {
            var match = stored.KeepOriginal
                ? Options.LastOrDefault(o => o.KeepOriginal)
                : Options.FirstOrDefault(o => !o.KeepOriginal && o.Codec == stored.Codec);
            if (match is not null) Select(match, applyToFile: false);
        }
    }

    public string Key => _issue.Key;

    public string Title => $"{CodecCatalog.Location(_issue)} · font {FontName}";

    public string FontName => string.IsNullOrWhiteSpace(_issue.FontName) ? "(kế thừa)" : _issue.FontName;

    public string OriginalText => _issue.OriginalText;

    public string Guidance => "Chưa chắc bảng mã. Chọn cách đọc đúng cho đoạn này:";

    public ObservableCollection<RunChoiceOption> Options { get; }

    public bool HasSelection
    {
        get => _hasSelection;
        private set => SetProperty(ref _hasSelection, value);
    }

    public string SelectedPreview
    {
        get => _selectedPreview;
        private set => SetProperty(ref _selectedPreview, value);
    }

    public void Select(RunChoiceOption option) => Select(option, applyToFile: true);

    private void Select(RunChoiceOption option, bool applyToFile)
    {
        foreach (var candidate in Options)
        {
            candidate.IsSelected = ReferenceEquals(candidate, option);
        }

        HasSelection = true;
        SelectedPreview = option.PreviewText;

        if (!applyToFile) return;

        if (option.KeepOriginal)
        {
            _file.ApplySelection(Key, new CodecSelection(
                _issue.PartName,
                _issue.ParagraphIndex,
                _issue.RunIndex,
                IssueKind.None,
                KeepOriginal: true));
        }
        else if (option.Codec is { } codec)
        {
            _file.ApplySelection(Key, new CodecSelection(
                _issue.PartName,
                _issue.ParagraphIndex,
                _issue.RunIndex,
                codec));
        }
    }
}
