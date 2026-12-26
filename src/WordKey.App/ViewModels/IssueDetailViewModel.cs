using WordKey.Engine;
using WordKey.Engine.Models;

namespace WordKey.App.ViewModels;

/// <summary>One selectable codec option for a non-ambiguous run (Auto / concrete codec / Keep).</summary>
public sealed class IssueCodecOption
{
    public IssueCodecOption(string label, IssueKind? codec, bool keepOriginal = false)
    {
        Label = label;
        Codec = codec;
        KeepOriginal = keepOriginal;
    }

    public string Label { get; }

    public IssueKind? Codec { get; }

    public bool KeepOriginal { get; }
}

/// <summary>Detail row for one auto-detected issue, with inline codec selector and live preview.</summary>
public sealed class IssueDetailViewModel : ObservableObject
{
    private readonly FileItemViewModel _file;
    private readonly RunIssue _issue;
    private IssueCodecOption _selectedOption;
    private string _suggestedText;

    public IssueDetailViewModel(FileItemViewModel file, RunIssue issue, CodecSelection? stored)
    {
        _file = file;
        _issue = issue;

        var options = new List<IssueCodecOption> { new("Tự động", null) };
        foreach (var codec in CodecCatalog.ConcreteCodecs)
        {
            options.Add(new IssueCodecOption(CodecCatalog.Label(codec), codec));
        }
        options.Add(new IssueCodecOption("Giữ nguyên", null, keepOriginal: true));
        Options = options;

        IssueCodecOption selected = options[0];
        if (stored is not null)
        {
            if (stored.KeepOriginal)
            {
                selected = options[^1];
            }
            else
            {
                selected = options.FirstOrDefault(o => o.Codec == stored.Codec) ?? options[0];
            }
        }

        _selectedOption = selected;
        _suggestedText = ComputePreview(selected);
    }

    public RunIssue Issue => _issue;

    public string Key => _issue.Key;

    public string Location => CodecCatalog.Location(_issue);

    public string FontName => string.IsNullOrWhiteSpace(_issue.FontName) ? "(kế thừa)" : _issue.FontName;

    public string OriginalText => _issue.OriginalText;

    public string SuggestedText
    {
        get => _suggestedText;
        private set => SetProperty(ref _suggestedText, value);
    }

    public string CodecLabel => CodecCatalog.Label(_issue.Kind);

    public string ConfidenceText => CodecCatalog.ConfidenceWithWord(_issue.Confidence);

    public IReadOnlyList<IssueCodecOption> Options { get; }

    public IssueCodecOption SelectedOption
    {
        get => _selectedOption;
        set
        {
            if (value is null || ReferenceEquals(_selectedOption, value)) return;
            _selectedOption = value;
            OnPropertyChanged();

            CodecSelection? selection = value.KeepOriginal
                ? new CodecSelection(_issue.PartName, _issue.ParagraphIndex, _issue.RunIndex, IssueKind.None, KeepOriginal: true)
                : value.Codec is { } codec
                    ? new CodecSelection(_issue.PartName, _issue.ParagraphIndex, _issue.RunIndex, codec)
                    : null;
            _file.ApplySelection(Key, selection);
            UpdatePreview();
        }
    }

    public bool IsOverridden => _selectedOption.Codec is not null || _selectedOption.KeepOriginal;

    public bool IsAuto => !IsOverridden;

    public string PreviewCaption => _selectedOption.KeepOriginal
        ? "Giữ nguyên nội dung"
        : _selectedOption.Codec is { } codec
            ? CodecCatalog.Label(codec)
            : CodecCatalog.Label(_issue.Kind);

    private string ComputePreview(IssueCodecOption option)
    {
        if (option.KeepOriginal) return _issue.OriginalText;
        if (option.Codec is { } codec) return WordKeyEngine.PreviewCodec(_issue.OriginalText, codec);
        return _issue.SuggestedText ?? _issue.OriginalText;
    }

    private void UpdatePreview()
    {
        SuggestedText = ComputePreview(_selectedOption);
        OnPropertyChanged(nameof(IsOverridden));
        OnPropertyChanged(nameof(IsAuto));
        OnPropertyChanged(nameof(PreviewCaption));
    }
}
