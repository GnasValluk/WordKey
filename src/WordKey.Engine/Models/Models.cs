namespace WordKey.Engine.Models;

/// <summary>Text-level issue found in a run.</summary>
public enum IssueKind
{
    None,
    Tcvn3,
    VnTimeH,
    Vni,
    Viscii,
    Viqr,
    Nfd,
    MojibakeCp1252,
    MojibakeCp1258,
    Ambiguous,
}

/// <summary>A candidate codec with its preview, used for inline codec selection.</summary>
public sealed record CodecPreview(string Label, string PreviewText, double Confidence);

/// <summary>One text issue attached to a run inside a story part.</summary>
public sealed record RunIssue(
    string PartName,
    int ParagraphIndex,
    int RunIndex,
    IssueKind Kind,
    string FontName,
    double Confidence,
    string OriginalText,
    string? SuggestedText,
    IReadOnlyList<CodecPreview> Alternatives)
{
    /// <summary>Key matching <see cref="CodecSelection"/> and stable across analyze/fix.</summary>
    public string Key => $"{PartName}#{ParagraphIndex}#{RunIndex}";

    public bool IsAutoFixable => Kind != IssueKind.Ambiguous && SuggestedText is not null;

    public bool NeedsReview => Kind == IssueKind.Ambiguous;
}

/// <summary>Aggregated default exception (equation / symbol run / symbol bullet level).</summary>
/// <param name="Kind">One of: equation, symbol-run, numbering-bullet.</param>
public sealed record ExceptionSummary(string Kind, string FontName, int Count)
{
    public string Key => $"{Kind}:{FontName}";
}

/// <summary>Result of analysing a document without modifying it.</summary>
public sealed record DocumentAnalysis(
    string SourcePath,
    bool NeedsFix,
    bool RequiresReview,
    IReadOnlyList<RunIssue> Issues,
    IReadOnlyList<ExceptionSummary> Exceptions,
    IReadOnlyList<string> SourceFonts,
    int AffectedParagraphCount,
    int FontDeclarationsToChange,
    bool ConvertedFromLegacy = false)
{
    /// <summary>True when no text fix and no font declaration change is needed.</summary>
    public bool IsClean => !NeedsFix && !RequiresReview;

    public int RunsToFix => Issues.Count(i => i.IsAutoFixable);

    public int RunsNeedingReview => Issues.Count(i => i.NeedsReview);
}

/// <summary>Result of fixing a document.</summary>
public sealed record FixResult(
    string SourcePath,
    string? OutputPath,
    bool Changed,
    int RunsFixed,
    int FontDeclarationsChanged,
    IReadOnlyList<ExceptionSummary> ExceptionsPreserved,
    IReadOnlyList<string> Warnings,
    int RunsLeftForReview = 0,
    bool ConvertedFromLegacy = false);
