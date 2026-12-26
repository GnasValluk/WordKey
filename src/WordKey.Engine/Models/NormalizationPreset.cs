namespace WordKey.Engine.Models;

/// <summary>
/// Normalization target. Only the default preset (Unicode NFC + Times New Roman)
/// is offered in the MVP; the type exists so other fonts/presets can be added later.
/// </summary>
public sealed record NormalizationPreset(string Name, string TargetFont)
{
    public static NormalizationPreset UnicodeNfcTimesNewRoman { get; } =
        new("Unicode NFC · Times New Roman", "Times New Roman");

    public bool NormalizeToNfc { get; init; } = true;
}

/// <summary>
/// Manual decision for one run returned by <see cref="DocumentAnalysis.Issues"/>.
/// Use <paramref name="KeepOriginal"/> to keep the source text and only normalize fonts,
/// or a concrete codec (<see cref="IssueKind.Tcvn3"/>, Vni, Viscii, Viqr, Nfd,
/// MojibakeCp1252, MojibakeCp1258, VnTimeH) to decode the run with that codec.
/// </summary>
public sealed record CodecSelection(string PartName, int ParagraphIndex, int RunIndex, IssueKind Codec, bool KeepOriginal = false)
{
    public string Key => $"{PartName}#{ParagraphIndex}#{RunIndex}";
}

/// <summary>Options controlling analysis and fix operations.</summary>
public sealed record FixOptions
{
    public NormalizationPreset Preset { get; init; } = NormalizationPreset.UnicodeNfcTimesNewRoman;

    /// <summary>
    /// Opt-in override: normalize equations (Cambria Math) and symbol-font runs /
    /// bullets to the target font too. Default is false (exceptions are preserved).
    /// </summary>
    public bool OverrideExceptions { get; init; }

    /// <summary>Optional per-run codec choices (low-confidence runs / user overrides).</summary>
    public IReadOnlyList<CodecSelection> Selections { get; init; } = Array.Empty<CodecSelection>();

    /// <summary>Suffix appended to the source file name; collisions become "name (2).docx", …</summary>
    public string OutputSuffix { get; init; } = "_Unicode";
}
