using System.Text;
using System.Text.RegularExpressions;
using WordKey.Engine.Codecs;
using WordKey.Engine.Models;

namespace WordKey.Engine.Detection;

/// <summary>Outcome of text-level detection for one run.</summary>
public sealed record DetectionResult(
    IssueKind Kind,
    double Confidence,
    string? SuggestedText,
    IReadOnlyList<CodecPreview> Alternatives)
{
    public static readonly DetectionResult None =
        new(IssueKind.None, 0, null, Array.Empty<CodecPreview>());
}

/// <summary>
/// Detects legacy encoding, VIQR, mojibake and non-NFC text for a run.
/// Font hints are combined with Vietnamese scoring; ASCII-only runs are never decoded.
/// </summary>
public static partial class TextIssueDetector
{
    /// <summary>Minimum confidence for automatic fixes; below this the run is Ambiguous.</summary>
    public const double AutoFixThreshold = 0.85;

    [GeneratedRegex(@"[aeiouyAEIOUY][\^\\(\+\`'~\.\?]")]
    private static partial Regex ViqrMarkerRegex();

    [GeneratedRegex(@"[aeiouyAEIOUY][\^\(\+]")]
    private static partial Regex ViqrStrongRegex();

    public static DetectionResult Detect(string text, FontHint hint)
    {
        if (string.IsNullOrEmpty(text)) return DetectionResult.None;

        var isAscii = VietnameseScorer.IsAscii(text);
        var hasNonAscii = !isAscii;
        var needsNfc = !text.IsNormalized(NormalizationForm.FormC);
        var nfcText = needsNfc ? VietnameseCodecs.NormalizeNfc(text) : text;

        // 1. Unicode NFD / scrambled combining marks: deterministic NFC normalization.
        //    Legacy surfaces are precomposed (NFC), so non-NFC text is always Unicode.
        if (needsNfc)
        {
            return new DetectionResult(IssueKind.Nfd, 0.99, nfcText, Array.Empty<CodecPreview>());
        }

        // 2. Legacy font hint. Non-ASCII is required: ASCII-only text inside a legacy
        //    font (English, numbers, email, codes) is never decoded. Text that is already
        //    valid Unicode Vietnamese is never decoded either, even if the run still
        //    carries a legacy font name (partially converted documents).
        var isLikelyCleanVietnamese = VietnameseScorer.IsLikelyCleanVietnamese(text);
        if (hint != FontHint.None && hasNonAscii && !isLikelyCleanVietnamese)
        {
            var decoded = hint switch
            {
                FontHint.Tcvn3 => VietnameseCodecs.Decode(text, LegacyCodec.Tcvn3),
                FontHint.Tcvn3Heading => VietnameseCodecs.DecodeVnTimeH(text),
                FontHint.Vni => VietnameseCodecs.Decode(text, LegacyCodec.Vni),
                FontHint.Viscii => VietnameseCodecs.Decode(text, LegacyCodec.Viscii),
                _ => text,
            };

            if (!string.Equals(decoded, text, StringComparison.Ordinal))
            {
                var decodedScore = VietnameseScorer.Score(decoded);
                var surfaceScore = VietnameseScorer.Score(text);
                if (decodedScore >= 0.85 && decodedScore >= surfaceScore - 0.02)
                {
                    var kind = hint switch
                    {
                        FontHint.Tcvn3 => IssueKind.Tcvn3,
                        FontHint.Tcvn3Heading => IssueKind.VnTimeH,
                        FontHint.Vni => IssueKind.Vni,
                        FontHint.Viscii => IssueKind.Viscii,
                        _ => IssueKind.None,
                    };
                    var confidence = Math.Min(1.0, 0.6 + 0.4 * decodedScore);
                    return new DetectionResult(kind, confidence, decoded, Array.Empty<CodecPreview>());
                }
            }
        }

        var candidates = new List<DetectionResult>();

        // 3. Mojibake: UTF-8 bytes mis-read as Windows-1252 or Windows-1258.
        //    Both share most of the byte table; when they produce the same text the
        //    CP1252 candidate wins (no duplicate/ambiguous previews).
        if (hasNonAscii && HasMojibakeSignature(text))
        {
            var surfaceScore = VietnameseScorer.Score(text);

            void AddMojibake(IssueKind kind, bool ok, string decoded)
            {
                if (!ok || string.Equals(decoded, text, StringComparison.Ordinal)) return;
                if (candidates.Any(c => string.Equals(c.SuggestedText, decoded, StringComparison.Ordinal))) return;
                var decodedScore = VietnameseScorer.Score(decoded);
                if (decodedScore >= 0.90 && decodedScore >= surfaceScore + 0.03 &&
                    VietnameseScorer.CountVietnameseLetters(decoded) >= 2)
                {
                    var confidence = Math.Min(1.0, 0.80 + 0.20 * decodedScore);
                    candidates.Add(new DetectionResult(kind, confidence, decoded, Array.Empty<CodecPreview>()));
                }
            }

            AddMojibake(IssueKind.MojibakeCp1252,
                VietnameseCodecs.TryUndoMojibakeCp1252(text, out var undone1252), undone1252);
            AddMojibake(IssueKind.MojibakeCp1258,
                VietnameseCodecs.TryUndoMojibakeCp1258(text, out var undone1258), undone1258);
        }

        // 4. VIQR: plain ASCII with Vietnamese markers.
        if (isAscii && HasViqrSignature(text))
        {
            var decoded = VietnameseCodecs.Decode(text, LegacyCodec.Viqr);
            if (!string.Equals(decoded, text, StringComparison.Ordinal))
            {
                var decodedScore = VietnameseScorer.Score(decoded);
                var surfaceScore = VietnameseScorer.Score(text);
                if (decodedScore >= 0.90 && decodedScore - surfaceScore >= 0.15 &&
                    VietnameseScorer.CountVietnameseLetters(decoded) >= 2)
                {
                    var confidence = Math.Min(1.0, 0.55 + 0.45 * decodedScore);
                    candidates.Add(new DetectionResult(IssueKind.Viqr, confidence, decoded, Array.Empty<CodecPreview>()));
                }
            }
        }

        // 5. Legacy surface without a font hint: try the three codecs and keep only
        //    decodings that look clearly more like Vietnamese than the surface.
        if (hint == FontHint.None && hasNonAscii && !isLikelyCleanVietnamese)
        {
            var surfaceScore = VietnameseScorer.Score(text);
            TryLegacyCandidate(text, LegacyCodec.Tcvn3, IssueKind.Tcvn3, surfaceScore, candidates);
            TryLegacyCandidate(text, LegacyCodec.Vni, IssueKind.Vni, surfaceScore, candidates);
            TryLegacyCandidate(text, LegacyCodec.Viscii, IssueKind.Viscii, surfaceScore, candidates);
        }

        if (candidates.Count == 0) return DetectionResult.None;

        var ordered = candidates.OrderByDescending(c => c.Confidence).ToList();
        var best = ordered[0];
        var tied = ordered.Count > 1 && best.Confidence - ordered[1].Confidence < 0.08;
        var secondScore = ordered.Count > 1 ? ordered[1].Confidence : 0;

        // NFD is unambiguous even when a weak legacy candidate exists; for codecs a
        // tie between two plausible decodings must go to the user.
        if (best.Kind == IssueKind.Nfd && best.Confidence >= AutoFixThreshold)
        {
            var competing = ordered.Skip(1).Where(c => c.Kind != IssueKind.Nfd).ToList();
            if (competing.Count == 0 || competing[0].Confidence < AutoFixThreshold - 0.10)
            {
                return best;
            }
        }

        if (best.Confidence >= AutoFixThreshold && !tied)
        {
            return best;
        }

        var alternatives = ordered
            .Take(4)
            .Select(c => new CodecPreview(LabelFor(c.Kind), c.SuggestedText ?? text, c.Confidence))
            .ToList();
        _ = secondScore;
        return new DetectionResult(IssueKind.Ambiguous, best.Confidence, null, alternatives);
    }

    private static void TryLegacyCandidate(
        string text,
        LegacyCodec codec,
        IssueKind kind,
        double surfaceScore,
        List<DetectionResult> candidates)
    {
        var decoded = VietnameseCodecs.Decode(text, codec);
        if (string.Equals(decoded, text, StringComparison.Ordinal)) return;

        var decodedScore = VietnameseScorer.Score(decoded);
        if (decodedScore >= 0.93 && decodedScore >= surfaceScore + 0.04)
        {
            var confidence = Math.Min(0.88, 0.45 + 0.45 * decodedScore);
            candidates.Add(new DetectionResult(kind, confidence, decoded, Array.Empty<CodecPreview>()));
        }
    }

    private static bool HasMojibakeSignature(string text)
    {
        return text.Contains("Ã", StringComparison.Ordinal) ||
               text.Contains("Â", StringComparison.Ordinal) ||
               text.Contains("Ä", StringComparison.Ordinal) ||
               text.Contains("Å", StringComparison.Ordinal) ||
               text.Contains("Æ", StringComparison.Ordinal) ||
               text.Contains("Ă", StringComparison.Ordinal) ||
               text.Contains("á»", StringComparison.Ordinal) ||
               text.Contains("áº", StringComparison.Ordinal) ||
               text.Contains("â€", StringComparison.Ordinal);
    }

    private static bool HasViqrSignature(string text)
    {
        var markers = ViqrMarkerRegex().Matches(text).Count;
        if (markers == 0) return false;

        var hasDdPair = text.Contains("dd", StringComparison.OrdinalIgnoreCase);
        var hasStrongMarker = ViqrStrongRegex().IsMatch(text);
        if (!hasStrongMarker && !hasDdPair) return false;

        return markers >= 2 || hasDdPair;
    }

    private static string LabelFor(IssueKind kind) => kind switch
    {
        IssueKind.Tcvn3 or IssueKind.VnTimeH => "TCVN3/ABC",
        IssueKind.Vni => "VNI",
        IssueKind.Viscii => "VISCII",
        IssueKind.Viqr => "VIQR",
        IssueKind.MojibakeCp1252 => "Mojibake (UTF-8/CP1252)",
        IssueKind.MojibakeCp1258 => "Mojibake (UTF-8/CP1258)",
        IssueKind.Nfd => "Unicode NFD",
        _ => "Không xác định",
    };
}
