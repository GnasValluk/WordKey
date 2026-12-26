using System.Globalization;
using WordKey.Engine.Models;

namespace WordKey.App.ViewModels;

/// <summary>Vietnamese UI labels for engine enums; no engine logic lives here.</summary>
public static class CodecCatalog
{
    public static readonly IssueKind[] ConcreteCodecs =
    {
        IssueKind.Tcvn3,
        IssueKind.Vni,
        IssueKind.Viscii,
        IssueKind.Viqr,
        IssueKind.Nfd,
        IssueKind.MojibakeCp1252,
        IssueKind.MojibakeCp1258,
    };

    public static string Label(IssueKind kind) => kind switch
    {
        IssueKind.None => "Không có lỗi",
        IssueKind.Tcvn3 => "TCVN3/ABC",
        IssueKind.VnTimeH => "TCVN3/ABC (chữ hoa)",
        IssueKind.Vni => "VNI",
        IssueKind.Viscii => "VISCII",
        IssueKind.Viqr => "VIQR",
        IssueKind.Nfd => "Unicode NFD",
        IssueKind.MojibakeCp1252 => "Mojibake (UTF-8/CP1252)",
        IssueKind.MojibakeCp1258 => "Mojibake (UTF-8/CP1258)",
        IssueKind.Ambiguous => "Chưa chắc bảng mã",
        _ => "Không xác định",
    };

    public static string InputCodecLabel(IssueKind kind) => kind switch
    {
        IssueKind.None => "Không rõ",
        IssueKind.Tcvn3 or IssueKind.VnTimeH => "TCVN3",
        IssueKind.Vni => "VNI",
        IssueKind.Viscii => "VISCII",
        IssueKind.Viqr => "VIQR",
        IssueKind.Nfd => "NFD",
        IssueKind.MojibakeCp1252 => "Mojibake CP1252",
        IssueKind.MojibakeCp1258 => "Mojibake CP1258",
        IssueKind.Ambiguous => "Chưa chắc bảng mã",
        _ => "Không rõ",
    };

    /// <summary>Label used by <see cref="WordKey.Engine.Models.CodecPreview"/> for a codec.</summary>
    public static string PreviewLabel(IssueKind kind) => kind switch
    {
        IssueKind.Tcvn3 or IssueKind.VnTimeH => "TCVN3/ABC",
        IssueKind.Vni => "VNI",
        IssueKind.Viscii => "VISCII",
        IssueKind.Viqr => "VIQR",
        IssueKind.Nfd => "Unicode NFD",
        IssueKind.MojibakeCp1252 => "Mojibake (UTF-8/CP1252)",
        IssueKind.MojibakeCp1258 => "Mojibake (UTF-8/CP1258)",
        _ => Label(kind),
    };

    /// <summary>Maps labels emitted by TextIssueDetector.CodecPreview and UI combos back to kinds.</summary>
    public static IssueKind? KindFromPreviewLabel(string label) => label switch
    {
        "TCVN3/ABC" => IssueKind.Tcvn3,
        "VNI" => IssueKind.Vni,
        "VISCII" => IssueKind.Viscii,
        "VIQR" => IssueKind.Viqr,
        "Unicode NFD" => IssueKind.Nfd,
        "Mojibake (UTF-8/CP1252)" => IssueKind.MojibakeCp1252,
        "Mojibake (UTF-8/CP1258)" => IssueKind.MojibakeCp1258,
        _ => null,
    };

    public static string ConfidenceText(double confidence) =>
        string.Create(CultureInfo.InvariantCulture, $"{confidence:0.00}");

    public static string ConfidenceWithWord(double confidence) =>
        string.Create(CultureInfo.InvariantCulture, $"{confidence:0.00} · {ConfidenceWord(confidence)}");

    public static string ConfidenceWord(double confidence) =>
        confidence >= 0.95 ? "cao" : confidence >= 0.85 ? "vừa" : "thấp";

    public static string PartDisplay(string partName)
    {
        var lower = partName.ToLowerInvariant();
        var name = Path.GetFileNameWithoutExtension(lower);
        if (name == "document") return "Nội dung";
        if (name.StartsWith("header", StringComparison.Ordinal)) return "Đầu trang";
        if (name.StartsWith("footer", StringComparison.Ordinal)) return "Chân trang";
        if (name == "footnotes") return "Chú thích cuối trang";
        if (name == "endnotes") return "Chú thích cuối văn bản";
        if (name == "comments") return "Bình luận";
        if (name == "glossary") return "Văn bản mẫu";
        return partName;
    }

    public static string Location(RunIssue issue) =>
        $"{PartDisplay(issue.PartName)} · đoạn {issue.ParagraphIndex + 1}";

    public static string ExceptionUnit(string kind) => kind switch
    {
        "equation" => "công thức",
        "symbol-run" => "ký hiệu",
        "numbering-bullet" => "ký hiệu đầu dòng",
        _ => "mục",
    };

    public static string ExceptionLine(ExceptionSummary summary) =>
        string.Create(
            CultureInfo.InvariantCulture,
            $"{summary.Count} {ExceptionUnit(summary.Kind)} ({summary.FontName})");

    public static string JoinExceptions(IEnumerable<ExceptionSummary> exceptions) =>
        string.Join(", ", exceptions.Select(ExceptionLine));
}
