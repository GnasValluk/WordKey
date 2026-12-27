using System.Xml.Linq;
using WordKey.Engine.Codecs;
using WordKey.Engine.Detection;
using WordKey.Engine.Intake;
using WordKey.Engine.Legacy;
using WordKey.Engine.Models;
using WordKey.Engine.Ooxml;
using WordKey.Engine.Verification;

namespace WordKey.Engine;

/// <summary>
/// Public façade of the WordKey engine. The engine never overwrites the source file:
/// output is written to a temp file next to the source, verified, then published as
/// <c>ten_Unicode.docx</c> (collisions become <c>ten_Unicode (2).docx</c>, …).
/// Clean documents are reported as unchanged and no copy is written.
/// Legacy Word 97–2003 <c>.doc</c> files are converted to a temporary <c>.docx</c> through an
/// <see cref="ILegacyDocConverter"/> (Microsoft Word by default), processed identically and
/// published as <c>ten_Unicode.docx</c> next to the original <c>.doc</c>.
/// </summary>
public sealed class WordKeyEngine : IWordKeyEngine
{
    private readonly ILegacyDocConverter _legacyDocConverter;

    public WordKeyEngine()
        : this(new WordComDocConverter())
    {
    }

    public WordKeyEngine(ILegacyDocConverter? legacyDocConverter)
    {
        _legacyDocConverter = legacyDocConverter ?? new WordComDocConverter();
    }

    public Task<DocumentAnalysis> AnalyzeAsync(string path, FixOptions? options = null, CancellationToken cancellationToken = default)
    {
        options ??= new FixOptions();
        ValidateOptions(options);
        return Task.Run(() => AnalyzeCore(path, options, cancellationToken), cancellationToken);
    }

    public Task<FixResult> FixAsync(string path, FixOptions? options = null, CancellationToken cancellationToken = default)
    {
        options ??= new FixOptions();
        ValidateOptions(options);
        return Task.Run(() => FixCore(path, options, cancellationToken), cancellationToken);
    }

    private DocumentAnalysis AnalyzeCore(string path, FixOptions options, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var source = DocxSource.Open(path, _legacyDocConverter, cancellationToken);
        var package = OpenPackage(source);
        var fullPath = source.OriginalPath;
        var workspace = DocxWorkspace.Load(package, fullPath);

        var exceptions = options.OverrideExceptions
            ? new List<ExceptionSummary>()
            : ExceptionCollector.Collect(workspace);
        var issues = DetectIssues(workspace, cancellationToken);
        var stats = workspace.NormalizeFonts(options.Preset.TargetFont, options.OverrideExceptions, cancellationToken);

        var needsFix = issues.Any(i => i.IsAutoFixable) || stats.DeclarationsChanged > 0;
        var requiresReview = issues.Any(i => i.NeedsReview);
        var affectedParagraphs = issues.Select(i => (i.PartName, i.ParagraphIndex)).Distinct().Count();

        return new DocumentAnalysis(
            fullPath,
            needsFix,
            requiresReview,
            issues,
            exceptions,
            stats.SourceFonts,
            affectedParagraphs,
            stats.DeclarationsChanged,
            source.ConvertedFromDoc);
    }

    private FixResult FixCore(string path, FixOptions options, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var source = DocxSource.Open(path, _legacyDocConverter, cancellationToken);
        var package = OpenPackage(source);
        var fullPath = source.OriginalPath;
        var workspace = DocxWorkspace.Load(package, fullPath);
        var targetFont = options.Preset.TargetFont;

        var exceptions = options.OverrideExceptions
            ? new List<ExceptionSummary>()
            : ExceptionCollector.Collect(workspace);

        var selections = new Dictionary<string, CodecSelection>(StringComparer.Ordinal);
        foreach (var selection in options.Selections)
        {
            selections[selection.Key] = selection;
        }

        // Runs the user explicitly decided on (keep original or pick a codec) are never
        // flagged by verification, even if the detector would still consider them odd.
        var skippedKeys = new HashSet<string>(selections.Keys, StringComparer.Ordinal);
        var warnings = new List<string>();
        if (source.ConvertedFromDoc)
        {
            warnings.Add($"Tệp .doc đã được chuyển sang .docx bằng {_legacyDocConverter.DisplayName}.");
        }
        var runsFixed = 0;
        var runsLeftForReview = 0;

        // 1. Text fixes run before font normalization so legacy-font hints come from the source.
        foreach (var part in workspace.StoryParts)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var document = workspace.Xml[part];
            var partDirty = false;

            foreach (var paragraph in StoryWalker.Enumerate(part, document))
            {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var run in paragraph.Runs)
                {
                    if (!run.HasText || run.IsDeleted) continue;

                    var font = workspace.FontContext.ResolveRunFont(run.Run);
                    if (IsSymbolRun(run, font)) continue;

                    var hint = FontFacts.ClassifyHint(font);
                    var detection = TextIssueDetector.Detect(run.Text, hint);
                    selections.TryGetValue(run.Key, out var selection);

                    IssueKind codec;
                    if (selection is not null)
                    {
                        if (selection.KeepOriginal)
                        {
                            skippedKeys.Add(run.Key);
                            continue;
                        }
                        codec = selection.Codec;
                    }
                    else if (detection.Kind == IssueKind.Ambiguous)
                    {
                        runsLeftForReview++;
                        skippedKeys.Add(run.Key);
                        continue;
                    }
                    else if (detection.Kind != IssueKind.None && detection.SuggestedText is not null)
                    {
                        codec = detection.Kind;
                    }
                    else
                    {
                        continue;
                    }

                    if (ApplyCodec(run.TextElements, codec))
                    {
                        runsFixed++;
                        partDirty = true;
                    }
                }
            }

            if (partDirty)
            {
                workspace.DirtyParts.Add(part);
            }
        }

        if (runsLeftForReview > 0)
        {
            warnings.Add($"Còn {runsLeftForReview} đoạn chưa chắc bảng mã nên nội dung được giữ nguyên, chỉ chuẩn hóa font.");
        }

        // 2. Font normalization across every processed part.
        var stats = workspace.NormalizeFonts(targetFont, options.OverrideExceptions, cancellationToken);

        if (workspace.DirtyParts.Count == 0)
        {
            // Clean file (or only runs left for review): no redundant copy (D-014).
            return new FixResult(fullPath, null, false, 0, stats.DeclarationsChanged, exceptions, warnings, runsLeftForReview, source.ConvertedFromDoc);
        }

        // 3. Serialize only dirty parts; untouched entries stay byte-identical.
        var replacements = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (var part in workspace.DirtyParts)
        {
            replacements[part] = XmlUtil.Serialize(workspace.Xml[part]);
        }

        // 4. Write to a temp file in the target folder, verify it, then publish atomically.
        var folder = Path.GetDirectoryName(fullPath)
            ?? throw new WordKeyException(WordKeyErrorCode.IoError, "Không xác định được thư mục lưu tệp.", fullPath);
        var tempPath = Path.Combine(folder, $"~wordkey-{Guid.NewGuid():N}.tmp");
        try
        {
            try
            {
                using (var stream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    package.Write(stream, replacements);
                    stream.Flush(flushToDisk: true);
                }
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new WordKeyException(WordKeyErrorCode.AccessDenied, "Không ghi được vào thư mục.", fullPath, ex);
            }
            catch (IOException ex)
            {
                throw new WordKeyException(WordKeyErrorCode.IoError, "Không ghi được vào thư mục.", fullPath, ex);
            }

            var report = OutputVerifier.Verify(
                tempPath,
                source.DocxPath,
                package,
                replacements,
                targetFont,
                options.OverrideExceptions,
                skippedKeys);
            if (!report.Ok)
            {
                var exception = new WordKeyException(
                    WordKeyErrorCode.VerificationFailed,
                    "Không thể xác minh kết quả nên chưa lưu tệp.",
                    fullPath);
                exception.Data["VerificationErrors"] = report.Errors;
                throw exception;
            }

            var published = Publish(tempPath, fullPath, options.OutputSuffix);
            tempPath = null; // moved successfully
            return new FixResult(
                fullPath,
                published,
                true,
                runsFixed,
                stats.DeclarationsChanged,
                exceptions,
                warnings,
                runsLeftForReview,
                source.ConvertedFromDoc);
        }
        finally
        {
            if (tempPath is not null)
            {
                try
                {
                    if (File.Exists(tempPath)) File.Delete(tempPath);
                }
                catch (IOException)
                {
                    // Best-effort cleanup of the temp file.
                }
                catch (UnauthorizedAccessException)
                {
                    // Best-effort cleanup of the temp file.
                }
            }
        }
    }

    /// <summary>
    /// Opens the .docx package for a resolved source. Intake errors for a converted .doc are
    /// reported against the original .doc path, never the internal temporary .docx path.
    /// </summary>
    private static DocxPackage OpenPackage(DocxSource source)
    {
        try
        {
            return DocumentIntake.Open(source.DocxPath);
        }
        catch (WordKeyException ex) when (
            source.ConvertedFromDoc &&
            !string.Equals(ex.FilePath, source.OriginalPath, StringComparison.OrdinalIgnoreCase))
        {
            throw new WordKeyException(ex.Code, ex.Message, source.OriginalPath, ex);
        }
    }

    private static List<RunIssue> DetectIssues(DocxWorkspace workspace, CancellationToken cancellationToken)
    {
        var issues = new List<RunIssue>();
        foreach (var part in workspace.StoryParts)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var document = workspace.Xml[part];
            foreach (var paragraph in StoryWalker.Enumerate(part, document))
            {
                foreach (var run in paragraph.Runs)
                {
                    if (!run.HasText || run.IsDeleted) continue;

                    var font = workspace.FontContext.ResolveRunFont(run.Run);
                    if (IsSymbolRun(run, font)) continue;

                    var hint = FontFacts.ClassifyHint(font);
                    var detection = TextIssueDetector.Detect(run.Text, hint);
                    if (detection.Kind == IssueKind.None) continue;

                    issues.Add(new RunIssue(
                        part,
                        run.ParagraphIndex,
                        run.RunIndex,
                        detection.Kind,
                        font ?? string.Empty,
                        detection.Confidence,
                        run.Text,
                        detection.SuggestedText,
                        detection.Alternatives));
                }
            }
        }
        return issues;
    }

    private static bool IsSymbolRun(StoryRun run, string? effectiveFont)
    {
        if (FontFacts.IsSymbolFont(effectiveFont)) return true;
        var rFonts = run.Run.Element(Ns.W + "rPr")?.Element(Ns.W + "rFonts");
        return FontFacts.HasSymbolSlot(rFonts) || StoryWalker.HasSymbolGlyph(run.Run);
    }

    private static bool ApplyCodec(IReadOnlyList<XElement> textElements, IssueKind codec)
    {
        var changed = false;
        foreach (var element in textElements)
        {
            var original = element.Value;
            var updated = Transform(original, codec);
            if (string.Equals(original, updated, StringComparison.Ordinal)) continue;
            XmlUtil.SetText(element, updated);
            changed = true;
        }
        return changed;
    }

    /// <summary>
    /// Applies a concrete codec to raw run text. Used for previews in the UI
    /// (manual codec selection); returns the text unchanged for None/Ambiguous.
    /// </summary>
    public static string PreviewCodec(string text, IssueKind codec) => Transform(text, codec);

    private static string Transform(string text, IssueKind codec) => codec switch
    {
        IssueKind.Tcvn3 => VietnameseCodecs.Decode(text, LegacyCodec.Tcvn3),
        IssueKind.VnTimeH => VietnameseCodecs.DecodeVnTimeH(text),
        IssueKind.Vni => VietnameseCodecs.Decode(text, LegacyCodec.Vni),
        IssueKind.Viscii => VietnameseCodecs.Decode(text, LegacyCodec.Viscii),
        IssueKind.Viqr => VietnameseCodecs.Decode(text, LegacyCodec.Viqr),
        IssueKind.Nfd => VietnameseCodecs.NormalizeNfc(text),
        IssueKind.MojibakeCp1252 => VietnameseCodecs.TryUndoMojibakeCp1252(text, out var decoded) ? decoded : text,
        IssueKind.MojibakeCp1258 => VietnameseCodecs.TryUndoMojibakeCp1258(text, out var decoded8) ? decoded8 : text,
        _ => text,
    };

    private static string Publish(string tempPath, string sourcePath, string suffix)
    {
        var folder = Path.GetDirectoryName(sourcePath)!;
        var stem = Path.GetFileNameWithoutExtension(sourcePath);
        var baseName = stem + (string.IsNullOrWhiteSpace(suffix) ? string.Empty : suffix);

        for (var n = 1; n <= 9999; n++)
        {
            var candidate = Path.Combine(folder, n == 1 ? baseName + ".docx" : $"{baseName} ({n}).docx");
            if (string.Equals(candidate, sourcePath, StringComparison.OrdinalIgnoreCase)) continue;
            if (File.Exists(candidate)) continue;

            try
            {
                File.Move(tempPath, candidate, overwrite: false);
                return candidate;
            }
            catch (IOException) when (File.Exists(candidate))
            {
                // Lost a name race: try the next suffix.
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new WordKeyException(WordKeyErrorCode.AccessDenied, "Không ghi được vào thư mục.", sourcePath, ex);
            }
            catch (IOException ex)
            {
                throw new WordKeyException(WordKeyErrorCode.IoError, "Không ghi được tệp kết quả.", sourcePath, ex);
            }
        }

        throw new WordKeyException(WordKeyErrorCode.IoError, "Không tìm được tên tệp kết quả phù hợp.", sourcePath);
    }

    /// <summary>
    /// Resolves the input path to a readable <c>.docx</c>: plain <c>.docx</c> paths are used as-is,
    /// <c>.doc</c> paths are validated and converted into a private temp folder that is deleted on dispose.
    /// </summary>
    private sealed class DocxSource : IDisposable
    {
        private string? _tempDirectory;

        private DocxSource(string originalPath, string docxPath, bool convertedFromDoc, string? tempDirectory)
        {
            OriginalPath = originalPath;
            DocxPath = docxPath;
            ConvertedFromDoc = convertedFromDoc;
            _tempDirectory = tempDirectory;
        }

        public string OriginalPath { get; }

        public string DocxPath { get; }

        public bool ConvertedFromDoc { get; }

        public static DocxSource Open(string path, ILegacyDocConverter converter, CancellationToken cancellationToken)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                throw new WordKeyException(WordKeyErrorCode.FileNotFound, "Không tìm thấy tệp.");
            }

            string fullPath;
            try
            {
                fullPath = Path.GetFullPath(path);
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
            {
                throw new WordKeyException(WordKeyErrorCode.FileNotFound, "Đường dẫn tệp không hợp lệ.", path, ex);
            }

            if (!Path.GetExtension(fullPath).Equals(".doc", StringComparison.OrdinalIgnoreCase))
            {
                return new DocxSource(fullPath, fullPath, false, null);
            }

            LegacyDocProbe.Validate(fullPath);
            cancellationToken.ThrowIfCancellationRequested();

            if (!converter.IsAvailable)
            {
                throw new WordKeyException(
                    WordKeyErrorCode.ConverterUnavailable,
                    "Cần Microsoft Word để chuyển tệp .doc sang .docx. Hoặc mở tệp bằng Word và lưu thành .docx.",
                    fullPath);
            }

            var tempDirectory = Path.Combine(Path.GetTempPath(), "WordKey", "convert", Guid.NewGuid().ToString("N"));
            var convertedPath = Path.Combine(tempDirectory, "converted.docx");
            try
            {
                Directory.CreateDirectory(tempDirectory);
                converter.ConvertToDocx(fullPath, convertedPath, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                if (!File.Exists(convertedPath) || new FileInfo(convertedPath).Length == 0)
                {
                    throw new InvalidOperationException("The converter did not produce a .docx file.");
                }
                return new DocxSource(fullPath, convertedPath, true, tempDirectory);
            }
            catch (OperationCanceledException)
            {
                TryDeleteDirectory(tempDirectory);
                throw;
            }
            catch (WordKeyException)
            {
                TryDeleteDirectory(tempDirectory);
                throw;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                TryDeleteDirectory(tempDirectory);
                throw new WordKeyException(
                    WordKeyErrorCode.ConversionFailed,
                    "Không chuyển được tệp .doc sang .docx. Hãy mở tệp bằng Word và lưu thành .docx.",
                    fullPath,
                    ex);
            }
        }

        public void Dispose()
        {
            if (_tempDirectory is { } dir)
            {
                _tempDirectory = null;
                TryDeleteDirectory(dir);
            }
        }

        private static void TryDeleteDirectory(string directory)
        {
            try
            {
                if (Directory.Exists(directory)) Directory.Delete(directory, recursive: true);
            }
            catch (IOException)
            {
                // Best-effort cleanup of the temp conversion folder.
            }
            catch (UnauthorizedAccessException)
            {
                // Best-effort cleanup of the temp conversion folder.
            }
        }
    }

    private static void ValidateOptions(FixOptions options)
    {
        if (string.IsNullOrWhiteSpace(options.Preset.TargetFont))
        {
            throw new ArgumentException("Preset.TargetFont must not be empty.", nameof(options));
        }
        foreach (var selection in options.Selections)
        {
            if (selection.KeepOriginal) continue;
            if (selection.Codec is IssueKind.None or IssueKind.Ambiguous)
            {
                throw new ArgumentException($"Selection for {selection.Key} has no concrete codec.", nameof(options));
            }
        }
    }
}
