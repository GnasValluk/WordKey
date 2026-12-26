using WordKey.Engine.Models;
using WordKey.Engine.Verification;

namespace WordKey.Engine.Tests;

public class GoldenFixtureTests
{
    public static IEnumerable<object[]> Fixtures => Manifest.FixtureIds;

    private static readonly Dictionary<string, int> ExpectedRunsFixed = new()
    {
        ["01_tcvn3_vntime"] = 6,
        ["02_vni_times"] = 5,
        ["03_viqr_plain"] = 4,
        ["04_viscii_legacy"] = 3,
        ["05_unicode_nfd"] = 6,
        ["06_mojibake_utf8_cp1252"] = 6,
        ["07_mixed_codecs"] = 7,
        ["08_theme_styles"] = 0,
        ["09_story_parts"] = 0,
        ["10_equations_symbols"] = 0,
        ["11_tables_tracked_fields"] = 0,
        ["12_english_in_legacy_fonts"] = 0,
        ["13_already_clean"] = 0,
    };

    private static readonly ExceptionSummary[] Fixture10Exceptions =
    {
        new("equation", "Cambria Math", 1),
        new("symbol-run", "Symbol", 1),
        new("symbol-run", "Wingdings", 2),
        new("numbering-bullet", "Symbol", 1),
        new("numbering-bullet", "Wingdings", 1),
    };

    private static readonly Dictionary<string, int> Fixture10GoldenExceptionFonts = new()
    {
        ["Cambria Math"] = 48,
        ["Wingdings"] = 6,
        ["Symbol"] = 2,
    };

    [Theory]
    [MemberData(nameof(Fixtures))]
    public async Task Fix_Output_Matches_Golden_Fixture(string id)
    {
        var fixture = Manifest.Get(id);
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture(fixture);
        var originalBytes = File.ReadAllBytes(source);
        var sourceSha = TestDocx.Sha256(source);
        var engine = new WordKeyEngine();

        var analysis = await engine.AnalyzeAsync(source);
        Assert.Equal(originalBytes, File.ReadAllBytes(source));

        if (id == "13_already_clean")
        {
            Assert.True(analysis.IsClean);
            Assert.False(analysis.NeedsFix);
            Assert.False(analysis.RequiresReview);
            Assert.Empty(analysis.Issues);
            Assert.Empty(analysis.Exceptions);
            Assert.Equal(0, analysis.FontDeclarationsToChange);

            // D-014: a clean document produces no copy at all.
            var cleanResult = await engine.FixAsync(source);
            Assert.False(cleanResult.Changed);
            Assert.Null(cleanResult.OutputPath);
            Assert.Equal(0, cleanResult.RunsFixed);
            Assert.Equal(0, cleanResult.FontDeclarationsChanged);
            Assert.Equal(new[] { Path.GetFileName(source) }, ws.FileNames());
            Assert.Equal(originalBytes, File.ReadAllBytes(source));
            return;
        }

        // Analysis must predict exactly what the fix does (same planning code).
        Assert.True(analysis.NeedsFix);
        Assert.False(analysis.RequiresReview);
        Assert.False(analysis.IsClean);
        Assert.Equal(0, analysis.RunsNeedingReview);
        Assert.Equal(ExpectedRunsFixed[id], analysis.RunsToFix);
        Assert.Equal(ExpectedRunsFixed[id], analysis.Issues.Count);

        var expectedExceptions = id == "10_equations_symbols"
            ? Fixture10Exceptions
            : Array.Empty<ExceptionSummary>();
        Assert.Equal(expectedExceptions, analysis.Exceptions);

        var result = await engine.FixAsync(source);
        Assert.True(result.Changed);
        Assert.NotNull(result.OutputPath);
        Assert.Equal(Path.Combine(ws.Directory, fixture.FileStem + "_Unicode.docx"), result.OutputPath);
        Assert.Equal(ExpectedRunsFixed[id], result.RunsFixed);
        Assert.Equal(analysis.FontDeclarationsToChange, result.FontDeclarationsChanged);
        Assert.Equal(analysis.Issues.Count, result.RunsFixed + result.RunsLeftForReview);
        Assert.Equal(expectedExceptions, result.ExceptionsPreserved);
        Assert.Empty(result.Warnings);
        Assert.Equal(0, result.RunsLeftForReview);

        // Source is never modified and no temp file is left behind.
        Assert.Equal(originalBytes, File.ReadAllBytes(source));
        Assert.Equal(sourceSha, TestDocx.Sha256(source));
        Assert.Equal(
            new[] { fixture.FileStem + "_Unicode.docx", Path.GetFileName(source) }.OrderBy(n => n, StringComparer.Ordinal),
            ws.FileNames());

        var outputPath = result.OutputPath!;
        var sourceParts = TestDocx.ReadParts(fixture.SourcePath);
        var goldenParts = TestDocx.ReadParts(fixture.ExpectedPath);
        var outputParts = TestDocx.ReadParts(outputPath);

        // ZIP entry set and order are unchanged.
        Assert.Equal(TestDocx.EntryOrder(fixture.SourcePath), TestDocx.EntryOrder(outputPath));

        // Text of every XML part equals the golden (story parts, headers, notes, comments, charts).
        var outputText = TestDocx.TextElements(outputParts);
        var goldenText = TestDocx.TextElements(goldenParts);
        Assert.Equal(goldenText.Keys.OrderBy(k => k, StringComparer.Ordinal), outputText.Keys.OrderBy(k => k, StringComparer.Ordinal));
        foreach (var part in goldenText.Keys)
        {
            Assert.Equal(goldenText[part], outputText[part]);
        }

        // Font declarations (rFonts, DrawingML typefaces) equal the golden in every processed part.
        var processedParts = sourceParts.Keys
            .Where(TestDocx.IsEngineProcessedPart)
            .OrderBy(k => k, StringComparer.Ordinal)
            .ToList();
        Assert.Equal(processedParts, goldenParts.Keys.Where(TestDocx.IsEngineProcessedPart).OrderBy(k => k, StringComparer.Ordinal).ToList());
        foreach (var part in processedParts)
        {
            Assert.Equal(TestDocx.FontSignatures(goldenParts[part]), TestDocx.FontSignatures(outputParts[part]));
        }

        // Parts the engine does not process are byte-identical to the source.
        foreach (var part in sourceParts.Keys.Where(p => !TestDocx.IsEngineProcessedPart(p)))
        {
            Assert.Equal(sourceParts[part], outputParts[part]);
        }
        foreach (var part in sourceParts.Keys.Where(TestDocx.IsProtectedPart))
        {
            Assert.Equal(sourceParts[part], outputParts[part]);
        }

        // Manifest expectations on the engine output.
        var outText = TestDocx.ExtractedText(outputParts);
        foreach (var expected in fixture.ExpectContains)
        {
            Assert.Contains(expected, outText);
        }
        foreach (var forbidden in fixture.ExpectNotContains)
        {
            Assert.DoesNotContain(forbidden, outText);
        }
        if (fixture.ExpectNfc)
        {
            foreach (var (part, chunks) in outputText)
            {
                var joined = string.Concat(chunks.Select(c => c.Text));
                Assert.True(joined.IsNormalized(System.Text.NormalizationForm.FormC), $"{part} is not NFC");
            }
        }

        // Fixture 12: ASCII-only English inside legacy fonts gets a font change only.
        if (id == "12_english_in_legacy_fonts")
        {
            Assert.Equal(TestDocx.TextElements(sourceParts), outputText);
            Assert.Equal(0, result.RunsFixed);
            Assert.True(result.FontDeclarationsChanged > 0);
        }

        // Font audit: Ok, no non-target fonts, only declared exception fonts remain.
        var audit = FontAuditor.AuditDocx(outputPath);
        Assert.True(audit.Ok, string.Join(" | ", audit.Errors));
        Assert.Empty(audit.NonTargetFonts);
        Assert.Empty(audit.ThemeAttributes);
        if (id == "10_equations_symbols")
        {
            Assert.Equal(Fixture10GoldenExceptionFonts, audit.ExceptionFonts);
            Assert.Equal(48, audit.ExceptionFonts["Cambria Math"]); // 12 math rFonts × 4 slots
        }
        else
        {
            Assert.Empty(audit.ExceptionFonts);
        }

        // Field instructions, bookmarks, tracked-change metadata, deleted text, w:sym and
        // structural counters are identical to the source for every story part.
        foreach (var part in sourceParts.Keys.Where(TestDocx.IsStoryPart))
        {
            var before = TestDocx.StructureSnapshot(sourceParts[part]);
            var after = TestDocx.StructureSnapshot(outputParts[part]);
            Assert.Equal(before.Keys.OrderBy(k => k, StringComparer.Ordinal), after.Keys.OrderBy(k => k, StringComparer.Ordinal));
            foreach (var key in before.Keys)
            {
                Assert.Equal(before[key], after[key]);
            }
        }

        // Second pass: the output is clean and fixing it again is a no-op.
        var analysisAgain = await engine.AnalyzeAsync(outputPath);
        Assert.True(analysisAgain.IsClean, $"second pass issues: {string.Join(", ", analysisAgain.Issues.Select(i => $"{i.Kind} '{i.OriginalText}'"))}");
        Assert.Equal(0, analysisAgain.FontDeclarationsToChange);
        var fixAgain = await engine.FixAsync(outputPath);
        Assert.False(fixAgain.Changed);
        Assert.Null(fixAgain.OutputPath);
        Assert.Equal(0, fixAgain.RunsFixed);
        Assert.Equal(0, fixAgain.FontDeclarationsChanged);
        Assert.Equal(2, ws.FileNames().Length);
    }
}
