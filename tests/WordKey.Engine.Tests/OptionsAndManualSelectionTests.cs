using System.Xml.Linq;
using WordKey.Engine.Models;
using WordKey.Engine.Verification;

namespace WordKey.Engine.Tests;

public class OptionsAndManualSelectionTests
{
    [Fact]
    public async Task OverrideExceptions_Normalizes_Math_Symbols_And_Bullets()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("10_equations_symbols");
        var engine = new WordKeyEngine();
        var options = new FixOptions { OverrideExceptions = true };

        var analysis = await engine.AnalyzeAsync(source, options);
        Assert.Empty(analysis.Exceptions);
        Assert.True(analysis.NeedsFix);

        var result = await engine.FixAsync(source, options);
        Assert.True(result.Changed);
        Assert.Empty(result.ExceptionsPreserved);
        Assert.NotNull(result.OutputPath);

        var audit = FontAuditor.AuditDocx(result.OutputPath!, "Times New Roman", overrideExceptions: true);
        Assert.True(audit.Ok, string.Join(" | ", audit.Errors));
        Assert.Empty(audit.NonTargetFonts);
        Assert.Empty(audit.ExceptionFonts);

        var parts = TestDocx.ReadParts(result.OutputPath!);
        var document = TestDocx.Parse(parts["word/document.xml"]);
        var mathRfonts = document.Descendants(TestDocx.W + "rFonts")
            .Where(r => r.Ancestors().Any(a => a.Name == TestDocx.M + "oMath" || a.Name == TestDocx.M + "oMathPara"))
            .ToList();
        Assert.NotEmpty(mathRfonts);
        foreach (var rFonts in mathRfonts)
        {
            foreach (var slot in new[] { "ascii", "hAnsi", "eastAsia", "cs" })
            {
                Assert.Equal("Times New Roman", (string?)rFonts.Attribute(TestDocx.W + slot));
            }
            Assert.DoesNotContain(rFonts.Attributes(), a => a.Name.LocalName.EndsWith("Theme", StringComparison.OrdinalIgnoreCase) || a.Name.LocalName == "cstheme");
        }

        // w:sym declarations themselves are never altered.
        var syms = document.Descendants(TestDocx.W + "sym").ToList();
        Assert.NotEmpty(syms);
        Assert.All(syms, s => Assert.True(((string?)s.Attribute(TestDocx.W + "font")) is "Symbol" or "Wingdings"));

        // Symbol bullet levels in numbering.xml are rewritten under the opt-in override.
        var numbering = TestDocx.Parse(parts["word/numbering.xml"]);
        var levelFonts = numbering.Descendants(TestDocx.W + "lvl")
            .Select(l => l.Element(TestDocx.W + "rPr")?.Element(TestDocx.W + "rFonts"))
            .Where(r => r is not null)
            .ToList();
        Assert.NotEmpty(levelFonts);
        foreach (var rFonts in levelFonts)
        {
            Assert.Equal("Times New Roman", (string?)rFonts!.Attribute(TestDocx.W + "ascii"));
            Assert.Equal("Times New Roman", (string?)rFonts.Attribute(TestDocx.W + "hAnsi"));
        }

        // Second pass with the same override options is clean.
        var again = await engine.AnalyzeAsync(result.OutputPath!, options);
        Assert.True(again.IsClean);
        Assert.Equal(0, again.FontDeclarationsToChange);
        var fixAgain = await engine.FixAsync(result.OutputPath!, options);
        Assert.False(fixAgain.Changed);
        Assert.Null(fixAgain.OutputPath);
    }

    [Fact]
    public async Task KeepOriginal_Selection_Leaves_That_Run_Unchanged()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("03_viqr_plain");
        var engine = new WordKeyEngine();

        var analysis = await engine.AnalyzeAsync(source);
        var issue = analysis.Issues.First(i => i.OriginalText == "Tie^'ng Vie^.t");
        Assert.Equal("word/document.xml#0#0", issue.Key);

        var options = new FixOptions
        {
            Selections = new[]
            {
                new CodecSelection(issue.PartName, issue.ParagraphIndex, issue.RunIndex, IssueKind.None, KeepOriginal: true),
            },
        };
        var result = await engine.FixAsync(source, options);
        Assert.True(result.Changed);
        Assert.NotNull(result.OutputPath);
        Assert.Equal(3, result.RunsFixed);
        Assert.Equal(0, result.RunsLeftForReview);

        var parts = TestDocx.ReadParts(result.OutputPath!);
        var text = TestDocx.ExtractedText(parts);
        Assert.Contains("Tie^'ng Vie^.t", text); // kept exactly as requested
        Assert.Contains("Cộng hòa xã hội chủ nghĩa Việt Nam", text);
        Assert.Contains("Chào mừng bạn đến với tài liệu WordKey.", text);
        Assert.Contains("Số điện thoại: 024 3826 1234", text);
    }

    [Fact]
    public async Task Explicit_Codec_Selection_Overrides_Automatic_Choice()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("03_viqr_plain");
        var engine = new WordKeyEngine();
        var analysis = await engine.AnalyzeAsync(source);
        var issue = analysis.Issues.First(i => i.OriginalText == "Tie^'ng Vie^.t");

        // ASCII VIQR text is unchanged by TCVN3 decoding, so picking TCVN3 for this run
        // effectively leaves it as-is while the other runs are fixed automatically.
        var options = new FixOptions
        {
            Selections = new[]
            {
                new CodecSelection(issue.PartName, issue.ParagraphIndex, issue.RunIndex, IssueKind.Tcvn3),
            },
        };
        var result = await engine.FixAsync(source, options);
        Assert.True(result.Changed);
        Assert.Equal(3, result.RunsFixed);
        var text = TestDocx.ExtractedText(TestDocx.ReadParts(result.OutputPath!));
        Assert.Contains("Tie^'ng Vie^.t", text);
        Assert.Contains("Chào mừng bạn đến với tài liệu WordKey.", text);
    }

    [Theory]
    [InlineData(IssueKind.None)]
    [InlineData(IssueKind.Ambiguous)]
    public async Task ValidateOptions_Rejects_Selection_Without_Concrete_Codec(IssueKind codec)
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("03_viqr_plain");
        var engine = new WordKeyEngine();
        var options = new FixOptions
        {
            Selections = new[] { new CodecSelection("word/document.xml", 0, 0, codec) },
        };
        await Assert.ThrowsAsync<ArgumentException>(() => engine.FixAsync(source, options));
        await Assert.ThrowsAsync<ArgumentException>(() => engine.AnalyzeAsync(source, options));
    }

    [Fact]
    public async Task Custom_OutputSuffix_Is_Applied()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("02_vni_times");
        var engine = new WordKeyEngine();
        var result = await engine.FixAsync(source, new FixOptions { OutputSuffix = "_Fixed" });
        Assert.True(result.Changed);
        Assert.Equal(Path.Combine(ws.Directory, "02_vni_times_Fixed.docx"), result.OutputPath);
        Assert.True(File.Exists(result.OutputPath));
        Assert.True(File.Exists(source));
    }

    [Fact]
    public async Task Output_Name_Collision_Uses_Next_Number()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("02_vni_times");
        var sourceBytes = File.ReadAllBytes(source);
        var engine = new WordKeyEngine();

        var first = await engine.FixAsync(source);
        var second = await engine.FixAsync(source);
        var third = await engine.FixAsync(source);

        Assert.Equal(Path.Combine(ws.Directory, "02_vni_times_Unicode.docx"), first.OutputPath);
        Assert.Equal(Path.Combine(ws.Directory, "02_vni_times_Unicode (2).docx"), second.OutputPath);
        Assert.Equal(Path.Combine(ws.Directory, "02_vni_times_Unicode (3).docx"), third.OutputPath);
        Assert.True(File.Exists(first.OutputPath));
        Assert.True(File.Exists(second.OutputPath));
        Assert.True(File.Exists(third.OutputPath));
        Assert.Equal(sourceBytes, File.ReadAllBytes(source));
        Assert.Equal(
            new[]
            {
                "02_vni_times.docx",
                "02_vni_times_Unicode (2).docx",
                "02_vni_times_Unicode (3).docx",
                "02_vni_times_Unicode.docx",
            },
            ws.FileNames());
    }

    [Fact]
    public async Task Selection_Key_Format_Matches_RunIssue_Key()
    {
        using var ws = new TempWorkspace();
        var source = ws.CopyFixture("07_mixed_codecs");
        var engine = new WordKeyEngine();
        var analysis = await engine.AnalyzeAsync(source);
        Assert.Equal(7, analysis.Issues.Count);
        foreach (var issue in analysis.Issues)
        {
            Assert.Matches(@"^word/[^#]+#\d+#\d+$", issue.Key);
            var selection = new CodecSelection(issue.PartName, issue.ParagraphIndex, issue.RunIndex, IssueKind.Nfd);
            Assert.Equal(issue.Key, selection.Key);
        }
        // Mixed-codec document spans three paragraphs and multiple codec kinds.
        Assert.True(analysis.AffectedParagraphCount >= 3);
        Assert.Contains(analysis.Issues, i => i.Kind == IssueKind.Tcvn3);
        Assert.Contains(analysis.Issues, i => i.Kind == IssueKind.Vni);
        Assert.Contains(analysis.Issues, i => i.Kind == IssueKind.Viscii);
        Assert.Contains(analysis.Issues, i => i.Kind == IssueKind.Viqr);
        Assert.Contains(analysis.Issues, i => i.Kind == IssueKind.MojibakeCp1252);
        Assert.Contains(analysis.Issues, i => i.Kind == IssueKind.Nfd);
        Assert.All(analysis.Issues, i => Assert.True(i.Confidence >= 0.85));
    }
}
