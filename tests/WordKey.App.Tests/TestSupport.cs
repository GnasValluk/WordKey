using System.Diagnostics;
using System.IO.Compression;
using System.Xml.Linq;
using WordKey.App.Services;
using WordKey.App.ViewModels;
using WordKey.Engine;
using WordKey.Engine.Models;

namespace WordKey.App.Tests;

internal static class Repo
{
    public static string Root { get; } = FindRoot();

    public static string FixturePath(string id) =>
        Path.Combine(Root, "fixtures", "source", id + ".docx");

    public static string LegacyDocFixturePath(string id) =>
        Path.Combine(Root, "fixtures", "legacy-doc", id + ".doc");

    private static string FindRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "fixtures", "manifest.json"))) return dir.FullName;
            dir = dir.Parent;
        }

        throw new InvalidOperationException("Could not locate the repository root (fixtures/manifest.json).");
    }
}

/// <summary>Per-test temp folder with fixture copies.</summary>
internal sealed class TempWorkspace : IDisposable
{
    public TempWorkspace()
    {
        Directory = Path.Combine(Path.GetTempPath(), "wordkey-app-tests", Guid.NewGuid().ToString("N"));
        System.IO.Directory.CreateDirectory(Directory);
    }

    public string Directory { get; }

    public string CopyFixture(string id, string? fileName = null)
    {
        var target = Path.Combine(Directory, fileName ?? id + ".docx");
        File.Copy(Repo.FixturePath(id), target);
        return target;
    }

    public string PathFor(string name) => Path.Combine(Directory, name);

    public string[] FileNames() =>
        System.IO.Directory.GetFiles(Directory).Select(Path.GetFileName).OrderBy(n => n, StringComparer.Ordinal).ToArray()!;

    public void Dispose()
    {
        try
        {
            if (System.IO.Directory.Exists(Directory)) System.IO.Directory.Delete(Directory, recursive: true);
        }
        catch (IOException)
        {
            // Best-effort cleanup.
        }
        catch (UnauthorizedAccessException)
        {
            // Best-effort cleanup.
        }
    }
}

internal sealed class FakeShellService : IShellService
{
    public IReadOnlyList<string> PickResult { get; set; } = Array.Empty<string>();

    public List<string> OpenedFiles { get; } = new();

    public List<string> OpenedFolders { get; } = new();

    public int PickCount { get; private set; }

    public int ExitCount { get; private set; }

    public Task<IReadOnlyList<string>> PickFilesAsync()
    {
        PickCount++;
        return Task.FromResult(PickResult);
    }

    public void OpenFile(string path) => OpenedFiles.Add(path);

    public void OpenFolder(string path) => OpenedFolders.Add(path);

    public void Exit() => ExitCount++;
}

/// <summary>Engine wrapper: real engine by default, with optional hooks and call recording.</summary>
internal sealed class FakeEngine : IWordKeyEngine
{
    private readonly IWordKeyEngine _inner;

    public FakeEngine(IWordKeyEngine? inner = null)
    {
        _inner = inner ?? new WordKeyEngine();
    }

    /// <summary>Optional legacy .doc converter for tests that exercise .doc files without Microsoft Word.</summary>
    public FakeLegacyConverter? LegacyConverter { get; private set; }

    public static FakeEngine WithLegacyConverter(FakeLegacyConverter converter) =>
        new(new WordKeyEngine(converter)) { LegacyConverter = converter };

    public Func<string, FixOptions?, CancellationToken, Task<DocumentAnalysis>>? AnalyzeHandler { get; set; }

    public Func<string, FixOptions?, CancellationToken, Task<FixResult>>? FixHandler { get; set; }

    public List<(string Path, bool OverrideExceptions)> AnalyzeCalls { get; } = new();

    public List<(string Path, FixOptions Options)> FixCalls { get; } = new();

    public Task<DocumentAnalysis> AnalyzeAsync(string path, FixOptions? options = null, CancellationToken cancellationToken = default)
    {
        lock (AnalyzeCalls) AnalyzeCalls.Add((path, options?.OverrideExceptions == true));
        var handler = AnalyzeHandler;
        return handler is not null ? handler(path, options, cancellationToken) : _inner.AnalyzeAsync(path, options, cancellationToken);
    }

    public Task<FixResult> FixAsync(string path, FixOptions? options = null, CancellationToken cancellationToken = default)
    {
        lock (FixCalls) FixCalls.Add((path, options ?? new FixOptions()));
        var handler = FixHandler;
        return handler is not null ? handler(path, options, cancellationToken) : _inner.FixAsync(path, options, cancellationToken);
    }

    public Task<DocumentAnalysis> AnalyzeRealAsync(string path, FixOptions? options = null) => _inner.AnalyzeAsync(path, options);

    public Task<FixResult> FixRealAsync(string path, FixOptions? options = null, CancellationToken cancellationToken = default) =>
        _inner.FixAsync(path, options, cancellationToken);
}

/// <summary>Fake .doc → .docx converter: copies a fixture .docx to the requested output path.</summary>
internal sealed class FakeLegacyConverter : WordKey.Engine.Legacy.ILegacyDocConverter
{
    public bool IsAvailable { get; set; } = true;

    public string DisplayName => "Bộ chuyển thử";

    public string? SourceDocxPath { get; set; }

    public Action<string, string>? OnConvert { get; set; }

    public int Calls { get; private set; }

    public void ConvertToDocx(string sourceDocPath, string outputDocxPath, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        Calls++;
        if (OnConvert is not null)
        {
            OnConvert(sourceDocPath, outputDocxPath);
            return;
        }

        if (SourceDocxPath is null) throw new InvalidOperationException("SourceDocxPath was not configured.");
        File.Copy(SourceDocxPath, outputDocxPath);
    }
}

internal static class TestDocx
{
    public const string AmbiguousSurface = "B¸o c¸o tæng kÕt c«ng t¸c chuyÓn ®æi sè n¨m 2026";

    public const string AmbiguousDecoded = "Báo cáo tổng kết công tác chuyển đổi số năm 2026";

    /// <summary>Clean fixture 13 with the first paragraph replaced by a legacy surface in Times New Roman (no font hint → Ambiguous).</summary>
    public static string CreateAmbiguousDocx(TempWorkspace ws, string fileName = "ambiguous.docx")
    {
        var target = ws.PathFor(fileName);
        var template = Repo.FixturePath("13_already_clean");
        using var source = ZipFile.OpenRead(template);
        using var dest = ZipFile.Open(target, ZipArchiveMode.Create);
        foreach (var entry in source.Entries)
        {
            var newEntry = dest.CreateEntry(entry.FullName);
            using var input = entry.Open();
            using var buffer = new MemoryStream();
            input.CopyTo(buffer);
            var bytes = buffer.ToArray();
            if (entry.FullName == "word/document.xml") bytes = ReplaceFirstText(bytes, AmbiguousSurface);
            using var output = newEntry.Open();
            output.Write(bytes, 0, bytes.Length);
        }

        return target;
    }

    public static byte[] ReplaceFirstText(byte[] xml, string text)
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        using var input = new MemoryStream(xml);
        var doc = XDocument.Load(input, LoadOptions.PreserveWhitespace);
        doc.Descendants(w + "t").First().Value = text;
        using var output = new MemoryStream();
        doc.Save(output, SaveOptions.DisableFormatting);
        return output.ToArray();
    }

    public static string ReadEntry(string docxPath, string entryName)
    {
        using var archive = ZipFile.OpenRead(docxPath);
        var entry = archive.GetEntry(entryName) ?? throw new InvalidOperationException("Missing zip entry: " + entryName);
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }
}

internal static class TestHelpers
{
    public static (MainViewModel Vm, FakeShellService Shell, FakeEngine Engine) CreateViewModel(FakeEngine? engine = null)
    {
        var shell = new FakeShellService();
        engine ??= new FakeEngine();
        return (new MainViewModel(engine, shell), shell, engine);
    }

    public static async Task WaitUntilAsync(Func<bool> condition, int timeoutMs = 8000)
    {
        var sw = Stopwatch.StartNew();
        while (!condition())
        {
            if (sw.ElapsedMilliseconds > timeoutMs) throw new TimeoutException("Condition was not met in time.");
            await Task.Delay(15);
        }
    }
}
