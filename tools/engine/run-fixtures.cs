#:project ../../src/WordKey.Engine/WordKey.Engine.csproj
// Runs the WordKey engine over every fixture in fixtures/manifest.json and writes the
// resulting *_Unicode.docx files into an output folder. Used by the Word COM smoke test
// (tools/fixtures/verify-engine-outputs-with-word.ps1) and for manual spot checks.
//
// Usage: dotnet run tools/engine/run-fixtures.cs -- --fixtures <fixturesDir> --out <outDir>

using System.Text;
using System.Text.Json;
using WordKey.Engine;
using WordKey.Engine.Models;

Console.OutputEncoding = new UTF8Encoding(false);

string? fixturesDir = null;
string? outDir = null;
for (var i = 0; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--fixtures" when i + 1 < args.Length:
            fixturesDir = Path.GetFullPath(args[++i]);
            break;
        case "--out" when i + 1 < args.Length:
            outDir = Path.GetFullPath(args[++i]);
            break;
    }
}

if (fixturesDir is null || outDir is null)
{
    Console.Error.WriteLine("Usage: run-fixtures.cs --fixtures <fixturesDir> --out <outDir>");
    return 2;
}

var manifestPath = Path.Combine(fixturesDir, "manifest.json");
if (!File.Exists(manifestPath))
{
    Console.Error.WriteLine($"Manifest not found: {manifestPath}");
    return 2;
}

if (Directory.Exists(outDir)) Directory.Delete(outDir, recursive: true);
Directory.CreateDirectory(outDir);

using var manifest = JsonDocument.Parse(File.ReadAllText(manifestPath));
var engine = new WordKeyEngine();
var failures = 0;

foreach (var fixture in manifest.RootElement.GetProperty("fixtures").EnumerateArray())
{
    var id = fixture.GetProperty("id").GetString()!;
    var relativeSource = fixture.GetProperty("file").GetString()!;
    var sourcePath = Path.Combine(fixturesDir, relativeSource);
    var stem = Path.GetFileNameWithoutExtension(sourcePath);
    var targetDir = Path.Combine(outDir, id);
    Directory.CreateDirectory(targetDir);
    var copyPath = Path.Combine(targetDir, Path.GetFileName(sourcePath));
    File.Copy(sourcePath, copyPath);

    try
    {
        var result = await engine.FixAsync(copyPath);
        var expectedOutput = Path.Combine(targetDir, stem + "_Unicode.docx");
        if (id == "13_already_clean")
        {
            if (result.Changed || result.OutputPath is not null)
            {
                Console.WriteLine($"FAIL {id}: clean fixture must be a no-op (changed={result.Changed}, out={result.OutputPath})");
                failures++;
                continue;
            }
            Console.WriteLine($"PASS {id}: no-op (no output written)");
            continue;
        }

        if (!result.Changed || result.OutputPath != expectedOutput || !File.Exists(expectedOutput))
        {
            Console.WriteLine($"FAIL {id}: expected output {Path.GetFileName(expectedOutput)} (changed={result.Changed}, out={result.OutputPath})");
            failures++;
            continue;
        }

        // Second pass must be a no-op.
        var second = await engine.FixAsync(result.OutputPath);
        if (second.Changed || second.OutputPath is not null)
        {
            Console.WriteLine($"FAIL {id}: second pass was not a no-op (changed={second.Changed})");
            failures++;
            continue;
        }

        Console.WriteLine($"PASS {id}: runsFixed={result.RunsFixed} fontDecl={result.FontDeclarationsChanged} exc={result.ExceptionsPreserved.Count}");
    }
    catch (Exception ex)
    {
        Console.WriteLine($"FAIL {id}: {ex.GetType().Name}: {ex.Message}");
        if (ex.Data["VerificationErrors"] is IEnumerable<string> errors)
        {
            foreach (var error in errors) Console.WriteLine("   - " + error);
        }
        failures++;
    }
}

Console.WriteLine(failures == 0 ? "All fixtures processed by the engine." : $"{failures} fixture(s) failed.");
return failures == 0 ? 0 : 1;
