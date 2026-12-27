// Generates legacy Word 97-2003 (.doc) fixtures from source .docx fixtures using Microsoft Word.
// Usage: dotnet run --project tools\fixtures\make_doc_fixtures -- [id ...]
// Requires Windows + Microsoft Word (COM automation). The output .doc files are committed.
using System.Runtime.InteropServices;

var defaultIds = new[] { "01_tcvn3_vntime", "05_unicode_nfd", "12_english_in_legacy_fonts" };
var ids = args.Length > 0 ? args : defaultIds;

var root = FindRepoRoot();
var sourceDirectory = Path.Combine(root, "fixtures", "source");
var outputDirectory = Path.Combine(root, "fixtures", "legacy-doc");
Directory.CreateDirectory(outputDirectory);

var wordType = Type.GetTypeFromProgID("Word.Application")
    ?? throw new InvalidOperationException("Microsoft Word is not installed (Word.Application ProgID not found).");

object? word = null;
object? documents = null;
try
{
    word = Activator.CreateInstance(wordType)
        ?? throw new InvalidOperationException("Microsoft Word could not be started.");
    dynamic app = word;
    app.Visible = false;
    app.DisplayAlerts = 0;
    try
    {
        app.AutomationSecurity = 3; // msoAutomationSecurityForceDisable
    }
    catch (COMException)
    {
        // Macro-free source fixtures are guaranteed by the repository.
    }

    documents = app.Documents;
    dynamic docs = documents;

    foreach (var id in ids)
    {
        var source = Path.Combine(sourceDirectory, id + ".docx");
        var destination = Path.Combine(outputDirectory, id + ".doc");
        if (!File.Exists(source))
        {
            throw new FileNotFoundException($"Source fixture not found: {source}", source);
        }
        if (File.Exists(destination))
        {
            File.Delete(destination);
        }

        object? document = null;
        try
        {
            // Documents.Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, ...)
            document = docs.Open(
                source,
                false, // ConfirmConversions
                true,  // ReadOnly
                false, // AddToRecentFiles
                Type.Missing, Type.Missing, false,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                false, // Visible
                Type.Missing, Type.Missing,
                true,  // NoEncodingDialog
                Type.Missing);

            dynamic doc = document;
            // SaveAs2(FileName, FileFormat, LockComments, Password, AddToRecentFiles, ...)
            doc.SaveAs2(
                destination,
                0, // wdFormatDocument97
                Type.Missing, Type.Missing, false,
                Type.Missing, false, false, false, false, false,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            doc.Close(0);
            Console.WriteLine($"Wrote {destination} ({new FileInfo(destination).Length} bytes)");
        }
        finally
        {
            ReleaseCom(document);
        }
    }

    app.Quit(0);
    word = null;
}
finally
{
    ReleaseCom(documents);
    ReleaseCom(word);
}

static string FindRepoRoot()
{
    var directory = new DirectoryInfo(Directory.GetCurrentDirectory());
    while (directory is not null)
    {
        if (Directory.Exists(Path.Combine(directory.FullName, "fixtures", "source")) &&
            File.Exists(Path.Combine(directory.FullName, "WordKey.slnx")))
        {
            return directory.FullName;
        }
        directory = directory.Parent;
    }
    throw new InvalidOperationException("Run this tool from inside the WordKey repository.");
}

static void ReleaseCom(object? value)
{
    if (value is null) return;
    try
    {
        if (Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
    }
    catch
    {
        // Best-effort cleanup of the hidden Word instance.
    }
}
