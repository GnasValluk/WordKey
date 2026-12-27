using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace WordKey.Engine.Legacy;

/// <summary>
/// Converts <c>.doc</c> to <c>.docx</c> with the locally installed Microsoft Word via late-bound
/// COM automation (Word performs the faithful binary → OOXML conversion). Runs hidden, read-only,
/// never saves back to the source, disables alerts and refuses to open documents with macros
/// (the engine's <see cref="LegacyDocProbe"/> rejects macro-bearing files before conversion).
/// </summary>
public sealed class WordComDocConverter : ILegacyDocConverter
{
    private const string ProgId = "Word.Application";

    // Word / Office constants (WdAlertLevel, MsoAutomationSecurity, WdSaveFormat, WdSaveOptions).
    private const int WdAlertsNone = 0;
    private const int MsoAutomationSecurityForceDisable = 3;
    private const int WdFormatXmlDocument = 12;
    private const int WdDoNotSaveChanges = 0;

    public bool IsAvailable
    {
        get
        {
            if (!OperatingSystem.IsWindows()) return false;
            try
            {
                return Type.GetTypeFromProgID(ProgId) is not null;
            }
            catch (Exception ex) when (ex is PlatformNotSupportedException or NotSupportedException)
            {
                return false;
            }
        }
    }

    public string DisplayName => "Microsoft Word";

    public void ConvertToDocx(string sourceDocPath, string outputDocxPath, CancellationToken cancellationToken)
    {
        if (!OperatingSystem.IsWindows())
        {
            throw new PlatformNotSupportedException("Microsoft Word automation is only available on Windows.");
        }

        cancellationToken.ThrowIfCancellationRequested();
        ConvertOnWindows(sourceDocPath, outputDocxPath, cancellationToken);
    }

    [SupportedOSPlatform("windows")]
    private static void ConvertOnWindows(string sourceDocPath, string outputDocxPath, CancellationToken cancellationToken)
    {
        var wordType = Type.GetTypeFromProgID(ProgId)
            ?? throw new InvalidOperationException("Microsoft Word is not installed.");
        object? word = null;
        object? documents = null;
        object? document = null;
        var documentClosed = false;
        var quitCalled = false;

        try
        {
            word = Activator.CreateInstance(wordType)
                ?? throw new InvalidOperationException("Microsoft Word could not be started.");
            dynamic app = word;
            app.Visible = false;
            app.DisplayAlerts = WdAlertsNone;
            try
            {
                app.AutomationSecurity = MsoAutomationSecurityForceDisable;
            }
            catch (COMException)
            {
                // Some Office configurations reject the property; macro-free files are guaranteed
                // by LegacyDocProbe before a conversion is ever attempted.
            }

            documents = app.Documents;
            dynamic docs = documents;
            cancellationToken.ThrowIfCancellationRequested();

            // Documents.Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument,
            //   PasswordTemplate, Revert, WritePasswordDocument, WritePasswordTemplate, Format, Encoding,
            //   Visible, OpenAndRepair, DocumentDirection, NoEncodingDialog, XMLTransform)
            document = docs.Open(
                sourceDocPath,
                false, // ConfirmConversions
                true,  // ReadOnly
                false, // AddToRecentFiles
                Type.Missing, Type.Missing, false,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                false, // Visible
                Type.Missing, Type.Missing,
                true,  // NoEncodingDialog
                Type.Missing);

            cancellationToken.ThrowIfCancellationRequested();
            dynamic doc = document;

            // SaveAs2(FileName, FileFormat, LockComments, Password, AddToRecentFiles, WritePassword,
            //   ReadOnlyRecommended, EmbedTrueTypeFonts, SaveNativePictureFormat, SaveFormsData,
            //   SaveAsAOCELetter, Encoding, InsertLineBreaks, AllowSubstitutions, LineEnding,
            //   AddBiDiMarks, CompatibilityMode)
            doc.SaveAs2(
                outputDocxPath,
                WdFormatXmlDocument,
                Type.Missing, Type.Missing, false,
                Type.Missing, false, false, false, false, false,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);

            doc.Close(WdDoNotSaveChanges);
            documentClosed = true;
            app.Quit(WdDoNotSaveChanges);
            quitCalled = true;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException("Microsoft Word could not convert the document.", ex);
        }
        finally
        {
            if (document is not null && !documentClosed)
            {
                try { ((dynamic)document).Close(WdDoNotSaveChanges); } catch (Exception) { }
            }

            if (word is not null && !quitCalled)
            {
                try { ((dynamic)word).Quit(WdDoNotSaveChanges); } catch (Exception) { }
            }

            ReleaseCom(document);
            ReleaseCom(documents);
            ReleaseCom(word);
        }
    }

    [SupportedOSPlatform("windows")]
    private static void ReleaseCom(object? value)
    {
        if (value is null) return;
        try
        {
            if (Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }
        catch (Exception)
        {
            // Best-effort cleanup of the hidden Word instance.
        }
    }
}
