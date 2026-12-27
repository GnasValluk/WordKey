namespace WordKey.Engine.Legacy;

/// <summary>
/// Converts a legacy Word 97–2003 binary document (<c>.doc</c>) into a temporary <c>.docx</c>
/// so the OOXML engine can analyse and normalise it. Implementations must never modify the
/// source <c>.doc</c>; the engine owns and deletes the output location.
/// </summary>
public interface ILegacyDocConverter
{
    /// <summary>True when this converter can run on the current machine.</summary>
    bool IsAvailable { get; }

    /// <summary>User-facing name of the conversion engine (e.g. "Microsoft Word").</summary>
    string DisplayName { get; }

    /// <summary>
    /// Converts <paramref name="sourceDocPath"/> to <paramref name="outputDocxPath"/>.
    /// Throws <see cref="OperationCanceledException"/> when cancelled and any other exception
    /// when the conversion fails; the engine maps failures to <see cref="WordKeyErrorCode.ConversionFailed"/>.
    /// </summary>
    void ConvertToDocx(string sourceDocPath, string outputDocxPath, CancellationToken cancellationToken);
}
