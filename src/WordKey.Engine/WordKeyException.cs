namespace WordKey.Engine;

/// <summary>Stable error codes surfaced to the UI (messages are user-facing Vietnamese).</summary>
public enum WordKeyErrorCode
{
    None = 0,
    FileNotFound,
    FileLocked,
    AccessDenied,
    UnsupportedFormat,
    NotADocx,
    CorruptDocument,
    EncryptedDocument,
    DigitallySigned,
    TooLarge,
    VerificationFailed,
    IoError,
}

/// <summary>Domain exception for intake / fix / verification failures.</summary>
public sealed class WordKeyException : Exception
{
    public WordKeyException(WordKeyErrorCode code, string message, string? filePath = null, Exception? inner = null)
        : base(message, inner)
    {
        Code = code;
        FilePath = filePath;
    }

    public WordKeyErrorCode Code { get; }

    public string? FilePath { get; }
}
