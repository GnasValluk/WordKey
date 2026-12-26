namespace WordKey.App.Services;

/// <summary>Shell/dialog interactions the view model needs; implemented by the window, faked in tests.</summary>
public interface IShellService
{
    /// <summary>Shows the file picker and returns local paths (empty when cancelled).</summary>
    Task<IReadOnlyList<string>> PickFilesAsync();

    /// <summary>Opens a file with the default application (Word for .docx).</summary>
    void OpenFile(string path);

    /// <summary>Opens the folder containing <paramref name="path"/> and selects it when possible.</summary>
    void OpenFolder(string path);

    /// <summary>Closes the application window.</summary>
    void Exit();
}
