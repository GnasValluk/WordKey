using System.ComponentModel;
using System.Diagnostics;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Platform.Storage;

namespace WordKey.App.Services;

/// <summary>Real shell integration: file picker via StorageProvider, open file/folder via the OS.</summary>
public sealed class ShellService : IShellService
{
    private readonly Window _window;

    public ShellService(Window window)
    {
        _window = window;
    }

    public async Task<IReadOnlyList<string>> PickFilesAsync()
    {
        try
        {
            var storage = _window.StorageProvider;
            if (storage is null || !storage.CanOpen) return Array.Empty<string>();

            var files = await storage.OpenFilePickerAsync(new FilePickerOpenOptions
            {
                Title = "Chọn tài liệu Word",
                AllowMultiple = true,
                FileTypeFilter = new[]
                {
                    new FilePickerFileType("Tài liệu Word (*.docx, *.doc)")
                    {
                        Patterns = new[] { "*.docx", "*.doc" },
                        MimeTypes = new[]
                        {
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            "application/msword",
                        },
                    },
                },
            });

            return files
                .Select(f => f.TryGetLocalPath())
                .Where(p => !string.IsNullOrEmpty(p))
                .Cast<string>()
                .ToList();
        }
        catch (Exception ex) when (ex is InvalidOperationException or NotSupportedException or IOException or UnauthorizedAccessException)
        {
            return Array.Empty<string>();
        }
    }

    public void OpenFile(string path)
    {
        try
        {
            if (!File.Exists(path)) return;
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is Win32Exception or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            // Opening with the default app is best-effort; the UI never shows a blocking dialog.
        }
    }

    public void OpenFolder(string path)
    {
        try
        {
            var full = Path.GetFullPath(path);
            if (OperatingSystem.IsWindows())
            {
                var args = File.Exists(full)
                    ? $"/select,\"{full}\""
                    : $"\"{Path.GetDirectoryName(full) ?? full}\"";
                Process.Start(new ProcessStartInfo("explorer.exe", args) { UseShellExecute = true });
            }
            else
            {
                var folder = File.Exists(full) ? Path.GetDirectoryName(full) ?? full : full;
                Process.Start(new ProcessStartInfo(folder) { UseShellExecute = true });
            }
        }
        catch (Exception ex) when (ex is Win32Exception or InvalidOperationException or IOException or UnauthorizedAccessException or ArgumentException)
        {
            // Best-effort; see OpenFile.
        }
    }

    public void Exit()
    {
        if (Application.Current?.ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            desktop.Shutdown();
        }
        else
        {
            _window.Close();
        }
    }
}
