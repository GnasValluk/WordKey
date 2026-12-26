using System.Text.Json;

namespace WordKey.App.Services;

/// <summary>Window placement remembered between sessions (MVP: size + position only).</summary>
public sealed class AppSettings
{
    public double Width { get; set; } = 1040;
    public double Height { get; set; } = 700;
    public double? Left { get; set; }
    public double? Top { get; set; }

    private static string SettingsPath =>
        Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "WordKey",
            "settings.json");

    public static AppSettings Load()
    {
        try
        {
            if (File.Exists(SettingsPath))
            {
                var loaded = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(SettingsPath));
                if (loaded is not null)
                {
                    loaded.Width = Math.Clamp(loaded.Width, 880, 6000);
                    loaded.Height = Math.Clamp(loaded.Height, 600, 4000);
                    return loaded;
                }
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            // Corrupt or unreadable settings: fall back to defaults.
        }
        return new AppSettings();
    }

    public void Save()
    {
        try
        {
            var folder = Path.GetDirectoryName(SettingsPath)!;
            Directory.CreateDirectory(folder);
            File.WriteAllText(SettingsPath, JsonSerializer.Serialize(this));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Settings are best-effort; never block closing.
        }
    }
}
