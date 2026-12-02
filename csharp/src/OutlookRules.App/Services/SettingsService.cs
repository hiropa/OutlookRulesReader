using System.Globalization;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace OutlookRulesReader.App.Services;

/// <summary>User settings: theme, language and recently opened files.</summary>
public class AppSettings
{
    public string Theme { get; set; } = "Auto";

    public string Language { get; set; } = "";

    public List<string> RecentFiles { get; set; } = new();

    [JsonIgnore]
    public static string SettingsDirectory { get; private set; } = "";

    [JsonIgnore]
    public static string SettingsPath { get; private set; } = "";

    [JsonIgnore]
    public static bool Portable { get; private set; }

    [JsonIgnore]
    public static AppSettings Current { get; set; } = new();

    private static string ExeDirectory => AppContext.BaseDirectory;

    public static bool PortableFlagExists => File.Exists(Path.Combine(ExeDirectory, "portable.flag"));

    public CultureInfo GetCulture()
    {
        try
        {
            if (!string.IsNullOrWhiteSpace(Language))
            {
                return CultureInfo.GetCultureInfo(Language);
            }
        }
        catch (CultureNotFoundException)
        {
        }

        return CultureInfo.CurrentUICulture;
    }

    /// <summary>
    /// Loads the settings. Portable mode (portable.flag next to the exe) stores them next to the exe, otherwise in
    /// %APPDATA%\OutlookRulesReader. No registry, no admin rights.
    /// </summary>
    public static AppSettings Load()
    {
        Portable = PortableFlagExists;
        SettingsDirectory = Portable
            ? ExeDirectory
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OutlookRulesReader");
        SettingsPath = Path.Combine(SettingsDirectory, "OutlookRulesReader.settings.json");
        try
        {
            if (File.Exists(SettingsPath))
            {
                var settings = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(SettingsPath));
                if (settings is not null)
                {
                    return settings;
                }
            }
        }
        catch (Exception)
        {
        }

        return new AppSettings();
    }

    public static void Save(AppSettings settings)
    {
        try
        {
            Directory.CreateDirectory(SettingsDirectory);
            File.WriteAllText(SettingsPath, JsonSerializer.Serialize(settings, new JsonSerializerOptions
            {
                WriteIndented = true,
                DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
            }));
        }
        catch (Exception)
        {
            // Settings are never worth failing for; the app stays usable without them.
        }
    }

    public static void AddRecentFile(string path)
    {
        var settings = Current;
        settings.RecentFiles.RemoveAll(entry => string.Equals(entry, path, StringComparison.OrdinalIgnoreCase));
        settings.RecentFiles.Insert(0, path);
        if (settings.RecentFiles.Count > 10)
        {
            settings.RecentFiles.RemoveRange(10, settings.RecentFiles.Count - 10);
        }

        Save(settings);
    }
}
