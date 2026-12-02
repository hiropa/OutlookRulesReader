using System.IO;
using System.Windows;

namespace OutlookRulesReader.App.Services;

/// <summary>Applies the light or dark theme, following the Windows setting when set to Auto.</summary>
public static class ThemeService
{
    private const string LightSource = "Themes/Light.xaml";
    private const string DarkSource = "Themes/Dark.xaml";

    public static void Apply(string theme)
    {
        bool dark = theme switch
        {
            "Dark" => true,
            "Light" => false,
            _ => WindowsPrefersDark(),
        };

        var uri = new Uri(dark ? DarkSource : LightSource, UriKind.Relative);
        var dictionary = new ResourceDictionary { Source = uri };
        var merged = Application.Current.Resources.MergedDictionaries;
        var themed = merged.Where(d => d.Source is not null &&
            (d.Source.OriginalString.Contains("Light.xaml") || d.Source.OriginalString.Contains("Dark.xaml"))).ToList();
        foreach (var dictionaryToRemove in themed)
        {
            merged.Remove(dictionaryToRemove);
        }

        merged.Insert(0, dictionary);
    }

    private static bool WindowsPrefersDark()
    {
        try
        {
            using var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(
                @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize");
            return key?.GetValue("AppsUseLightTheme") is int light && light == 0;
        }
        catch (Exception)
        {
            return false;
        }
    }
}
