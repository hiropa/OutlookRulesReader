using System.Globalization;
using System.Reflection;
using System.Resources;

namespace OutlookRulesReader.App;

/// <summary>Access to the localized strings (Strings.resx = English, Strings.de.resx = German).</summary>
public static class Loc
{
    private static readonly ResourceManager Manager =
        new("OutlookRulesReader.App.Strings", Assembly.GetExecutingAssembly());

    public static string Get(string key)
    {
        string? value = Manager.GetString(key, CultureInfo.CurrentUICulture);
        return value ?? key;
    }

    public static string Get(string key, params object[] arguments)
    {
        return string.Format(CultureInfo.CurrentUICulture, Get(key), arguments);
    }
}
