using System.Globalization;
using System.IO;
using System.Windows;
using OutlookRulesReader.App.Services;

namespace OutlookRulesReader.App;

public partial class App : Application
{
    public static string[] CommandLineArgs { get; private set; } = Array.Empty<string>();

    protected override void OnStartup(StartupEventArgs e)
    {
        CommandLineArgs = e.Args;
        base.OnStartup(e);

        var settings = AppSettings.Load();
        CultureInfo culture = settings.GetCulture();
        Thread.CurrentThread.CurrentCulture = culture;
        Thread.CurrentThread.CurrentUICulture = culture;
        AppSettings.Current = settings;
        ThemeService.Apply(settings.Theme);

        var window = new MainWindow();
        MainWindow = window;
        window.Show();
        if (CommandLineArgs.Length > 0 && File.Exists(CommandLineArgs[0]))
        {
            window.OpenFile(CommandLineArgs[0]);
        }
    }

    private void OnExit(object sender, ExitEventArgs e)
    {
        AppSettings.Save(AppSettings.Current);
    }
}
