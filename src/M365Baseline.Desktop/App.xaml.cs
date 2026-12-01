using System.Windows;
using System.Windows.Threading;

namespace M365Baseline.Desktop;

public partial class App : Application
{
    private readonly AppLog log = new();

    protected override void OnStartup(StartupEventArgs e)
    {
        DispatcherUnhandledException += OnUnhandled;
        base.OnStartup(e);
    }

    /// <summary>
    /// Last line of defence for an error no page caught: record it in full, tell the person, and keep the window open
    /// so work on screen is not lost. If there is no window yet, the app could not start, so it closes.
    /// </summary>
    private void OnUnhandled(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        log.Write("App", $"UNHANDLED {e.Exception}");
        e.Handled = true;
        var started = MainWindow is { IsLoaded: true };
        MessageBox.Show(
            $"Something went wrong that the app did not expect.\n\n{e.Exception.Message}\n\nThe details are in today's log: {log.CurrentFile}" +
            (started ? "" : "\n\nThe app could not start and will close."),
            "M365 Baseline Workbench", MessageBoxButton.OK, MessageBoxImage.Error);
        if (!started) Shutdown(1);
    }
}
