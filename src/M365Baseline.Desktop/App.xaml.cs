using System.Windows;
using System.Windows.Threading;

namespace M365Baseline.Desktop;

public partial class App : Application
{
    private readonly AppLog log = new();

    protected override void OnStartup(StartupEventArgs e)
    {
        DispatcherUnhandledException += OnUnhandled;
        WarnIfInstallFolderIsOpen(); // before any window exists, so the warning cannot open behind one
        base.OnStartup(e);
        _ = Task.Run(Housekeeping);
    }

    private void WarnIfInstallFolderIsOpen()
    {
        var problems = InstallFolder.Check(AppContext.BaseDirectory);
        if (problems.Count == 0) return;
        log.Write("App", $"WARNING install folder {AppContext.BaseDirectory} is not limited to administrators: {string.Join("; ", InstallFolder.Summary(problems))}");
        MessageBox.Show(InstallFolder.Warning(AppContext.BaseDirectory, problems), "M365 Baseline Workbench", MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    /// <summary>Removes old logs and export working folders an earlier run left behind. Never stops the app starting.</summary>
    private void Housekeeping()
    {
        var folders = M365Baseline.Core.WorkingFolders.RemoveAbandoned(System.IO.Path.GetTempPath(), DateTime.UtcNow);
        var logs = log.RemoveOld(DateTime.Today);
        // A setting earlier versions saved and this one no longer has.
        try { System.IO.File.Delete(System.IO.Path.Combine(AppFolders.Root, "Connections", "preferences.dat")); }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException) { /* harmless if it stays */ }
        if (folders + logs > 0) log.Write("App", $"Removed {folders} leftover export folder(s) and {logs} log file(s) older than {AppLog.KeepDays} days.");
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
