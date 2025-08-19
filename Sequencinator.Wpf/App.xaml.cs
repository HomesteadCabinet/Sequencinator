using System.Configuration;
using System.Data;
using System.Windows;
using System;
using System.IO;

namespace Sequencinator.Wpf;

/// <summary>
/// Interaction logic for App.xaml
/// </summary>
public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        // Clear log at each application start
        try
        {
            var logPath = Path.Combine(AppContext.BaseDirectory, "app.log");
            File.WriteAllText(logPath, string.Empty);
        }
        catch { /* ignore log clearing issues */ }

        // Set up comprehensive exception handling
        AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;
        this.DispatcherUnhandledException += App_DispatcherUnhandledException;
        System.Threading.Tasks.TaskScheduler.UnobservedTaskException += TaskScheduler_UnobservedTaskException;

        // Add additional safety nets
        Application.Current.DispatcherUnhandledException += App_DispatcherUnhandledException;

        Logger.LogInfo("App started");
    }

    private void TaskScheduler_UnobservedTaskException(object? sender, System.Threading.Tasks.UnobservedTaskExceptionEventArgs e)
    {
        Logger.LogError("UnobservedTaskException", e.Exception);
        e.SetObserved();
    }

    private void App_DispatcherUnhandledException(object sender, System.Windows.Threading.DispatcherUnhandledExceptionEventArgs e)
    {
        Logger.LogError("DispatcherUnhandledException", e.Exception);

        // Show error to user instead of crashing
        try
        {
            MessageBox.Show($"An error occurred: {e.Exception.Message}\n\nCheck the log file for details.",
                "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        catch
        {
            // If MessageBox fails, at least log it
            Logger.LogError("Failed to show error dialog", e.Exception);
        }

        // Prevent crash; keep app running after logging
        e.Handled = true;
    }

    private void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
    {
        Logger.LogError("UnhandledException", e.ExceptionObject as Exception);

        // If this is a fatal exception, try to show a message before terminating
        if (e.IsTerminating)
        {
            try
            {
                MessageBox.Show("A fatal error occurred. The application will now close.",
                    "Fatal Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            catch
            {
                // Ignore if MessageBox fails during shutdown
            }
        }
    }
}

internal static class Logger
{
    private static readonly object _sync = new object();
    private static readonly string _logPath = Path.Combine(AppContext.BaseDirectory, "app.log");

    public static void LogInfo(string message)
    {
        Write("INFO", message);
    }

    public static void LogError(string message, Exception? ex = null)
    {
        Write("ERROR", ex == null ? message : message + " - " + ex);
    }

    private static void Write(string level, string message)
    {
        try
        {
            var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} [{level}] {message}";
            lock (_sync)
            {
                File.AppendAllText(_logPath, line + Environment.NewLine);
            }
        }
        catch { /* swallow logging errors */ }
    }
}
