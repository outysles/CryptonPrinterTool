using System.Windows;
using Crypton.PrinterTool.App.Services;
using Crypton.PrinterTool.App.ViewModels;

namespace Crypton.PrinterTool.App;

public partial class App : Application
{
    private Mutex? _single;

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        _single = new Mutex(true, @"Local\CryptonPrinterTool.SingleInstance", out var first);
        if (!first)
        {
            MessageBox.Show("Crypton Printer Tool zaten çalışıyor.", "Crypton Printer Tool", MessageBoxButton.OK, MessageBoxImage.Information);
            Shutdown();
            return;
        }
        DispatcherUnhandledException += (_, args) =>
        {
            args.Handled = true;
            Dialogs.Info("Hata", args.Exception.Message, error: true);
        };

        var w = new MainWindow { DataContext = new MainViewModel(Dispatcher) };
        MainWindow = w;
        w.Show();
    }

    protected override void OnExit(ExitEventArgs e)
    {
        try { _single?.ReleaseMutex(); } catch { }
        base.OnExit(e);
        Environment.Exit(e.ApplicationExitCode);
    }
}
