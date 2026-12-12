using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using Crypton.PrinterTool.App.ViewModels;

namespace Crypton.PrinterTool.App;

public partial class MainWindow : Window
{
    private bool _allowClose;

    public MainWindow()
    {
        InitializeComponent();
        DataContextChanged += (_, e) =>
        {
            if (e.NewValue is MainViewModel vm) vm.CloseRequested += (_, _) => { _allowClose = true; Close(); };
        };
        ContentRendered += async (_, _) =>
        {
            if (DataContext is MainViewModel vm) await vm.InitializeAsync();
        };
    }

    protected override void OnClosing(CancelEventArgs e)
    {
        if (!_allowClose && DataContext is MainViewModel vm && !vm.TryClose()) e.Cancel = true;
        base.OnClosing(e);
    }

    private void LogBox_TextChanged(object sender, TextChangedEventArgs e) => LogBox.ScrollToEnd();
}
