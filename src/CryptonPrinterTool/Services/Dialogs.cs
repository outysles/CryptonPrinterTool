using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace Crypton.PrinterTool.App.Services;

/// <summary>Tema ile uyumlu, kodla oluşturulan basit diyaloglar.</summary>
public static class Dialogs
{
    private static Window NewWindow(string title, double width = 460)
    {
        var w = new Window
        {
            Title = title,
            Width = width,
            SizeToContent = SizeToContent.Height,
            ResizeMode = ResizeMode.NoResize,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            ShowInTaskbar = false,
            Style = (Style)Application.Current.FindResource("CryptonWindow"),
        };
        var owner = Application.Current.MainWindow;
        if (owner != null && owner.IsVisible && owner != w) w.Owner = owner;
        else w.WindowStartupLocation = WindowStartupLocation.CenterScreen;
        return w;
    }

    private static TextBlock Text(string s)
    {
        return new TextBlock { Text = s, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 0, 0, 10) };
    }

    private static StackPanel Buttons(params Button[] buttons)
    {
        var p = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0, 14, 0, 0) };
        foreach (var b in buttons) p.Children.Add(b);
        return p;
    }

    private static Button Btn(string text, bool accent = false)
    {
        var b = new Button { Content = text, MinWidth = 90 };
        if (accent) b.Style = (Style)Application.Current.FindResource("AccentButton");
        return b;
    }

    /// <summary>Onay. Varsayılan düğme onaydır (Enter ile onaylanır, Esc ile vazgeçilir).</summary>
    public static bool Confirm(string title, string message, string confirmText = "Evet")
    {
        var w = NewWindow(title);
        var ok = Btn(confirmText, accent: true);
        ok.IsDefault = true;
        var cancel = Btn("Vazgeç");
        cancel.IsCancel = true;
        ok.Click += (_, _) => w.DialogResult = true;
        var root = new StackPanel { Margin = new Thickness(20) };
        root.Children.Add(Text(message));
        root.Children.Add(Buttons(ok, cancel));
        w.Content = root;
        w.Loaded += (_, _) => ok.Focus();
        return w.ShowDialog() == true;
    }

    public static void Info(string title, string message, bool error = false)
    {
        var w = NewWindow(title);
        var ok = Btn("Tamam", accent: true);
        ok.IsDefault = true;
        ok.IsCancel = true;
        ok.Click += (_, _) => w.DialogResult = true;
        var root = new StackPanel { Margin = new Thickness(20) };
        var t = Text(message);
        if (error) t.Foreground = (Brush)Application.Current.FindResource("Danger");
        root.Children.Add(t);
        root.Children.Add(Buttons(ok));
        w.Content = root;
        w.ShowDialog();
    }
}
