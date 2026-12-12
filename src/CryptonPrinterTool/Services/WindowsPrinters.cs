using System.Drawing.Printing;

namespace Crypton.PrinterTool.App.Services;

/// <summary>Windows yazıcı listesi ve varsayılan yazıcı (Word ActivePrinter varsayılanı değiştirebilir; iş sonunda geri yüklenir).</summary>
public static class WindowsPrinters
{
    public static List<string> Installed()
    {
        var names = new List<string>();
        foreach (string name in PrinterSettings.InstalledPrinters) names.Add(name);
        return names;
    }

    public static string DefaultName()
    {
        try { return new PrinterSettings().PrinterName ?? ""; } catch { return ""; }
    }

    public static void RestoreDefault(string name)
    {
        if (string.IsNullOrEmpty(name)) return;
        try
        {
            if (string.Equals(DefaultName(), name, StringComparison.OrdinalIgnoreCase)) return;
            var netType = Type.GetTypeFromProgID("WScript.Network");
            if (netType == null) return;
            dynamic net = Activator.CreateInstance(netType)!;
            net.SetDefaultPrinter(name);
        }
        catch { }
    }
}
