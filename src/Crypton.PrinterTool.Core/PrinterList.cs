using Microsoft.Win32;

namespace Crypton.PrinterTool.Core;

public sealed record PrinterEntry(string Name, bool IsDefault)
{
    public string Display => IsDefault ? Name + PrinterList.DefaultSuffix : Name;
    public override string ToString() => Display;
}

/// <summary>Yazıcı listesi: "nul:" portlu sanal yazıcılar atlanır, varsayılan işaretlenir, kayıtlı yazıcı seçilir.</summary>
public static class PrinterList
{
    public const string DefaultSuffix = "   (varsayılan)";
    private const string DevicesKey = @"Software\Microsoft\Windows NT\CurrentVersion\Devices";

    /// <summary>HKCU\...\Devices değeri "winspool,Ne01:" biçimindedir; son virgülden sonrası porttur.</summary>
    public static string PortFromDevicesValue(string? raw)
    {
        if (string.IsNullOrEmpty(raw)) return "";
        var comma = raw.LastIndexOf(',');
        return comma >= 0 ? raw.Substring(comma + 1) : raw;
    }

    public static bool IsNulPort(string? port) => string.Equals(port, "nul:", StringComparison.OrdinalIgnoreCase);

    public static string StripDefaultSuffix(string? name) => (name ?? "").Replace(DefaultSuffix, "").Trim();

    public static string ReadDevicePort(string printerName)
    {
        try
        {
            using var devices = Registry.CurrentUser.OpenSubKey(DevicesKey);
            return PortFromDevicesValue(devices?.GetValue(printerName) as string);
        }
        catch
        {
            return "";
        }
    }

    /// <summary>Listeyi kurar. Seçili: kayıtlı yazıcı varsa o, yoksa varsayılan, yoksa ilk; liste boşsa -1.</summary>
    public static (List<PrinterEntry> Items, int Selected) Build(
        IEnumerable<string> installed, Func<string, string> portOf, string? defaultName, string? saved)
    {
        var names = installed.ToList();
        names.Sort(StringComparer.CurrentCultureIgnoreCase);
        var items = new List<PrinterEntry>();
        var selected = 0;
        var defaultIndex = 0;
        var foundWanted = false;
        var wanted = StripDefaultSuffix(saved);
        foreach (var name in names)
        {
            if (IsNulPort(portOf(name))) continue;
            var isDefault = string.Equals(name, defaultName ?? "", StringComparison.OrdinalIgnoreCase);
            items.Add(new PrinterEntry(name, isDefault));
            if (isDefault) defaultIndex = items.Count - 1;
            if (!string.IsNullOrEmpty(wanted) && string.Equals(name, wanted, StringComparison.OrdinalIgnoreCase))
            {
                selected = items.Count - 1;
                foundWanted = true;
            }
        }
        if (!foundWanted) selected = defaultIndex;
        return (items, items.Count > 0 ? selected : -1);
    }
}
