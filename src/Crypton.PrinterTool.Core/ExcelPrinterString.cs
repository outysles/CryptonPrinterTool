using System.Text.RegularExpressions;

namespace Crypton.PrinterTool.Core;

/// <summary>
/// Excel ActivePrinter dizesi yerelleştirilmiştir: "Yazıcı on Ne01:" (İngilizce), "Ne01: üzerinde Yazıcı" gibi.
/// Bağlaç sözcüğü ve port sırası mevcut değerden çıkarılır, sonra Ne00..Ne20 portları denenir.
/// </summary>
public static class ExcelPrinterString
{
    public static (bool PortFirst, string Word) ParseActivePrinter(string? current)
    {
        var portFirstMatch = Regex.Match(current ?? "", @"^(Ne\d+:)\s+(\S+)\s+");
        var nameFirstMatch = Regex.Match(current ?? "", @"\s(\S+)\s+(Ne\d+:)\s*$");
        if (portFirstMatch.Success) return (true, portFirstMatch.Groups[2].Value);
        if (nameFirstMatch.Success) return (false, nameFirstMatch.Groups[1].Value);
        return (false, "on");
    }

    public static List<string> CandidatePorts(string? knownPort)
    {
        var ports = new List<string>();
        if (!string.IsNullOrEmpty(knownPort) && !PrinterList.IsNulPort(knownPort)) ports.Add(knownPort);
        for (var i = 0; i <= 20; i++)
        {
            var port = "Ne" + i.ToString("00") + ":";
            if (!ports.Contains(port)) ports.Add(port);
        }
        return ports;
    }

    public static string[] Attempts(string port, string word, string printerName, bool portFirst) => portFirst
        ? new[] { port + " " + word + " " + printerName + " ", port + " " + word + " " + printerName }
        : new[] { printerName + " " + word + " " + port, printerName + " " + word + " " + port + " " };

    public static bool PrinterMatches(string? applied, string printerName, bool portFirst, string word)
    {
        var text = (applied ?? "").Trim();
        var marker = " " + word + " ";
        if (portFirst)
        {
            var index = text.IndexOf(marker, StringComparison.Ordinal);
            if (index < 0) return false;
            return text.Substring(index + marker.Length) == printerName;
        }
        var idx = text.LastIndexOf(marker, StringComparison.Ordinal);
        if (idx < 0) return false;
        return text.Substring(0, idx) == printerName;
    }
}
