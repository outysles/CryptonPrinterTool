using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Crypton.PrinterTool.Core;

/// <summary>Kullanıcı ayarları (%APPDATA%\CryptonPrinterTool\ayar.json).</summary>
public sealed class AppSettings
{
    [JsonPropertyName("folder")] public string? Folder { get; set; } = "";
    [JsonPropertyName("printer")] public string? Printer { get; set; } = "";
    [JsonPropertyName("pages")] public string? Pages { get; set; } = "all";
    [JsonPropertyName("from")] public int From { get; set; } = 1;
    [JsonPropertyName("to")] public int To { get; set; } = 1;
    [JsonPropertyName("copies")] public int Copies { get; set; } = 1;
    [JsonPropertyName("fit")] public bool Fit { get; set; } = true;

    /// <summary>Geçersiz değerleri varsayılana çeker; tüm sayfalar dışında sığdırma kapalıdır.</summary>
    public AppSettings Normalized()
    {
        var mode = PageOptions.ParseMode(Pages);
        return new AppSettings
        {
            Folder = (Folder ?? "").Trim(),
            Printer = PrinterList.StripDefaultSuffix(Printer),
            Pages = PageOptions.ToKey(mode),
            From = PageOptions.IsValidPage(From) ? From : 1,
            To = PageOptions.IsValidPage(To) ? To : 1,
            Copies = Copies is >= PageOptions.MinCopies and <= PageOptions.MaxCopies ? Copies : 1,
            Fit = mode == PageMode.All && Fit,
        };
    }
}

public static class SettingsStore
{
    private static readonly JsonSerializerOptions Options = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true,
        AllowTrailingCommas = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    public static string DefaultPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "CryptonPrinterTool", "ayar.json");

    public static AppSettings Load(string path)
    {
        try
        {
            if (!File.Exists(path)) return new AppSettings();
            var s = JsonSerializer.Deserialize<AppSettings>(File.ReadAllText(path, Encoding.UTF8), Options);
            return (s ?? new AppSettings()).Normalized();
        }
        catch
        {
            return new AppSettings();
        }
    }

    public static void Save(string path, AppSettings settings)
    {
        var dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        File.WriteAllText(path, JsonSerializer.Serialize(settings.Normalized(), Options), new UTF8Encoding(false));
    }
}
