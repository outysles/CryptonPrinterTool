using System.Globalization;

namespace Crypton.PrinterTool.Core;

public enum PageMode { All, First, Range }

/// <summary>Sayfa seçimi: tümü, yalnızca ilk sayfa veya aralık (1-500).</summary>
public sealed record PageOptions(PageMode Mode, int From, int To, bool Fit)
{
    public const int MinPage = 1;
    public const int MaxPage = 500;
    public const int MinCopies = 1;
    public const int MaxCopies = 5;

    public bool AllPages => Mode == PageMode.All;
    public int EffectiveFrom => Mode == PageMode.First ? 1 : From;
    public int EffectiveTo => Mode == PageMode.First ? 1 : To;
    public bool EffectiveFit => AllPages && Fit;

    /// <summary>Hata yoksa null, varsa kullanıcıya gösterilecek mesaj.</summary>
    public string? Validate()
    {
        if (Mode != PageMode.Range) return null;
        if (!IsValidPage(From) || !IsValidPage(To)) return $"Sayfa numaraları {MinPage} ile {MaxPage} arasında olmalıdır.";
        if (To < From) return "Bitiş sayfası, başlangıç sayfasından küçük olamaz.";
        return null;
    }

    public string Description => Mode switch
    {
        PageMode.First => "Yalnızca 1. sayfa",
        PageMode.Range => "Sayfa " + From + " - " + To,
        _ => Fit ? "Tüm sayfalar, Excel tek A4'e sığdırılır" : "Tüm sayfalar",
    };

    public static bool IsValidPage(int page) => page is >= MinPage and <= MaxPage;

    public static bool TryParsePage(string? text, out int page) =>
        int.TryParse((text ?? "").Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out page) && IsValidPage(page);

    public static PageMode ParseMode(string? key) => key switch
    {
        "first" => PageMode.First,
        "range" => PageMode.Range,
        _ => PageMode.All,
    };

    public static string ToKey(PageMode mode) => mode switch
    {
        PageMode.First => "first",
        PageMode.Range => "range",
        _ => "all",
    };
}
