using System.Text;

namespace Crypton.PrinterTool.Core;

public sealed class BatchResult
{
    public int Done { get; set; }
    public List<string> Failed { get; } = new();
    public bool Cancelled { get; set; }
    /// <summary>Office başlatılamadı veya yeniden başlatma sırasında iş tamamen durdu.</summary>
    public string? FatalError { get; set; }

    public string Summary => (Cancelled ? "Durduruldu. " : "Bitti. ") + "Gönderilen: " + Done + "    Hatalı: " + Failed.Count;
}

/// <summary>
/// Dosyaları sırayla yazdırır; hata alan dosya Excel/Word yeniden başlatılarak bir kez daha denenir.
/// Durdurma isteği dosyalar arasında kontrol edilir. Çağıran iş parçacığı STA olmalıdır (Office COM).
/// </summary>
public sealed class BatchPrinter
{
    public Action<string, string> Log { get; init; } = (_, _) => { };
    public Action<string> Status { get; init; } = _ => { };
    public Action<int> Progress { get; init; } = _ => { };
    public Func<bool> IsCancelled { get; init; } = () => false;
    public int RetryDelayMs { get; init; } = 400;

    public BatchResult Run(IReadOnlyList<string> files, string printer, int copies, PageOptions pages, Func<IPrintSession> sessionFactory)
    {
        var result = new BatchResult();
        var office = sessionFactory();
        try
        {
            if (files.Any(FileCollector.IsExcel)) office.StartExcel(printer);
            if (files.Any(FileCollector.IsWord)) office.StartWord(printer);
            Log("Yazıcı bağlandı.", "BILGI");

            for (var i = 0; i < files.Count; i++)
            {
                if (IsCancelled()) break;
                var file = files[i];
                var name = Path.GetFileName(file);
                Status((i + 1) + " / " + files.Count + "  —  " + name);
                var printed = false;
                for (var attempt = 1; attempt <= 2 && !printed; attempt++)
                {
                    try
                    {
                        if (FileCollector.IsExcel(file))
                            office.PrintExcel(file, pages.AllPages, pages.EffectiveFrom, pages.EffectiveTo, copies, pages.EffectiveFit);
                        else
                            office.PrintWord(file, pages.AllPages, pages.EffectiveFrom, pages.EffectiveTo, copies);
                        printed = true;
                        result.Done++;
                        Log(name, "TAMAM");
                    }
                    catch (Exception ex)
                    {
                        if (attempt == 1)
                        {
                            Log(name + "  yeniden denenecek. " + ex.Message, "UYARI");
                            office.RestartFailed(FileCollector.IsExcel(file), printer);
                            if (RetryDelayMs > 0) Thread.Sleep(RetryDelayMs);
                        }
                        else
                        {
                            result.Failed.Add(file);
                            Log(name + "  " + ex.Message, "HATA");
                        }
                    }
                }
                Progress(i + 1);
            }
        }
        catch (Exception ex)
        {
            result.FatalError = ex.Message;
            Log(ex.Message, "HATA");
        }
        finally
        {
            office.Dispose();
        }
        result.Cancelled = IsCancelled();
        return result;
    }
}

/// <summary>Günlük dosyası: %LOCALAPPDATA%\CryptonPrinterTool\logs\gunluk-yyyyMMdd-HHmmss.txt</summary>
public sealed class PrintLog
{
    private readonly object _gate = new();
    public string Path { get; }

    public PrintLog(string path) => Path = path;

    public static string LogDirectory => System.IO.Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CryptonPrinterTool", "logs");

    public static PrintLog CreateNew(DateTime now) =>
        new(System.IO.Path.Combine(LogDirectory, "gunluk-" + now.ToString("yyyyMMdd-HHmmss") + ".txt"));

    public static string FormatLine(DateTime time, string level, string message) =>
        time.ToString("HH:mm:ss") + "  " + level.PadRight(5) + "  " + message;

    public void Append(string line)
    {
        lock (_gate)
        {
            try
            {
                Directory.CreateDirectory(System.IO.Path.GetDirectoryName(Path)!);
                File.AppendAllText(Path, line + Environment.NewLine, Encoding.UTF8);
            }
            catch { }
        }
    }
}
