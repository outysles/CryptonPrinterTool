using System.Collections.ObjectModel;
using System.Text;
using System.Windows.Input;
using System.Windows.Threading;
using Crypton.PrinterTool.App.Mvvm;
using Crypton.PrinterTool.App.Services;
using Crypton.PrinterTool.Core;

namespace Crypton.PrinterTool.App.ViewModels;

public enum PrintScope { One, All, Retry }

public sealed class MainViewModel : ObservableObject
{
    private const string AppTitle = "Crypton Printer Tool";
    private readonly Dispatcher _ui;
    private readonly string _settingsPath = SettingsStore.DefaultPath;
    private readonly StringBuilder _log = new();
    private readonly List<string> _failed = new();
    private List<string> _files = new();
    private string _savedPrinter;
    private volatile bool _cancel;
    private bool _closeWhenDone;
    private PrintLog? _printLog;

    private string _folder;
    private string _fileCount = "Hazırlanıyor...";
    private PrinterEntry? _selectedPrinter;
    private int _copies;
    private PageMode _pageMode;
    private string _fromText;
    private string _toText;
    private bool _fit;
    private bool _busy;
    private int _progress;
    private int _progressMax = 1;
    private string _status = "Excel ve Word dosyaları sırayla gider. Kartlı yazıcıda çıktı, kart okutulunca alınır.";

    public MainViewModel(Dispatcher ui)
    {
        _ui = ui;
        var s = SettingsStore.Load(_settingsPath);
        _folder = s.Folder ?? "";
        _savedPrinter = s.Printer ?? "";
        _copies = s.Copies;
        _pageMode = PageOptions.ParseMode(s.Pages);
        _fromText = s.From.ToString();
        _toText = s.To.ToString();
        _fit = s.Fit;

        Browse = new RelayCommand(DoBrowse, () => !Busy);
        TryOne = new RelayCommand(() => BeginPrint(PrintScope.One), () => !Busy);
        PrintAll = new RelayCommand(() => BeginPrint(PrintScope.All), () => !Busy);
        RetryFailed = new RelayCommand(() => BeginPrint(PrintScope.Retry), () => !Busy && _failed.Count > 0);
        Stop = new RelayCommand(RequestStop, () => Busy);
    }

    public event EventHandler? CloseRequested;

    public ObservableCollection<PrinterEntry> Printers { get; } = new();
    public IReadOnlyList<int> CopyOptions { get; } = Enumerable.Range(PageOptions.MinCopies, PageOptions.MaxCopies).ToList();

    public ICommand Browse { get; }
    public ICommand TryOne { get; }
    public ICommand PrintAll { get; }
    public ICommand RetryFailed { get; }
    public ICommand Stop { get; }

    public string Folder
    {
        get => _folder;
        set { if (Set(ref _folder, value ?? "")) _ = RefreshFilesAsync(); }
    }
    public string FileCount { get => _fileCount; private set => Set(ref _fileCount, value); }
    public PrinterEntry? SelectedPrinter { get => _selectedPrinter; set => Set(ref _selectedPrinter, value); }
    public int Copies { get => _copies; set => Set(ref _copies, value); }

    public PageMode PageMode
    {
        get => _pageMode;
        set
        {
            if (!Set(ref _pageMode, value)) return;
            Raise(nameof(IsRange));
            Raise(nameof(FitEnabled));
            if (value != PageMode.All) Fit = false;
        }
    }
    public bool IsRange => _pageMode == PageMode.Range;
    public bool FitEnabled => _pageMode == PageMode.All;
    public string FromText { get => _fromText; set => Set(ref _fromText, value); }
    public string ToText { get => _toText; set => Set(ref _toText, value); }
    public bool Fit { get => _fit; set => Set(ref _fit, value); }

    public bool Busy
    {
        get => _busy;
        private set
        {
            if (!Set(ref _busy, value)) return;
            Raise(nameof(Idle));
            CommandManager.InvalidateRequerySuggested();
        }
    }
    public bool Idle => !_busy;
    public int Progress { get => _progress; private set => Set(ref _progress, value); }
    public int ProgressMax { get => _progressMax; private set => Set(ref _progressMax, value); }
    public string Status { get => _status; private set => Set(ref _status, value); }
    public string LogText => _log.ToString();

    public async Task InitializeAsync()
    {
        Status = "Yazıcılar yükleniyor...";
        try
        {
            var saved = _savedPrinter;
            var (items, selected) = await Task.Run(() =>
                PrinterList.Build(WindowsPrinters.Installed(), PrinterList.ReadDevicePort, WindowsPrinters.DefaultName(), saved));
            Printers.Clear();
            foreach (var p in items) Printers.Add(p);
            SelectedPrinter = selected >= 0 ? Printers[selected] : null;
            Status = "Klasörü, yazıcıyı ve sayfaları seçin. İşler doğrudan kuyruğa gider.";
            await RefreshFilesAsync();
        }
        catch (Exception ex)
        {
            Status = ex.Message;
        }
    }

    private async Task RefreshFilesAsync()
    {
        var folder = _folder.Trim();
        FileCount = "Klasör taranıyor...";
        var (files, text) = await Task.Run(() => ScanFolder(folder));
        if (folder != _folder.Trim()) return;
        _files = files;
        FileCount = text;
    }

    private static (List<string> Files, string Text) ScanFolder(string folder)
    {
        try
        {
            var files = FileCollector.Collect(folder);
            if (!Directory.Exists(folder)) return (files, string.IsNullOrEmpty(folder) ? "Klasör seçilmedi" : "Klasör bulunamadı");
            return (files, FileCollector.Summary(files));
        }
        catch
        {
            return (new List<string>(), "Klasör okunamadı");
        }
    }

    private void DoBrowse()
    {
        var dialog = new Microsoft.Win32.OpenFolderDialog { Title = "Yazdırılacak Excel veya Word dosyalarının klasörünü seçin" };
        if (Directory.Exists(_folder)) dialog.InitialDirectory = _folder;
        if (dialog.ShowDialog() == true) Folder = dialog.FolderName;
    }

    private bool TryGetPages(out PageOptions pages, out string? error)
    {
        int from = 1, to = 1;
        error = null;
        if (_pageMode == PageMode.Range &&
            (!PageOptions.TryParsePage(_fromText, out from) || !PageOptions.TryParsePage(_toText, out to)))
        {
            pages = new PageOptions(_pageMode, 1, 1, false);
            error = $"Sayfa numaraları {PageOptions.MinPage} ile {PageOptions.MaxPage} arasında olmalıdır.";
            return false;
        }
        if (_pageMode != PageMode.Range)
        {
            if (!PageOptions.TryParsePage(_fromText, out from)) from = 1;
            if (!PageOptions.TryParsePage(_toText, out to)) to = 1;
        }
        pages = new PageOptions(_pageMode, from, to, _fit);
        error = pages.Validate();
        return error == null;
    }

    private void BeginPrint(PrintScope scope)
    {
        if (Busy) return;
        var scan = ScanFolder(_folder.Trim());
        _files = scan.Files;
        FileCount = scan.Text;

        var printer = SelectedPrinter?.Name ?? "";
        if (string.IsNullOrEmpty(printer))
        {
            Dialogs.Info(AppTitle, "Listeden bir yazıcı seçin.");
            return;
        }
        if (!TryGetPages(out var pages, out var error))
        {
            Dialogs.Info(AppTitle, error!);
            return;
        }

        List<string> files;
        string title;
        string question;
        if (scope == PrintScope.Retry)
        {
            files = _failed.Where(File.Exists).ToList();
            title = "Hatalı dosyalar";
            question = files.Count + " hatalı dosya yeniden gönderilsin mi?\n\nYazıcı: " + printer + "\n" + pages.Description;
        }
        else if (scope == PrintScope.One)
        {
            if (_files.Count == 0)
            {
                Dialogs.Info(AppTitle, "Klasörde Excel veya Word dosyası yok.");
                return;
            }
            files = new List<string> { _files[0] };
            title = "Deneme";
            question = "Deneme için yalnızca şu dosya yazdırılsın mı?\n\n" + Path.GetFileName(files[0]) + "\n\nYazıcı: " + printer + "\n" + pages.Description;
        }
        else
        {
            files = new List<string>(_files);
            title = "Tüm klasör";
            question = files.Count + " dosya yazdırılacak.\nYazıcı: " + printer + "\nKopya: " + _copies + "\n" + pages.Description;
        }

        if (files.Count == 0)
        {
            Dialogs.Info(AppTitle, "Yazdırılacak dosya yok.");
            return;
        }
        if (!Dialogs.Confirm("Yazdırma onayı", question, "Yazdır")) return;

        SaveSettings(printer);
        StartRun(files, printer, _copies, pages, title);
    }

    private void SaveSettings(string printer)
    {
        PageOptions.TryParsePage(_fromText, out var from);
        PageOptions.TryParsePage(_toText, out var to);
        try
        {
            SettingsStore.Save(_settingsPath, new AppSettings
            {
                Folder = _folder.Trim(),
                Printer = printer,
                Pages = PageOptions.ToKey(_pageMode),
                From = from,
                To = to,
                Copies = _copies,
                Fit = _fit,
            });
        }
        catch { }
    }

    private void StartRun(List<string> files, string printer, int copies, PageOptions pages, string title)
    {
        Busy = true;
        _cancel = false;
        _failed.Clear();
        ProgressMax = files.Count;
        Progress = 0;
        _printLog = PrintLog.CreateNew(DateTime.Now);
        var log = _printLog;
        Log(title + " başladı. Yazıcı: " + printer + "  Kopya: " + copies + "  " + pages.Description, "BILGI");

        var worker = new Thread(() =>
        {
            var originalDefault = WindowsPrinters.DefaultName();
            BatchResult result;
            try
            {
                var batch = new BatchPrinter
                {
                    Log = Log,
                    Status = s => _ui.BeginInvoke(() => Status = s),
                    Progress = p => _ui.BeginInvoke(() => Progress = Math.Min(p, ProgressMax)),
                    IsCancelled = () => _cancel,
                };
                result = batch.Run(files, printer, copies, pages, () => new OfficeSession());
            }
            catch (Exception ex)
            {
                result = new BatchResult { FatalError = ex.Message, Cancelled = _cancel };
            }
            finally
            {
                WindowsPrinters.RestoreDefault(originalDefault);
            }
            _ui.BeginInvoke(() => Finish(result, log.Path));
        })
        { IsBackground = true, Name = "CryptonPrinterTool.Print" };
        worker.SetApartmentState(ApartmentState.STA);
        worker.Start();
    }

    private void Finish(BatchResult result, string logPath)
    {
        _failed.AddRange(result.Failed);
        Busy = false;
        Status = result.Summary;
        Log(result.Summary, "BILGI");
        if (_closeWhenDone)
        {
            CloseRequested?.Invoke(this, EventArgs.Empty);
            return;
        }
        if (result.FatalError != null) Dialogs.Info("Yazdırma başlamadı", result.FatalError, error: true);
        Dialogs.Info(AppTitle, result.Summary + "\n\nGünlük: " + logPath, error: result.Failed.Count > 0);
    }

    private void RequestStop()
    {
        _cancel = true;
        Status = "Durduruluyor. Şu anki dosya bitince duracak...";
    }

    /// <summary>Pencere kapatılırken çağrılır; iş sürüyorsa durdurup bitince kapatır. Hemen kapanabiliyorsa true.</summary>
    public bool TryClose()
    {
        if (!Busy) return true;
        _cancel = true;
        _closeWhenDone = true;
        Status = "Durduruluyor. Şu anki dosya bitince kapanacak...";
        return false;
    }

    private void Log(string message, string level)
    {
        var line = PrintLog.FormatLine(DateTime.Now, level, message);
        _printLog?.Append(line);
        _ui.BeginInvoke(() =>
        {
            _log.AppendLine(line);
            Raise(nameof(LogText));
        });
    }
}
