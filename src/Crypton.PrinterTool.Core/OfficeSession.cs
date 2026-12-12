#nullable disable
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace Crypton.PrinterTool.Core;

public interface IPrintSession : IDisposable
{
    void StartExcel(string printer);
    void StartWord(string printer);
    void RestartFailed(bool excel, string printer);
    void PrintExcel(string path, bool allPages, int from, int to, int copies, bool fit);
    void PrintWord(string path, bool allPages, int from, int to, int copies);
}

/// <summary>
/// Excel ve Word'ü görünmez başlatıp dosyaları doğrudan yazıcı kuyruğuna gönderir.
/// Tüm COM nesneleri oluşturulduğu STA iş parçacığında kullanılmalıdır.
/// Yalnızca bu oturumun başlattığı Office süreçleri kapatılır (kullanıcının açık Excel/Word'üne dokunulmaz).
/// </summary>
public sealed class OfficeSession : IPrintSession
{
    private dynamic _excel;
    private dynamic _word;
    private string _excelPrinter = "";
    private int _excelPid;
    private int _wordPid;
    private bool _ownExcel;
    private bool _ownWord;
    private static readonly object Missing = Type.Missing;

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    public void StartExcel(string printer)
    {
        StopExcel();
        Type excelType = Type.GetTypeFromProgID("Excel.Application");
        if (excelType == null) throw new InvalidOperationException("Bu bilgisayarda Microsoft Excel yüklü değil.");
        var before = ProcessIds("EXCEL");
        _excel = Activator.CreateInstance(excelType);
        _excel.Visible = false;
        _excel.DisplayAlerts = false;
        _excel.ScreenUpdating = false;
        _excel.EnableEvents = false;
        _excel.AskToUpdateLinks = false;
        try { _excel.AutomationSecurity = 3; } catch { }
        Thread.Sleep(400);
        _excelPid = OwnedProcessId("EXCEL", before, () => (int)_excel.Hwnd, out _ownExcel);
        _excelPrinter = BindExcelPrinter(printer);
    }

    public void StartWord(string printer)
    {
        StopWord();
        Type wordType = Type.GetTypeFromProgID("Word.Application");
        if (wordType == null) throw new InvalidOperationException("Bu bilgisayarda Microsoft Word yüklü değil.");
        var before = ProcessIds("WINWORD");
        _word = Activator.CreateInstance(wordType);
        _word.Visible = false;
        _word.DisplayAlerts = 0;
        try { _word.AutomationSecurity = 3; } catch { }
        Thread.Sleep(400);
        try { _wordPid = OwnedProcessId("WINWORD", before, () => (int)(IntPtr)_word.Hwnd, out _ownWord); }
        catch { _ownWord = false; }
        try { _word.ActivePrinter = printer; } catch { }
    }

    public void RestartFailed(bool excel, string printer)
    {
        if (excel) StartExcel(printer);
        else StartWord(printer);
    }

    public void PrintExcel(string path, bool allPages, int from, int to, int copies, bool fit)
    {
        if (_excel == null) throw new InvalidOperationException("Excel hazır değil.");
        dynamic workbook = null;
        try
        {
            workbook = _excel.Workbooks.Open(path, 0, true);
            if (fit) FitWorkbook(workbook);
            try
            {
                if ((string)_excel.ActivePrinter != _excelPrinter && !string.IsNullOrEmpty(_excelPrinter))
                    _excel.ActivePrinter = _excelPrinter;
            }
            catch { }
            if (allPages)
                workbook.PrintOut(Missing, Missing, copies, false, _excelPrinter, false, true);
            else
                workbook.PrintOut(from, to, copies, false, _excelPrinter, false, true);
            workbook.Close(false);
        }
        catch
        {
            try { if (workbook != null) workbook.Close(false); } catch { }
            throw;
        }
        finally
        {
            Release(workbook);
        }
    }

    public void PrintWord(string path, bool allPages, int from, int to, int copies)
    {
        if (_word == null) throw new InvalidOperationException("Word hazır değil.");
        dynamic document = null;
        try
        {
            document = _word.Documents.Open(path, false, true);
            if (allPages)
                document.PrintOut(false, false, 0, Missing, Missing, Missing, Missing, copies);
            else
                document.PrintOut(false, false, 3, Missing, from, to, Missing, copies);
            document.Close(false);
        }
        catch
        {
            try { if (document != null) document.Close(false); } catch { }
            throw;
        }
        finally
        {
            Release(document);
        }
    }

    public void Dispose()
    {
        StopExcel();
        StopWord();
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    private void FitWorkbook(dynamic workbook)
    {
        foreach (dynamic sheet in workbook.Worksheets)
        {
            try { _excel.PrintCommunication = false; } catch { }
            try
            {
                dynamic setup = sheet.PageSetup;
                setup.Zoom = false;
                setup.FitToPagesWide = 1;
                setup.FitToPagesTall = 1;
                Release(setup);
            }
            catch { }
            finally
            {
                try { _excel.PrintCommunication = true; } catch { }
                Release(sheet);
            }
        }
    }

    private string BindExcelPrinter(string printerName)
    {
        string current = "";
        try { current = (string)_excel.ActivePrinter; } catch { }
        var (portFirst, word) = ExcelPrinterString.ParseActivePrinter(current);
        var ports = ExcelPrinterString.CandidatePorts(PrinterList.ReadDevicePort(printerName));

        dynamic dummy = _excel.Workbooks.Add();
        try
        {
            foreach (string port in ports)
            {
                foreach (string attempt in ExcelPrinterString.Attempts(port, word, printerName, portFirst))
                {
                    try { _excel.ActivePrinter = attempt; }
                    catch { continue; }
                    string applied = "";
                    try { applied = (string)_excel.ActivePrinter; } catch { continue; }
                    if (ExcelPrinterString.PrinterMatches(applied, printerName, portFirst, word))
                        return applied;
                }
            }
        }
        finally
        {
            try { dummy.Close(false); } catch { }
            Release(dummy);
        }
        throw new InvalidOperationException("Excel bu yazıcıyı kabul etmedi: " + printerName);
    }

    private void StopExcel()
    {
        int pid = _ownExcel ? _excelPid : 0;
        if (_excel != null)
        {
            try { _excel.DisplayAlerts = false; } catch { }
            if (_ownExcel)
            {
                try
                {
                    foreach (dynamic workbook in _excel.Workbooks)
                    {
                        try { workbook.Close(false); } catch { }
                        Release(workbook);
                    }
                }
                catch { }
                try { _excel.Quit(); } catch { }
            }
            Release(_excel);
        }
        _excel = null;
        _excelPid = 0;
        _ownExcel = false;
        WaitOrKill(pid, "EXCEL");
    }

    private void StopWord()
    {
        int pid = _ownWord ? _wordPid : 0;
        if (_word != null)
        {
            try { _word.DisplayAlerts = 0; } catch { }
            if (_ownWord)
            {
                try
                {
                    foreach (dynamic document in _word.Documents)
                    {
                        try { document.Close(false); } catch { }
                        Release(document);
                    }
                }
                catch { }
                try { _word.Quit(); } catch { }
            }
            Release(_word);
        }
        _word = null;
        _wordPid = 0;
        _ownWord = false;
        WaitOrKill(pid, "WINWORD");
    }

    private static void WaitOrKill(int pid, string processName)
    {
        if (pid <= 0) return;
        var deadline = DateTime.UtcNow.AddSeconds(5);
        while (true)
        {
            Process proc;
            try { proc = Process.GetProcessById(pid); } catch { return; }
            if (proc.HasExited) return;
            if (DateTime.UtcNow >= deadline)
            {
                if (string.Equals(proc.ProcessName, processName, StringComparison.OrdinalIgnoreCase))
                {
                    try { proc.Kill(); } catch { }
                }
                return;
            }
            Thread.Sleep(300);
        }
    }

    private static List<int> ProcessIds(string name)
    {
        var ids = new List<int>();
        foreach (var proc in Process.GetProcessesByName(name)) ids.Add(proc.Id);
        return ids;
    }

    private static int OwnedProcessId(string name, List<int> before, Func<int> hwndReader, out bool owned)
    {
        var after = ProcessIds(name);
        foreach (int id in after)
        {
            if (!before.Contains(id))
            {
                owned = true;
                return id;
            }
        }
        try
        {
            int hwnd = hwndReader();
            GetWindowThreadProcessId(new IntPtr(hwnd), out uint processId);
            if (!before.Contains((int)processId))
            {
                owned = true;
                return (int)processId;
            }
        }
        catch { }
        owned = false;
        return 0;
    }

    private static void Release(object com)
    {
        if (com == null) return;
        try { Marshal.ReleaseComObject(com); } catch { }
    }
}
