using Crypton.PrinterTool.Core;

namespace Crypton.PrinterTool.Tests;

// Yalnızca saf mantık test edilir; gerçek yazdırma yapılmaz, Office gerekmez.

public sealed class TempDir : IDisposable
{
    public string Path { get; } = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "cpt-test-" + Guid.NewGuid().ToString("N"));
    public TempDir() => Directory.CreateDirectory(Path);
    public string File(string name, string content = "x")
    {
        var p = System.IO.Path.Combine(Path, name);
        System.IO.File.WriteAllText(p, content);
        return p;
    }
    public void Dispose() { try { Directory.Delete(Path, true); } catch { } }
}

public class FileCollectorTests
{
    [Theory]
    [InlineData("a.xlsx", true)] [InlineData("a.XLSM", true)] [InlineData("a.xls", true)]
    [InlineData("a.docx", false)] [InlineData("a.csv", false)] [InlineData("a", false)]
    public void IsExcel(string name, bool expected) => Assert.Equal(expected, FileCollector.IsExcel(name));

    [Theory]
    [InlineData("a.docx", true)] [InlineData("a.DOCM", true)] [InlineData("a.doc", true)]
    [InlineData("a.xlsx", false)] [InlineData("a.pdf", false)] [InlineData("a.dotx", false)]
    public void IsWord(string name, bool expected) => Assert.Equal(expected, FileCollector.IsWord(name));

    [Fact]
    public void Collect_FiltersSkipsLockFilesAndSorts()
    {
        using var d = new TempDir();
        d.File("b.docx"); d.File("A.xlsx"); d.File("~$A.xlsx"); d.File("c.pdf"); d.File("ç.xls"); d.File("notes.txt");
        Directory.CreateDirectory(System.IO.Path.Combine(d.Path, "sub.xlsx"));
        var names = FileCollector.Collect(d.Path).Select(System.IO.Path.GetFileName).ToList();
        Assert.Equal(3, names.Count);
        Assert.DoesNotContain("~$A.xlsx", names);
        Assert.Equal(names.OrderBy(n => n, StringComparer.CurrentCultureIgnoreCase).ToList(), names);
    }

    [Theory]
    [InlineData(null)] [InlineData("")] [InlineData("   ")] [InlineData(@"C:\definitely\missing\folder-xyz")]
    public void Collect_MissingFolder_Empty(string? folder) => Assert.Empty(FileCollector.Collect(folder));

    [Fact]
    public void Summary_Counts()
    {
        var files = new[] { "a.xlsx", "b.xls", "c.docx" };
        Assert.Equal("3 dosya (2 Excel, 1 Word)", FileCollector.Summary(files));
    }
}

public class PageOptionsTests
{
    [Fact]
    public void All_EffectiveValues()
    {
        var p = new PageOptions(PageMode.All, 3, 7, true);
        Assert.True(p.AllPages);
        Assert.True(p.EffectiveFit);
        Assert.Null(p.Validate());
        Assert.Equal("Tüm sayfalar, Excel tek A4'e sığdırılır", p.Description);
        Assert.Equal("Tüm sayfalar", (p with { Fit = false }).Description);
    }

    [Fact]
    public void First_ForcesPageOneAndNoFit()
    {
        var p = new PageOptions(PageMode.First, 5, 9, true);
        Assert.False(p.AllPages);
        Assert.Equal(1, p.EffectiveFrom);
        Assert.Equal(1, p.EffectiveTo);
        Assert.False(p.EffectiveFit);
        Assert.Equal("Yalnızca 1. sayfa", p.Description);
    }

    [Theory]
    [InlineData(1, 1, true)] [InlineData(2, 5, true)] [InlineData(500, 500, true)]
    [InlineData(5, 2, false)] [InlineData(0, 2, false)] [InlineData(1, 501, false)]
    public void Range_Validation(int from, int to, bool ok)
    {
        var p = new PageOptions(PageMode.Range, from, to, false);
        Assert.Equal(ok, p.Validate() == null);
    }

    [Fact]
    public void Range_ReverseMessage() =>
        Assert.Equal("Bitiş sayfası, başlangıç sayfasından küçük olamaz.", new PageOptions(PageMode.Range, 5, 2, false).Validate());

    [Theory]
    [InlineData("1", true, 1)] [InlineData(" 42 ", true, 42)] [InlineData("500", true, 500)]
    [InlineData("0", false, 0)] [InlineData("501", false, 0)] [InlineData("-1", false, 0)]
    [InlineData("abc", false, 0)] [InlineData("", false, 0)] [InlineData(null, false, 0)] [InlineData("1.5", false, 0)]
    public void TryParsePage(string? text, bool ok, int value)
    {
        Assert.Equal(ok, PageOptions.TryParsePage(text, out var page));
        if (ok) Assert.Equal(value, page);
    }

    [Theory]
    [InlineData("all", PageMode.All)] [InlineData("first", PageMode.First)] [InlineData("range", PageMode.Range)]
    [InlineData(null, PageMode.All)] [InlineData("junk", PageMode.All)]
    public void ParseMode(string? key, PageMode mode) => Assert.Equal(mode, PageOptions.ParseMode(key));

    [Fact]
    public void ModeKeys_RoundTrip()
    {
        foreach (var m in Enum.GetValues<PageMode>()) Assert.Equal(m, PageOptions.ParseMode(PageOptions.ToKey(m)));
    }
}

public class PrinterListTests
{
    [Theory]
    [InlineData("winspool,Ne01:", "Ne01:")] [InlineData("winspool,nul:", "nul:")]
    [InlineData("a,b,USB001", "USB001")] [InlineData("Ne03:", "Ne03:")] [InlineData("", "")] [InlineData(null, "")]
    public void PortFromDevicesValue(string? raw, string port) => Assert.Equal(port, PrinterList.PortFromDevicesValue(raw));

    [Fact]
    public void Build_SkipsNul_MarksDefault_SelectsSaved()
    {
        var ports = new Dictionary<string, string> { ["OneNote"] = "nul:", ["B Printer"] = "Ne01:", ["a printer"] = "Ne02:", ["Fax"] = "Ne03:" };
        var (items, selected) = PrinterList.Build(ports.Keys, n => ports[n], "Fax", "B Printer   (varsayılan)");
        Assert.Equal(new[] { "a printer", "B Printer", "Fax" }, items.Select(i => i.Name));
        Assert.Equal("Fax   (varsayılan)", items[2].Display);
        Assert.Equal("B Printer", items[1].Display);
        Assert.Equal(1, selected);
    }

    [Fact]
    public void Build_FallsBackToDefault_WhenSavedMissing()
    {
        var (items, selected) = PrinterList.Build(new[] { "A", "B", "C" }, _ => "Ne00:", "c", "Gone");
        Assert.Equal(2, selected);
        Assert.True(items[2].IsDefault);
    }

    [Fact]
    public void Build_FirstWhenNoDefault_MinusOneWhenEmpty()
    {
        Assert.Equal(0, PrinterList.Build(new[] { "B", "A" }, _ => "", "", null).Selected);
        Assert.Equal(-1, PrinterList.Build(new[] { "X" }, _ => "NUL:", "X", "X").Selected);
    }
}

public class ExcelPrinterStringTests
{
    [Theory]
    [InlineData(@"\\srv\Printer on Ne01:", false, "on")]
    [InlineData("HP LaserJet auf Ne02:", false, "auf")]
    [InlineData("Ne03: üzerinde HP LaserJet", true, "üzerinde")]
    [InlineData("", false, "on")]
    [InlineData(null, false, "on")]
    [InlineData("garbage", false, "on")]
    public void ParseActivePrinter(string? current, bool portFirst, string word)
    {
        var r = ExcelPrinterString.ParseActivePrinter(current);
        Assert.Equal(portFirst, r.PortFirst);
        Assert.Equal(word, r.Word);
    }

    [Fact]
    public void CandidatePorts_KnownFirstNoDuplicates()
    {
        var ports = ExcelPrinterString.CandidatePorts("Ne05:");
        Assert.Equal("Ne05:", ports[0]);
        Assert.Equal(21, ports.Count);
        Assert.Equal(ports.Count, ports.Distinct().Count());
        Assert.Contains("Ne00:", ports);
        Assert.Contains("Ne20:", ports);
    }

    [Fact]
    public void CandidatePorts_NulOrCustomKnown()
    {
        Assert.Equal("Ne00:", ExcelPrinterString.CandidatePorts("nul:")[0]);
        Assert.Equal(21, ExcelPrinterString.CandidatePorts(null).Count);
        var usb = ExcelPrinterString.CandidatePorts("USB001");
        Assert.Equal("USB001", usb[0]);
        Assert.Equal(22, usb.Count);
    }

    [Fact]
    public void Attempts_Formats()
    {
        Assert.Equal(new[] { "P on Ne01:", "P on Ne01: " }, ExcelPrinterString.Attempts("Ne01:", "on", "P", false));
        Assert.Equal(new[] { "Ne01: üzerinde P ", "Ne01: üzerinde P" }, ExcelPrinterString.Attempts("Ne01:", "üzerinde", "P", true));
    }

    [Theory]
    [InlineData(@"\\srv\Grup Print on Ne01:", @"\\srv\Grup Print", false, "on", true)]
    [InlineData(@"\\srv\Grup Print on Ne01: ", @"\\srv\Grup Print", false, "on", true)]
    [InlineData(@"\\srv\Other on Ne01:", @"\\srv\Grup Print", false, "on", false)]
    [InlineData("Printer on the floor on Ne02:", "Printer on the floor", false, "on", true)]
    [InlineData("Ne02: üzerinde HP LaserJet", "HP LaserJet", true, "üzerinde", true)]
    [InlineData("Ne02: üzerinde HP LaserJet 2", "HP LaserJet", true, "üzerinde", false)]
    [InlineData("HP LaserJet", "HP LaserJet", false, "on", false)]
    [InlineData(null, "HP", false, "on", false)]
    [InlineData("hp on Ne01:", "HP", false, "on", false)]
    public void PrinterMatches(string? applied, string printer, bool portFirst, string word, bool expected) =>
        Assert.Equal(expected, ExcelPrinterString.PrinterMatches(applied, printer, portFirst, word));

    [Fact]
    public void Attempts_MatchThemselves()
    {
        foreach (var portFirst in new[] { false, true })
            foreach (var a in ExcelPrinterString.Attempts("Ne07:", "on", @"\\x\Y Z", portFirst))
                Assert.True(ExcelPrinterString.PrinterMatches(a, @"\\x\Y Z", portFirst, "on"));
    }
}

public class SettingsTests
{
    [Fact]
    public void SaveLoad_RoundTrip_TurkishAndBackslashes()
    {
        using var d = new TempDir();
        var path = System.IO.Path.Combine(d.Path, "sub", "ayar.json");
        var s = new AppSettings { Folder = @"\\srv\paylaşım\Çalışmalar", Printer = @"\\srv\Yazıcı", Pages = "range", From = 2, To = 4, Copies = 3, Fit = true };
        SettingsStore.Save(path, s);
        var json = File.ReadAllText(path);
        Assert.Contains("\"folder\"", json);
        Assert.Contains("Çalışmalar", json);
        var l = SettingsStore.Load(path);
        Assert.Equal(s.Folder, l.Folder);
        Assert.Equal(s.Printer, l.Printer);
        Assert.Equal("range", l.Pages);
        Assert.Equal(2, l.From);
        Assert.Equal(4, l.To);
        Assert.Equal(3, l.Copies);
        Assert.False(l.Fit);
    }

    [Fact]
    public void Load_LegacyFormat_PartialFields()
    {
        using var d = new TempDir();
        var path = d.File("ayar.json", "{\n    \"folder\":  \"C:\\\\Docs\",\n    \"printer\":  \"\\\\\\\\srv\\\\P   (varsayılan)\"\n}");
        var l = SettingsStore.Load(path);
        Assert.Equal(@"C:\Docs", l.Folder);
        Assert.Equal(@"\\srv\P", l.Printer);
        Assert.Equal("all", l.Pages);
        Assert.Equal(1, l.Copies);
    }

    [Fact]
    public void Load_InvalidValuesNormalized()
    {
        using var d = new TempDir();
        var path = d.File("ayar.json", "{\"pages\":\"weird\",\"from\":0,\"to\":900,\"copies\":9,\"fit\":true,\"folder\":null}");
        var l = SettingsStore.Load(path);
        Assert.Equal("all", l.Pages);
        Assert.Equal(1, l.From);
        Assert.Equal(1, l.To);
        Assert.Equal(1, l.Copies);
        Assert.True(l.Fit);
        Assert.Equal("", l.Folder);
    }

    [Fact]
    public void Load_MissingOrCorrupt_Defaults()
    {
        using var d = new TempDir();
        Assert.Equal("", SettingsStore.Load(System.IO.Path.Combine(d.Path, "none.json")).Folder);
        Assert.Equal("all", SettingsStore.Load(d.File("bad.json", "{not json")).Pages);
    }

    [Fact]
    public void DefaultPath_InAppData() =>
        Assert.EndsWith(System.IO.Path.Combine("CryptonPrinterTool", "ayar.json"), SettingsStore.DefaultPath);
}

public class PrintLogTests
{
    [Fact]
    public void FormatLine() =>
        Assert.Equal("09:05:03  OK     dosya.xlsx", PrintLog.FormatLine(new DateTime(2026, 1, 2, 9, 5, 3), "OK", "dosya.xlsx"));

    [Fact]
    public void NewPath_InLocalAppDataLogs()
    {
        var log = PrintLog.CreateNew(new DateTime(2026, 12, 12, 18, 1, 2));
        Assert.EndsWith(System.IO.Path.Combine("CryptonPrinterTool", "logs", "gunluk-20261212-180102.txt"), log.Path);
        Assert.StartsWith(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), log.Path);
    }
}

public class BatchPrinterTests
{
    private sealed class FakeSession : IPrintSession
    {
        public readonly List<string> Calls = new();
        public Func<string, int, bool> Fail = (_, _) => false;
        public bool ThrowOnStartExcel;
        private readonly Dictionary<string, int> _attempts = new();

        public void StartExcel(string p) { Calls.Add("StartExcel " + p); if (ThrowOnStartExcel) throw new InvalidOperationException("Excel yok"); }
        public void StartWord(string p) => Calls.Add("StartWord " + p);
        public void RestartFailed(bool excel, string p) => Calls.Add("Restart " + (excel ? "Excel" : "Word"));
        public void PrintExcel(string path, bool all, int from, int to, int copies, bool fit) => Print("X", path, $"{all},{from},{to},{copies},{fit}");
        public void PrintWord(string path, bool all, int from, int to, int copies) => Print("W", path, $"{all},{from},{to},{copies}");
        public void Dispose() => Calls.Add("Dispose");

        private void Print(string kind, string path, string args)
        {
            _attempts[path] = _attempts.GetValueOrDefault(path) + 1;
            Calls.Add($"{kind} {path} {args}");
            if (Fail(path, _attempts[path])) throw new Exception("kağıt sıkıştı");
        }
    }

    private static (BatchResult, List<string> log) Run(FakeSession s, IReadOnlyList<string> files, PageOptions pages, Func<bool>? cancel = null)
    {
        var log = new List<string>();
        var bp = new BatchPrinter { Log = (m, l) => log.Add(l + " " + m), IsCancelled = cancel ?? (() => false), RetryDelayMs = 0 };
        return (bp.Run(files, "P", 2, pages, () => s), log);
    }

    [Fact]
    public void PrintsAll_PassesArguments_StartsOnlyNeededApps()
    {
        var s = new FakeSession();
        var (r, _) = Run(s, new[] { "a.xlsx", "b.xls" }, new PageOptions(PageMode.All, 1, 1, true));
        Assert.Equal(2, r.Done);
        Assert.Empty(r.Failed);
        Assert.Contains("StartExcel P", s.Calls);
        Assert.DoesNotContain("StartWord P", s.Calls);
        Assert.Contains("X a.xlsx True,1,1,2,True", s.Calls);
        Assert.Equal("Dispose", s.Calls[^1]);
        Assert.Equal("Bitti. Gönderilen: 2    Hatalı: 0", r.Summary);
    }

    [Fact]
    public void RangeAndFirst_Arguments()
    {
        var s = new FakeSession();
        Run(s, new[] { "a.docx" }, new PageOptions(PageMode.Range, 2, 4, true));
        Assert.Contains("W a.docx False,2,4,2", s.Calls);
        var s2 = new FakeSession();
        Run(s2, new[] { "a.xlsx" }, new PageOptions(PageMode.First, 7, 9, true));
        Assert.Contains("X a.xlsx False,1,1,2,False", s2.Calls);
    }

    [Fact]
    public void RetriesOnceAfterRestart_ThenSucceeds()
    {
        var s = new FakeSession { Fail = (p, n) => p == "b.docx" && n == 1 };
        var (r, log) = Run(s, new[] { "a.xlsx", "b.docx" }, new PageOptions(PageMode.All, 1, 1, false));
        Assert.Equal(2, r.Done);
        Assert.Contains("Restart Word", s.Calls);
        Assert.Contains(log, l => l.StartsWith("UYARI b.docx  yeniden denenecek."));
    }

    [Fact]
    public void FailsTwice_RecordedAsFailed_ContinuesWithNext()
    {
        var s = new FakeSession { Fail = (p, _) => p == "a.xlsx" };
        var (r, log) = Run(s, new[] { "a.xlsx", "b.xlsx" }, new PageOptions(PageMode.All, 1, 1, false));
        Assert.Equal(1, r.Done);
        Assert.Equal(new[] { "a.xlsx" }, r.Failed);
        Assert.Single(s.Calls, c => c == "Restart Excel");
        Assert.Contains(log, l => l == "HATA a.xlsx  kağıt sıkıştı");
    }

    [Fact]
    public void Cancel_StopsBetweenFiles()
    {
        var s = new FakeSession();
        var count = 0;
        var (r, _) = Run(s, new[] { "a.xlsx", "b.xlsx", "c.xlsx" }, new PageOptions(PageMode.All, 1, 1, false),
            () => s.Calls.Count(c => c.StartsWith("X ")) >= 1 && ++count > 0);
        Assert.Equal(1, r.Done);
        Assert.True(r.Cancelled);
        Assert.StartsWith("Durduruldu.", r.Summary);
        Assert.Equal("Dispose", s.Calls[^1]);
    }

    [Fact]
    public void StartFailure_IsFatal_AndDisposes()
    {
        var s = new FakeSession { ThrowOnStartExcel = true };
        var (r, _) = Run(s, new[] { "a.xlsx" }, new PageOptions(PageMode.All, 1, 1, false));
        Assert.Equal("Excel yok", r.FatalError);
        Assert.Equal(0, r.Done);
        Assert.Contains("Dispose", s.Calls);
    }
}
