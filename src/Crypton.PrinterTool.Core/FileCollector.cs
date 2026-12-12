namespace Crypton.PrinterTool.Core;

/// <summary>Klasördeki Excel ve Word dosyalarını bulur (Office kilit dosyaları "~$" atlanır).</summary>
public static class FileCollector
{
    public static bool IsExcel(string path)
    {
        var ext = Path.GetExtension(path).ToLowerInvariant();
        return ext == ".xlsx" || ext == ".xlsm" || ext == ".xls";
    }

    public static bool IsWord(string path)
    {
        var ext = Path.GetExtension(path).ToLowerInvariant();
        return ext == ".docx" || ext == ".docm" || ext == ".doc";
    }

    public static List<string> Collect(string? folder)
    {
        var list = new List<string>();
        if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder)) return list;
        foreach (var path in Directory.GetFiles(folder))
        {
            var name = Path.GetFileName(path);
            if (name.StartsWith("~$", StringComparison.Ordinal)) continue;
            if (IsExcel(path) || IsWord(path)) list.Add(path);
        }
        list.Sort((a, b) => string.Compare(Path.GetFileName(a), Path.GetFileName(b), StringComparison.CurrentCultureIgnoreCase));
        return list;
    }

    public static string Summary(IReadOnlyCollection<string> files) =>
        files.Count + " dosya (" + files.Count(IsExcel) + " Excel, " + files.Count(IsWord) + " Word)";
}
