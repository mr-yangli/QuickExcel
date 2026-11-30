using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Running;
using MiniExcelLibs;
using QuickExcel;

public sealed class Order
{
    public int Id { get; set; }
    public string? Customer { get; set; }
    public string? Product { get; set; }
    public decimal Amount { get; set; }
    public DateTime Created { get; set; }
    public bool Paid { get; set; }
    public string? Note { get; set; }
}

public static class Program
{
    public static void Main(string[] args) =>
        BenchmarkSwitcher.FromAssembly(typeof(Program).Assembly).Run(args);
}

public static class BenchmarkData
{
    public static List<Order> CreateOrders(int rows)
    {
        var data = new List<Order>(rows);
        var baseDate = new DateTime(2020, 1, 1);
        for (var i = 0; i < rows; i++)
        {
            data.Add(new Order
            {
                Id = i,
                Customer = $"客户{i % 997}",
                Product = $"产品-{i % 50}",
                Amount = i * 3.17m,
                Created = baseDate.AddDays(i % 3000),
                Paid = i % 2 == 0,
                Note = i % 7 == 0 ? "备注 & <特殊> 字符" : null,
            });
        }
        return data;
    }

    public static List<IDictionary<string, object?>> CreateTemplateRows() =>
    [
        new Dictionary<string, object?>
        {
            ["A"] = "标题 {{Title}}",
            ["B"] = "",
            ["C"] = "",
        },
        new Dictionary<string, object?>
        {
            ["A"] = "Id",
            ["B"] = "Customer",
            ["C"] = "Amount",
        },
        new Dictionary<string, object?>
        {
            ["A"] = "{{items.Id}}",
            ["B"] = "{{items.Customer}}",
            ["C"] = "{{items.Amount}}",
        },
    ];

    public static string CreateDirectory() =>
        Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), $"quickexcel_bdn_{Guid.NewGuid():N}")).FullName;

    public static void DeleteFile(string path)
    {
        if (File.Exists(path)) File.Delete(path);
    }

    public static long GetRowCount(string path)
    {
        long count = 0;
        foreach (var _ in Excel.Query(path, useHeaderRow: false)) count++;
        return count;
    }
}

[MemoryDiagnoser]
[MediumRunJob]
public class ExcelExportBenchmarks
{
    [Params(100_000)] public int Rows { get; set; }
    private List<Order> _data = [];
    private string _directory = "";
    private string _quickExcelPath = "";
    private string _miniExcelPath = "";

    [GlobalSetup]
    public void Setup()
    {
        _data = BenchmarkData.CreateOrders(Rows);
        _directory = BenchmarkData.CreateDirectory();
        _quickExcelPath = Path.Combine(_directory, "quickexcel.xlsx");
        _miniExcelPath = Path.Combine(_directory, "miniexcel.xlsx");
    }

    [GlobalCleanup]
    public void Cleanup()
    {
        BenchmarkData.DeleteFile(_quickExcelPath);
        BenchmarkData.DeleteFile(_miniExcelPath);
        if (Directory.Exists(_directory)) Directory.Delete(_directory);
    }

    [Benchmark(Baseline = true)]
    public void QuickExcel_Sync() => Excel.SaveAs(_quickExcelPath, _data);

    [Benchmark]
    public Task QuickExcel_Async() => Excel.SaveAsAsync(_quickExcelPath, _data);

    [Benchmark]
    public void MiniExcel_Sync() => MiniExcel.SaveAs(_miniExcelPath, _data, overwriteFile: true);
}

[MemoryDiagnoser]
[MediumRunJob]
public class ExcelQueryBenchmarks
{
    [Params(100_000)] public int Rows { get; set; }
    private string _directory = "";
    private string _path = "";

    [GlobalSetup]
    public void Setup()
    {
        _directory = BenchmarkData.CreateDirectory();
        _path = Path.Combine(_directory, "orders.xlsx");
        Excel.SaveAs(_path, BenchmarkData.CreateOrders(Rows));
    }

    [GlobalCleanup]
    public void Cleanup()
    {
        BenchmarkData.DeleteFile(_path);
        if (Directory.Exists(_directory)) Directory.Delete(_directory);
    }

    [Benchmark(Baseline = true)]
    public int QuickExcel_Sync()
    {
        var count = 0;
        foreach (var _ in Excel.Query<Order>(_path)) count++;
        return count;
    }

    [Benchmark]
    public int MiniExcel_Sync()
    {
        var count = 0;
        foreach (var _ in MiniExcel.Query<Order>(_path)) count++;
        return count;
    }
}

[MemoryDiagnoser]
[MediumRunJob]
public class ExcelTemplateBenchmarks
{
    [Params(100_000)] public int Rows { get; set; }
    private List<Order> _data = [];
    private object _values = new();
    private Dictionary<string, object> _miniExcelValues = [];
    private string _directory = "";
    private string _templatePath = "";
    private string _quickExcelPath = "";
    private string _miniExcelPath = "";

    [GlobalSetup]
    public void Setup()
    {
        _data = BenchmarkData.CreateOrders(Rows);
        _values = new { Title = "百万订单", items = _data };
        _miniExcelValues = new Dictionary<string, object>
        {
            ["Title"] = "百万订单",
            ["items"] = _data,
        };
        _directory = BenchmarkData.CreateDirectory();
        _templatePath = Path.Combine(_directory, "template.xlsx");
        _quickExcelPath = Path.Combine(_directory, "quickexcel.xlsx");
        _miniExcelPath = Path.Combine(_directory, "miniexcel.xlsx");
        MiniExcel.SaveAs(_templatePath, BenchmarkData.CreateTemplateRows(), printHeader: false);

        Excel.SaveAsByTemplate(_quickExcelPath, _templatePath, _values);
        MiniExcel.SaveAsByTemplate(_miniExcelPath, _templatePath, _miniExcelValues);
        long quickExcelRows = BenchmarkData.GetRowCount(_quickExcelPath);
        long miniExcelRows = BenchmarkData.GetRowCount(_miniExcelPath);
        if (quickExcelRows != Rows + 2 || miniExcelRows != Rows + 2)
            throw new InvalidOperationException(
                $"Template output row mismatch: QuickExcel={quickExcelRows}, MiniExcel={miniExcelRows}, expected={Rows + 2}.");
    }

    [GlobalCleanup]
    public void Cleanup()
    {
        BenchmarkData.DeleteFile(_templatePath);
        BenchmarkData.DeleteFile(_quickExcelPath);
        BenchmarkData.DeleteFile(_miniExcelPath);
        if (Directory.Exists(_directory)) Directory.Delete(_directory);
    }

    [Benchmark(Baseline = true)]
    public void QuickExcel_Sync() => Excel.SaveAsByTemplate(_quickExcelPath, _templatePath, _values);

    [Benchmark]
    public Task QuickExcel_Async() => Excel.SaveAsByTemplateAsync(_quickExcelPath, _templatePath, _values);

    [Benchmark]
    public void MiniExcel_Sync() => MiniExcel.SaveAsByTemplate(
        _miniExcelPath,
        _templatePath,
        _miniExcelValues);
}
