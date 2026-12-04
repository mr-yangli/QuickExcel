using System.Data;
using System.IO.Compression;
using System.Text.RegularExpressions;

namespace QuickExcel.Tests;

public sealed class ReviewRegressionTests : IDisposable
{
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "quickexcel_regression_" + Guid.NewGuid().ToString("N"));

    public ReviewRegressionTests() => Directory.CreateDirectory(_dir);

    public void Dispose()
    {
        try { Directory.Delete(_dir, true); } catch { }
    }

    private string PathOf(string name) => Path.Combine(_dir, name);

    public sealed class NumberRow
    {
        public long Id { get; set; }
        public decimal Amount { get; set; }
        public string Name { get; set; } = "";
    }

    public sealed class IntRow
    {
        public int Id { get; set; }
        public string Name { get; set; } = "";
    }

    public sealed class TimeRow
    {
        public TimeSpan Duration { get; set; }
    }

#if NET10_0_OR_GREATER
    public sealed class TimeOnlyRow
    {
        public TimeOnly Duration { get; set; }
    }
#endif

    public sealed class StringDateRow
    {
        public string When { get; set; } = "";
    }

    [Fact]
    public void DataTable_Export_Writes_Columns_And_Rows()
    {
        string path = PathOf("datatable.xlsx");
        var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Columns.Add("Name", typeof(string));
        table.Rows.Add(1, "A");
        table.Rows.Add(DBNull.Value, "B");

        Excel.SaveAs(path, table);

        var rows = Excel.Query(path).ToList();
        Assert.Equal(2, rows.Count);
        Assert.Equal(1d, rows[0]["Id"]);
        Assert.Equal("A", rows[0]["Name"]);
        Assert.Null(rows[1]["Id"]);
        Assert.Equal("B", rows[1]["Name"]);
    }

    [Fact]
    public void Large_Integer_And_Decimal_Roundtrip_Without_Precision_Loss()
    {
        const long expectedId = 9_007_199_254_740_993;
        const decimal expectedAmount = 12345678901234567890.123456789m;
        string path = PathOf("precision.xlsx");
        Excel.SaveAs(path, new[] { new NumberRow { Id = expectedId, Amount = expectedAmount, Name = "precision" } });

        var row = Assert.Single(Excel.Import<NumberRow>(path).Data);
        Assert.Equal(expectedId, row.Id);
        Assert.Equal(expectedAmount, row.Amount);
    }

    [Fact]
    public void Query_Typed_Blank_NonNullable_Value_Uses_Default()
    {
        string path = PathOf("blank.xlsx");
        Excel.SaveAs(path, new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Id"] = 1, ["Name"] = "A" },
            new Dictionary<string, object?> { ["Name"] = "B" },
        });

        var rows = Excel.Query<IntRow>(path).ToList();
        Assert.Equal(2, rows.Count);
        Assert.Equal(0, rows[1].Id);
    }

    [Fact]
    public void Query_Honors_HeaderRowIndex()
    {
        string path = PathOf("header.xlsx");
        Excel.SaveAs(path, new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "title", ["B"] = "" },
            new Dictionary<string, object?> { ["A"] = "Id", ["B"] = "Name" },
            new Dictionary<string, object?> { ["A"] = 7, ["B"] = "seven" },
        }, new ExportOptions { PrintHeader = false });

        var rows = Excel.Query(path, useHeaderRow: true,
            options: new ImportOptions { HeaderRowIndex = 1 }).ToList();

        var row = Assert.Single(rows);
        Assert.Equal(7d, row["Id"]);
        Assert.Equal("seven", row["Name"]);
    }

    [Fact]
    public void Query_Typed_Honors_HeaderRowIndex()
    {
        string path = PathOf("typed-header.xlsx");
        Excel.SaveAs(path, new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "title", ["B"] = "" },
            new Dictionary<string, object?> { ["A"] = "Id", ["B"] = "Name" },
            new Dictionary<string, object?> { ["A"] = 8, ["B"] = "eight" },
        }, new ExportOptions { PrintHeader = false });

        var row = Assert.Single(Excel.Query<IntRow>(path,
            new ImportOptions { HeaderRowIndex = 1 }));
        Assert.Equal(8, row.Id);
        Assert.Equal("eight", row.Name);
    }

    [Fact]
    public void HeaderRowIndex_Beyond_IntMax_Returns_No_Rows()
    {
        string path = PathOf("header-overflow.xlsx");
        Excel.SaveAs(path, new[] { new IntRow { Id = 1, Name = "A" } });

        var rows = Excel.Query(path, useHeaderRow: true,
            options: new ImportOptions { HeaderRowIndex = int.MaxValue }).ToList();

        Assert.Empty(rows);
    }

    [Fact]
    public void HeaderRowIndex_MinusOne_Auto_Detects_First_NonEmpty_Row()
    {
        string path = PathOf("auto-header.xlsx");
        Excel.SaveAs(path, new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "", ["B"] = "" },
            new Dictionary<string, object?> { ["A"] = "Id", ["B"] = "Name" },
            new Dictionary<string, object?> { ["A"] = 9, ["B"] = "nine" },
        }, new ExportOptions { PrintHeader = false });

        var result = Excel.Import<IntRow>(path, new ImportOptions { HeaderRowIndex = -1 });
        Assert.False(result.HasErrors);
        var row = Assert.Single(result.Data);
        Assert.Equal(9, row.Id);
        Assert.Equal("nine", row.Name);
    }

    [Fact]
    public void Overflow_Integer_Text_Reports_Conversion_Error()
    {
        string path = PathOf("overflow.xlsx");
        Excel.SaveAs(path, new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["Id"] = "2147483648.0", ["Name"] = "overflow" },
        });

        var result = Excel.Import<IntRow>(path);
        Assert.True(result.HasErrors);
        Assert.Contains(result.Errors, e => e.FieldName == nameof(IntRow.Id));
    }

    [Fact]
    public void Date_Cell_To_String_Uses_Display_Value_Not_Serial()
    {
        string path = PathOf("date-string.xlsx");
        var expected = new DateTime(2024, 1, 2, 3, 4, 5);
        Excel.SaveAs(path, new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["When"] = expected },
        });

        var row = Assert.Single(Excel.Import<StringDateRow>(path).Data);
        Assert.Equal(expected.ToString(), row.When);
    }

    [Fact]
    public void TimeSpan_Roundtrip_Preserves_Value()
    {
        string path = PathOf("timespan.xlsx");
        var expected = TimeSpan.FromHours(1.5);
        Excel.SaveAs(path, new[] { new TimeRow { Duration = expected } });

        var row = Assert.Single(Excel.Import<TimeRow>(path).Data);
        Assert.Equal(expected, row.Duration);
    }

#if NET10_0_OR_GREATER
    [Fact]
    public void TimeOnly_Roundtrip_Preserves_Value()
    {
        string path = PathOf("timeonly.xlsx");
        var expected = new TimeOnly(1, 30, 0);
        Excel.SaveAs(path, new[] { new TimeOnlyRow { Duration = expected } });

        var row = Assert.Single(Excel.Import<TimeOnlyRow>(path).Data);
        Assert.Equal(expected, row.Duration);
    }
#endif

    [Fact]
    public void TimeSpan_Uses_Duration_Number_Format()
    {
        byte[] bytes = Excel.GetAsByteArray(new[] { new TimeRow { Duration = TimeSpan.FromHours(26) } });
        using var zip = new ZipArchive(new MemoryStream(bytes));
        using var stream = zip.GetEntry("xl/styles.xml")!.Open();
        using var reader = new StreamReader(stream);
        string styles = reader.ReadToEnd();

        Assert.Contains("formatCode=\"[h]:mm:ss\"", styles);
        Assert.DoesNotContain("numFmtId=\"21\"", styles);
        Assert.DoesNotContain("numFmtId=\"22\"", styles);
    }
}
