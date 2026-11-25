using QuickExcel.Import;
using QuickExcel.Tests.Models;

namespace QuickExcel.Tests;

public class MultiSheetImportTests : IDisposable
{
    private readonly string _dir;

    public MultiSheetImportTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "quickexcel_multisheet_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_dir);
    }

    private string TempPath(string name = "book.xlsx") => Path.Combine(_dir, name);

    public void Dispose()
    {
        try { Directory.Delete(_dir, true); } catch { }
    }

    private static List<ExcelSheet> TwoSheets(IEnumerable<Employee> first, IEnumerable<Employee> second) =>
    [
        new ExcelSheet("研发", first.ToList()),
        new ExcelSheet("Sales", second.ToList()),
    ];

    private static List<Employee> Staff(int start, int count) =>
        Enumerable.Range(start, count)
            .Select(i => new Employee
            {
                Id = i,
                Name = "员工" + i,
                Department = "研发",
                Salary = 1000 + i,
                HireDate = new DateTime(2022, 1, 1),
                Active = true,
                Level = Level.Mid,
            })
            .ToList();

    [Fact]
    public void ImportAll_Imports_Every_Sheet()
    {
        var path = TempPath();
        Excel.SaveAs(path, TwoSheets(Staff(1, 2), Staff(7, 3)));

        var all = Excel.ImportAll<Employee>(path);

        Assert.Equal(2, all.Count);
        Assert.True(all.ContainsKey("研发"));
        Assert.True(all.ContainsKey("Sales"));
        Assert.False(all["研发"].HasErrors, string.Join("; ", all["研发"].Errors));
        Assert.False(all["Sales"].HasErrors, string.Join("; ", all["Sales"].Errors));
        Assert.Equal(new[] { 1, 2 }, all["研发"].Data.Select(e => e.Id));
        Assert.Equal(new[] { 7, 8, 9 }, all["Sales"].Data.Select(e => e.Id));
    }

    [Fact]
    public void ImportAll_Uses_CaseInsensitive_Keys_And_Does_Not_Mutate_Options()
    {
        var path = TempPath();
        Excel.SaveAs(path, TwoSheets(Staff(1, 1), Staff(2, 1)));
        var options = new ImportOptions { MaxRows = 1, SheetName = null };

        var all = Excel.ImportAll<Employee>(path, options);

        Assert.Null(options.SheetName); // per-sheet names never written back to the caller's options
        Assert.True(all.ContainsKey("sales")); // ResolveSheet is case-insensitive; keys match that
        Assert.All(all.Values, r => Assert.Equal(1, r.TotalRows)); // MaxRows carried into every sheet
    }

    [Fact]
    public void ImportAll_Reports_Validation_Errors_Per_Sheet()
    {
        var invalid = Staff(3, 1);
        invalid[0].Name = "";                 // [Required]
        invalid[0].Salary = -1;               // [Range]
        var path = TempPath();
        Excel.SaveAs(path, TwoSheets(Staff(1, 1), invalid));

        var all = Excel.ImportAll<Employee>(path);

        Assert.Empty(all["研发"].Errors);
        Assert.True(all["Sales"].HasErrors);
        Assert.Contains(all["Sales"].Errors, e => e.FieldName == nameof(Employee.Name));
        Assert.Contains(all["Sales"].Errors, e => e.FieldName == nameof(Employee.Salary));
        Assert.Equal(new[] { 2 }, all["Sales"].FailedRowNumbers()); // 1 = header, 2 = first data row
    }

    [Fact]
    public void ImportAll_From_NonSeekable_Stream_Reads_All_Sheets()
    {
        var bytes = Excel.GetAsByteArray(TwoSheets(Staff(1, 2), Staff(7, 1)));
        using var stream = new NonSeekableReadStream(bytes);

        Assert.Equal(new[] { "研发", "Sales" }, Excel.GetSheetNames(stream));
        stream.PositionRewind();

        var all = Excel.ImportAll<Employee>(stream);
        Assert.Equal(2, all.Count);
        Assert.Equal(2, all["研发"].Data.Count);
        Assert.Single(all["Sales"].Data);
    }

    [Fact]
    public async Task ImportAllAsync_Matches_Sync()
    {
        var path = TempPath();
        Excel.SaveAs(path, TwoSheets(Staff(1, 2), Staff(7, 3)));

        var all = await Excel.ImportAllAsync<Employee>(path);

        Assert.Equal(2, all.Count);
        Assert.Equal(3, all["Sales"].Data.Count);
    }

    [Fact]
    public void Stream_Overloads_Do_Not_Close_The_Callers_Stream()
    {
        var bytes = Excel.GetAsByteArray(TwoSheets(Staff(1, 1), Staff(2, 1)));
        using var stream = new MemoryStream(bytes);

        Excel.GetSheetNames(stream);
        Assert.True(stream.CanRead);
        Excel.Import<Employee>(stream);
        Assert.True(stream.CanRead);
        Excel.Query<Employee>(stream).ToList();
        Assert.True(stream.CanRead);
    }

    [Fact]
    public void ImportAll_With_ThrowOnError_Throws_On_Failing_Sheet()
    {
        var invalid = Staff(3, 1);
        invalid[0].Name = "";
        var path = TempPath();
        Excel.SaveAs(path, TwoSheets(Staff(1, 1), invalid));

        Assert.Throws<QuickExcelImportException>(() =>
            Excel.ImportAll<Employee>(path, new ImportOptions { ThrowOnError = true }));
    }

    /// <summary>Mimics an upload stream (network/request body) that cannot seek.</summary>
    private sealed class NonSeekableReadStream(byte[] data) : Stream
    {
        private readonly MemoryStream _inner = new(data);

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        // Test helper: discards the buffered source so the next call starts from the beginning again.
        public void PositionRewind() => _inner.Position = 0;

        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}
