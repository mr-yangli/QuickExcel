using QuickExcel.Tests.Models;

namespace QuickExcel.Tests;

public class AsyncIoTests : IDisposable
{
    private readonly string _dir = Path.Combine(Path.GetTempPath(), "quickexcel_async_" + Guid.NewGuid().ToString("N"));

    public AsyncIoTests() => Directory.CreateDirectory(_dir);

    public void Dispose() { try { Directory.Delete(_dir, true); } catch { } }

    private string TempPath(string name) => Path.Combine(_dir, name);

    private static byte[] Workbook() => Excel.GetAsByteArray(
        new Employee[]
        {
            new() { Id = 1, Name = "张三", Salary = 1000m },
            new() { Id = 2, Name = "李四", Salary = 2000m },
        });

    [Fact]
    public async Task ImportAsync_Uses_Asynchronous_Stream_IO_And_Leaves_Stream_Open()
    {
        using var stream = new AsyncTrackingStream(Workbook());

        var result = await Excel.ImportAsync<Employee>(stream);

        Assert.False(result.HasErrors);
        Assert.Equal([1, 2], result.Data.Select(e => e.Id));
        Assert.True(stream.AsyncReads > 0);
        Assert.True(stream.CanRead);
    }

    [Fact]
    public async Task ImportAsync_From_Path_Matches_Sync()
    {
        var path = TempPath("import.xlsx");
        File.WriteAllBytes(path, Workbook());

        var actual = await Excel.ImportAsync<Employee>(path);

        Assert.Equal(Excel.Import<Employee>(path).Data.Select(e => e.Id), actual.Data.Select(e => e.Id));
    }

    [Fact]
    public async Task ImportAllAsync_From_NonSeekable_Stream_Matches_Sync()
    {
        var bytes = Excel.GetAsByteArray(
            new ExcelSheet[]
            {
                new("First", new[] { new Employee { Id = 1, Name = "A", Salary = 1m } }),
                new("Second", new[] { new Employee { Id = 2, Name = "B", Salary = 2m } }),
            });
        using var stream = new AsyncTrackingStream(bytes) { Seekable = false };

        var result = await Excel.ImportAllAsync<Employee>(stream);

        Assert.Equal(2, result.Count);
        Assert.Equal(1, Assert.Single(result["First"].Data).Id);
        Assert.Equal(2, Assert.Single(result["Second"].Data).Id);
        Assert.True(stream.AsyncReads > 0);
        Assert.True(stream.CanRead);
    }

    [Fact]
    public async Task SaveAsByTemplateAsync_Uses_Asynchronous_Stream_IO_And_Leaves_Streams_Open()
    {
        var template = Excel.GetAsByteArray(new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "工号", ["B"] = "姓名" },
            new Dictionary<string, object?> { ["A"] = "{{items.Id}}", ["B"] = "{{items.Name}}" },
        }, new ExportOptions { PrintHeader = false });
        using var input = new AsyncTrackingStream(template);
        using var output = new AsyncTrackingStream();
        var value = new { items = new[] { new Employee { Id = 3, Name = "王五", Salary = 3m } } };

        await Excel.SaveAsByTemplateAsync(output, input, value);

        Assert.True(input.AsyncReads > 0);
        Assert.True(output.AsyncWrites > 0);
        output.Position = 0;
        var rows = Excel.Query(output, useHeaderRow: false).ToList();
        Assert.Equal(3, Convert.ToInt32(rows[1]["A"]));
        Assert.Equal("王五", rows[1]["B"]);
        Assert.True(input.CanRead);
        Assert.True(output.CanWrite);
    }

    [Fact]
    public async Task SaveAsByTemplateAsync_From_Paths_Produces_Readable_Workbook()
    {
        var templatePath = TempPath("template.xlsx");
        var outputPath = TempPath("output.xlsx");
        File.WriteAllBytes(templatePath, Excel.GetAsByteArray(new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "{{Title}}" },
        }, new ExportOptions { PrintHeader = false }));

        await Excel.SaveAsByTemplateAsync(outputPath, templatePath, new { Title = "季度报告" });

        var row = Assert.Single(Excel.Query(outputPath, useHeaderRow: false));
        Assert.Equal("季度报告", row["A"]);
    }

    private byte[] TemplateWithItems() => Excel.GetAsByteArray(
        new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "工号", ["B"] = "姓名" },
            new Dictionary<string, object?> { ["A"] = "{{items.Id}}", ["B"] = "{{items.Name}}" },
        },
        new ExportOptions { PrintHeader = false });

    private static object TemplateData() => new { items = new[] { new Employee { Id = 3, Name = "王五", Salary = 3m } } };

    [Fact]
    public async Task SaveAsByTemplateAsync_To_Output_Stream_From_Template_Path_Leaves_Output_Open()
    {
        var templatePath = TempPath("tpl.xlsx");
        File.WriteAllBytes(templatePath, TemplateWithItems());

        using var output = new MemoryStream();
        await Excel.SaveAsByTemplateAsync(output, templatePath, TemplateData());

        // 调用方拥有的输出流不得被库关闭（10.2.0 修的那格）
        Assert.True(output.CanWrite);
        output.Position = 0;
        var rows = Excel.Query(output, useHeaderRow: false).ToList();
        Assert.Equal("工号", rows[0]["A"]);
        Assert.Equal(3, Convert.ToInt32(rows[1]["A"]));
        Assert.Equal("王五", rows[1]["B"]);
    }

    [Fact]
    public async Task SaveAsByTemplateAsync_To_NonSeekable_Output_Stream_From_Template_Path()
    {
        var templatePath = TempPath("tpl.xlsx");
        File.WriteAllBytes(templatePath, TemplateWithItems());
        using var output = new AsyncTrackingStream { Seekable = false };

        await Excel.SaveAsByTemplateAsync(output, templatePath, TemplateData());

        Assert.True(output.AsyncWrites > 0);
        Assert.True(output.CanWrite);
        output.Seek(0, SeekOrigin.Begin);
        using var bytes = new MemoryStream();
        await output.CopyToAsync(bytes);
        var rows = Excel.Query(bytes, useHeaderRow: false).ToList();
        Assert.Equal("工号", rows[0]["A"]);
        Assert.Equal("王五", rows[1]["B"]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PreCanceled_Import_Throws_OperationCanceledException(bool fromPath)
    {
        var path = TempPath("cancel.xlsx");
        File.WriteAllBytes(path, Workbook());
        using var stream = new MemoryStream(Workbook());
        using var cts = new CancellationTokenSource();
        cts.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        {
            if (fromPath) await Excel.ImportAsync<Employee>(path, ct: cts.Token);
            else await Excel.ImportAsync<Employee>(stream, ct: cts.Token);
        });
    }

    [Fact]
    public async Task PreCanceled_Template_Export_Throws_OperationCanceledException()
    {
        using var template = new MemoryStream(Workbook());
        using var output = new MemoryStream();
        using var cts = new CancellationTokenSource();
        cts.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            Excel.SaveAsByTemplateAsync(output, template, new { }, ct: cts.Token));
    }

    private sealed class AsyncTrackingStream(byte[]? data = null) : Stream
    {
        private readonly MemoryStream _inner = data is null ? new() : new(data);
        private bool _seekable = true;
        public int AsyncReads { get; private set; }
        public int AsyncWrites { get; private set; }
        public bool Seekable { get => _seekable; set => _seekable = value; }
        public override bool CanRead => _inner.CanRead;
        public override bool CanSeek => _seekable;
        public override bool CanWrite => _inner.CanWrite;
        public override long Length => _seekable ? _inner.Length : throw new NotSupportedException();
        public override long Position
        {
            get => _seekable ? _inner.Position : throw new NotSupportedException();
            set
            {
                if (!_seekable) throw new NotSupportedException();
                _inner.Position = value;
            }
        }
        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override int Read(Span<byte> buffer) => _inner.Read(buffer);
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken ct)
        {
            AsyncReads++;
            return _inner.ReadAsync(buffer, offset, count, ct);
        }
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken ct = default)
        {
            AsyncReads++;
            return _inner.ReadAsync(buffer, ct);
        }
        public override void Write(byte[] buffer, int offset, int count) => _inner.Write(buffer, offset, count);
        public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken ct)
        {
            AsyncWrites++;
            return _inner.WriteAsync(buffer, offset, count, ct);
        }
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken ct = default)
        {
            AsyncWrites++;
            return _inner.WriteAsync(buffer, ct);
        }
        public override void Flush() => _inner.Flush();
        public override Task FlushAsync(CancellationToken ct) => _inner.FlushAsync(ct);
        public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
        public override void SetLength(long value) => _inner.SetLength(value);
        protected override void Dispose(bool disposing) { if (disposing) _inner.Dispose(); base.Dispose(disposing); }
    }
}
