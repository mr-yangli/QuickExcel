using System.IO.Compression;
using System.Xml.Linq;
using QuickExcel.Internal.OpenXml;
using QuickExcel.Tests.Models;

namespace QuickExcel.Tests;

public class TemplateTests : IDisposable
{
    private static readonly byte[] Red = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAgAAAAGCAIAAABxZ0isAAAAEklEQVR4nGP8z4AdMOEQp4sEAJiFAQtsMIKbAAAAAElFTkSuQmCC");
    private static readonly byte[] Blue = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAwAAAAECAIAAAA1REndAAAAFElEQVR4nGNkYPjPQAgwEVRBVUUAk1MBB0ZRoqAAAAAASUVORK5CYII=");

    private readonly string _dir;
    public TemplateTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "quickexcel_tpl_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_dir);
    }
    private string TempPath(string n) => Path.Combine(_dir, n);
    public void Dispose() { try { Directory.Delete(_dir, true); } catch { } }

    // A template written by QuickExcel itself: placeholder strings are just cell values.
    private string MakeBasicTemplate()
    {
        var rows = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "报告：{{Title}}", ["B"] = "生成于 {{When}}", ["C"] = "" },
            new Dictionary<string, object?> { ["A"] = "工号", ["B"] = "姓名", ["C"] = "薪资" },
            new Dictionary<string, object?> { ["A"] = "{{items.Id}}", ["B"] = "{{items.Name}}", ["C"] = "{{items.Salary}}" },
        };
        var p = TempPath("template.xlsx");
        Excel.SaveAs(p, rows, new ExportOptions { PrintHeader = false });
        return p;
    }

    public sealed class Item { public int Id { get; set; } public string Name { get; set; } = ""; public decimal Salary { get; set; } }

    [Fact]
    public void Scalar_And_Collection_Expansion()
    {
        var tpl = MakeBasicTemplate();
        var outp = TempPath("report.xlsx");

        var value = new Dictionary<string, object?>
        {
            ["Title"] = "季度报告",
            ["When"] = new DateTime(2026, 9, 28, 10, 30, 0),
            ["items"] = new List<Item>
            {
                new() { Id = 1, Name = "张三", Salary = 1000.5m },
                new() { Id = 2, Name = "李四", Salary = 2000m },
                new() { Id = 3, Name = "王五", Salary = 3000.25m },
            },
        };

        Excel.SaveAsByTemplate(outp, tpl, value);

        var all = Excel.Query(outp, useHeaderRow: false).ToList();
        // rows: 1=title, 2=header, 3..5=expanded items
        Assert.Equal(5, all.Count);
        // rows: 1=title, 2=header, 3..5=items
        Assert.Equal("报告：季度报告", all[0]["A"]);
        Assert.Equal("工号", all[1]["A"]);
        Assert.Equal("张三", all[2]["B"]);
        Assert.Equal(2, Convert.ToInt32(all[3]["A"]));
        Assert.Equal(3000.25m, Convert.ToDecimal(all[4]["C"]));
    }

    [Fact]
    public async Task Empty_Sheet_Relationships_Are_Treated_As_Missing()
    {
        var tpl = MakeBasicTemplate();
        using (var zip = ZipFile.Open(tpl, ZipArchiveMode.Update))
        {
            using var entry = zip.CreateEntry("xl/worksheets/_rels/sheet1.xml.rels").Open();
            var bom = new byte[] { 0xEF, 0xBB, 0xBF, 0x0D, 0x0A };
            await entry.WriteAsync(bom, 0, bom.Length);
        }

        var outp = TempPath("empty_rels.xlsx");
        Excel.SaveAsByTemplate(outp, tpl, new Dictionary<string, object?>
        {
            ["Title"] = "空白关系文件",
            ["items"] = new List<Item> { new() { Id = 1, Name = "张三", Salary = 1000m } },
        });

        var rows = Excel.Query(outp, useHeaderRow: false).ToList();
        Assert.Equal(3, rows.Count);
        Assert.Equal("张三", rows[2]["B"]);
    }

    [Fact]
    public void Empty_Collection_Drops_Expansion_Rows()
    {
        var tpl = MakeBasicTemplate();
        var outp = TempPath("empty.xlsx");
        var value = new Dictionary<string, object?> { ["Title"] = "无", ["items"] = new List<Item>() };
        Excel.SaveAsByTemplate(outp, tpl, value);
        var all = Excel.Query(outp, useHeaderRow: false).ToList();
        Assert.Equal(2, all.Count); // title + header only
    }

    [Fact]
    public void POCO_Root_Works()
    {
        var tpl = MakeBasicTemplate();
        var outp = TempPath("poco.xlsx");
        var value = new Report
        {
            Title = "POCO 报告",
            items = new List<Item> { new() { Id = 7, Name = "赵六", Salary = 7m } }
        };
        Excel.SaveAsByTemplate(outp, tpl, value);
        var all = Excel.Query(outp, useHeaderRow: false).ToList();
        Assert.Equal(3, all.Count);
        Assert.Equal("赵六", all[2]["B"]);
    }

    public class Report
    {
        public string Title { get; set; } = "";
        public List<Item> items { get; set; } = new();
    }

    [Fact]
    public void ImagePlaceholder_Anchor_And_Media()
    {
        var tplRows = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "{{@logo}}", ["B"] = "公司徽标" },
            new Dictionary<string, object?> { ["A"] = "{{items.Name}}", ["B"] = "{{@items.Photo}}" },
        };
        var tpl = TempPath("img_template.xlsx");
        Excel.SaveAs(tpl, tplRows, new ExportOptions { PrintHeader = false });

        var outp = TempPath("img_out.xlsx");
        var value = new Dictionary<string, object?>
        {
            ["logo"] = new ExcelImage(Red),
            ["items"] = new List<PhotoRow>
            {
                new() { Name = "红图", Photo = new ExcelImage(Red) },   // same bytes as logo -> dedup
                new() { Name = "蓝图", Photo = new ExcelImage(Blue) },
            },
        };
        Excel.SaveAsByTemplate(outp, tpl, value);

        using (var zip = ZipFile.OpenRead(outp))
        {
            var media = zip.Entries.Where(e => e.FullName.StartsWith("xl/media/")).ToList();
            Assert.Equal(2, media.Count); // Red shared by logo+row1, Blue separate
            Assert.Contains(zip.Entries, e => e.FullName.StartsWith("xl/drawings/drawing"));
            Assert.NotNull(zip.GetEntry("xl/styles.xml"));
        }

        // read anchors back through the package reader
        using var fs = File.OpenRead(outp);
        using var pkg = XlsxPackageReader.Open(fs);
        var images = pkg.ReadImagesFor(new ImportOptions());
        Assert.Equal(3, images.Count);
        Assert.True(images.ContainsKey((0, 0))); // logo at A1 (zero-based)
        Assert.Equal(Red.Length, images[(0, 0)].Data.Length);
        Assert.Equal(Red.Length, images[(1, 1)].Data.Length);  // 红图 shares the logo's media part (dedup)
        Assert.Equal(Blue.Length, images[(2, 1)].Data.Length); // 蓝图 on the second expanded row
    }

    public class PhotoRow { public string Name { get; set; } = ""; public ExcelImage Photo { get; set; } = null!; }

    [Fact]
    public void ImportByTemplate_Uses_Template_Header_Layout()
    {
        // template: title row on 1, headers on 2 (HeaderRowIndex = 1)
        var tplRows = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "员工表（模板）", ["B"] = "", ["C"] = "", ["D"] = "", ["E"] = "", ["F"] = "", ["G"] = "" },
            new Dictionary<string, object?> { ["A"] = "工号", ["B"] = "姓名", ["C"] = "部门", ["D"] = "薪资", ["E"] = "入职日期", ["F"] = "在职", ["G"] = "职级" },
        };
        var tpl = TempPath("import_template.xlsx");
        Excel.SaveAs(tpl, tplRows, new ExportOptions { PrintHeader = false });

        // data file follows the same layout
        var dataRows = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "员工表（数据）", ["B"] = "", ["C"] = "", ["D"] = "", ["E"] = "", ["F"] = "", ["G"] = "" },
            new Dictionary<string, object?> { ["A"] = "工号", ["B"] = "姓名", ["C"] = "部门", ["D"] = "薪资", ["E"] = "入职日期", ["F"] = "在职", ["G"] = "职级" },
            new Dictionary<string, object?> { ["A"] = 1, ["B"] = "张三", ["C"] = "研发", ["D"] = 8000, ["E"] = new DateTime(2021, 5, 1), ["F"] = true, ["G"] = "Mid" },
            new Dictionary<string, object?> { ["A"] = 2, ["B"] = "李四", ["C"] = "市场", ["D"] = 9000, ["E"] = new DateTime(2022, 6, 1), ["F"] = false, ["G"] = "Senior" },
        };
        var data = TempPath("import_data.xlsx");
        Excel.SaveAs(data, dataRows, new ExportOptions { PrintHeader = false });

        var result = Excel.ImportByTemplate<Employee>(data, tpl, new ImportOptions { HeaderRowIndex = 1 });
        Assert.False(result.HasErrors);
        Assert.Equal(2, result.Data.Count);
        Assert.Equal("张三", result.Data[0].Name);
        Assert.Equal(9000m, result.Data[1].Salary);
    }

    [Fact]
    public void MultiRow_Collection_Block_Enumerates_Source_Once()
    {
        var tplRows = new List<Dictionary<string, object?>>
        {
            new() { ["A"] = "{{items.Id}}/{{items.Name}}" },
            new() { ["A"] = "{{items.Salary}}" },
        };
        var tpl = TempPath("single_pass_template.xlsx");
        Excel.SaveAs(tpl, tplRows, new ExportOptions { PrintHeader = false });

        var outp = TempPath("single_pass_out.xlsx");
        var items = new SinglePassEnumerable<Item>(new[]
        {
            new Item { Id = 1, Name = "A", Salary = 10m },
            new Item { Id = 2, Name = "B", Salary = 20m },
        });
        Excel.SaveAsByTemplate(outp, tpl, new Dictionary<string, object?> { ["items"] = items });

        var rows = Excel.Query(outp, useHeaderRow: false).ToList();
        Assert.Equal(new[] { "1/A", "10", "2/B", "20" }, rows.Select(r => r["A"]?.ToString()));
    }

    [Fact]
    public async Task Template_Export_Stops_Rendering_After_Cancellation()
    {
        var tplRows = new List<Dictionary<string, object?>>
        {
            new() { ["A"] = "{{items.Id}}" },
        };
        var tpl = TempPath("cancel_template.xlsx");
        Excel.SaveAs(tpl, tplRows, new ExportOptions { PrintHeader = false });

        using var cts = new CancellationTokenSource();
        int reads = 0;
        var items = new[] { new CancelOnRead(() => { reads++; cts.Cancel(); }), new CancelOnRead(() => { reads++; cts.Cancel(); }) };

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            Excel.SaveAsByTemplateAsync(TempPath("cancel_out.xlsx"), tpl,
                new Dictionary<string, object?> { ["items"] = items }, ct: cts.Token));

        Assert.Equal(1, reads);
    }

    private sealed class CancelOnRead(Action onRead)
    {
        public int Id
        {
            get
            {
                onRead();
                return 1;
            }
        }
    }

    private sealed class SinglePassEnumerable<T>(IEnumerable<T> source) : IEnumerable<T>
    {
        private bool _enumerated;

        public IEnumerator<T> GetEnumerator()
        {
            if (_enumerated)
                throw new InvalidOperationException("source was enumerated more than once");
            _enumerated = true;
            return source.GetEnumerator();
        }

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    [Fact]
    public void Template_Keeps_NonPlaceholder_Cells_And_Other_Sheets()
    {
        // two-sheet template; second sheet untouched content
        var sheet1 = new ExcelSheet("Sheet1", new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "{{Name}}", ["B"] = "固定文本" },
        });
        var sheet2 = new ExcelSheet("Sheet2", new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "参考数据" },
        });
        var tpl = TempPath("multi.xlsx");
        Excel.SaveAs(tpl, new List<ExcelSheet> { sheet1, sheet2 }, new ExportOptions { PrintHeader = false });

        var outp = TempPath("multi_out.xlsx");
        Excel.SaveAsByTemplate(outp, tpl, new Dictionary<string, object?> { ["Name"] = "替换值" },
            new TemplateOptions { SheetName = "Sheet1" });

        Assert.Equal(new[] { "Sheet1", "Sheet2" }, Excel.GetSheetNames(outp).ToArray());
        var rows = Excel.Query(outp, useHeaderRow: false).ToList();
        Assert.Equal("替换值", rows[0]["A"]);
        Assert.Equal("固定文本", rows[0]["B"]);
    }

    [Fact]
    public void MergeColumns_Merges_Each_Collection_Block_And_Keeps_First_Value()
    {
        var tplRows = new List<IDictionary<string, object?>>
        {
            new Dictionary<string, object?> { ["A"] = "餐次", ["B"] = "档口" },
            new Dictionary<string, object?> { ["A"] = "早餐", ["B"] = "{{breakfast.Name}}" },
            new Dictionary<string, object?> { ["A"] = "午餐", ["B"] = "{{lunch.Name}}" },
            new Dictionary<string, object?> { ["A"] = "晚餐", ["B"] = "{{dinner.Name}}" },
        };
        var tpl = TempPath("merge_cols_tpl.xlsx");
        Excel.SaveAs(tpl, tplRows, new ExportOptions { PrintHeader = false });

        object windows = new[] { "窗口1", "窗口2", "窗口3" }.Select(n => new { Name = n }).ToList();
        var outp = TempPath("merge_cols_out.xlsx");
        Excel.SaveAsByTemplate(outp, tpl, new Dictionary<string, object?>
        {
            ["breakfast"] = windows,
            ["lunch"] = windows,
            ["dinner"] = windows,
        }, new TemplateOptions { MergeColumns = new[] { "A" } });

        using (var zip = ZipFile.OpenRead(outp))
        {
            using var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
            string xml = reader.ReadToEnd().TrimStart('\uFEFF');
            Assert.True(xml.IndexOf('\uFEFF') < 0, $"unexpected BOM at char {xml.IndexOf('\uFEFF')}");
            Assert.DoesNotContain("dyDescent", xml);

            var doc = XDocument.Parse(xml);
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal(
                new[] { "A2:A4", "A5:A7", "A8:A10" },
                doc.Root!.Element(ns + "mergeCells")!
                    .Elements(ns + "mergeCell")
                    .Select(e => (string)e.Attribute("ref")!));
        }

        var raw = Excel.Query(outp, useHeaderRow: false,
            new ImportOptions { FillMergedCells = false }).ToList();
        Assert.Equal(10, raw.Count); // header + 3 meals * 3 windows
        Assert.Equal("早餐", raw[1]["A"]); // A2 top-left keeps the value
        Assert.True(!raw[2].TryGetValue("A", out var a3) || a3 is null); // A3 blanked under the merge
        Assert.Equal("窗口2", raw[2]["B"]);
        Assert.Equal("午餐", raw[4]["A"]);
        Assert.Equal("窗口1", raw[4]["B"]);
        Assert.True(!raw[5].TryGetValue("A", out var a6) || a6 is null);

        var filled = Excel.Query(outp, useHeaderRow: false).ToList();
        Assert.Equal("早餐", filled[2]["A"]); // FillMergedCells rehydrates the block
        Assert.Equal("晚餐", filled[8]["A"]);
    }

    [Fact]
    public void Existing_Merges_Shift_With_Expansion_And_Namespaced_Row_Attrs_Are_Dropped()
    {
        var tpl = BuildTemplateWithSheet("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                       xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">
              <sheetData>
                <row r="1" x14ac:dyDescent="0.15"><c r="A1" t="inlineStr"><is><t>标题</t></is></c><c r="B1" t="inlineStr"><is><t>说明</t></is></c></row>
                <row r="2"><c r="A2" t="inlineStr"><is><t>项目</t></is></c><c r="B2" t="inlineStr"><is><t>{{items.Name}}</t></is></c></row>
                <row r="3"><c r="A3" t="inlineStr"><is><t>合计</t></is></c><c r="B3" t="inlineStr"><is><t>完</t></is></c></row>
              </sheetData>
              <mergeCells count="2">
                <mergeCell ref="A1:B1"/>
                <mergeCell ref="A3:B3"/>
              </mergeCells>
            </worksheet>
            """, "merge_shift_tpl.xlsx");

        var outp = TempPath("merge_shift_out.xlsx");
        Excel.SaveAsByTemplate(outp, tpl, new Dictionary<string, object?>
        {
            ["items"] = new List<Item>
            {
                new() { Id = 1, Name = "甲", Salary = 1m },
                new() { Id = 2, Name = "乙", Salary = 2m },
            },
        });

        using var zip = ZipFile.OpenRead(outp);
        using var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
        string xml = reader.ReadToEnd();
        Assert.DoesNotContain("dyDescent", xml);
        var doc = XDocument.Parse(xml.TrimStart('\uFEFF'));
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        Assert.Equal(
            new[] { "A1:B1", "A4:B4" }, // footer moved from row 3 to row 4
            doc.Root!.Element(ns + "mergeCells")!
                .Elements(ns + "mergeCell")
                .Select(e => (string)e.Attribute("ref")!));
    }

    [Fact]
    public void Horizontal_Merge_On_Collection_Row_Is_Cloned_Per_Generated_Row()
    {
        var tpl = BuildTemplateWithSheet("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <sheetData>
                <row r="1"><c r="A1" t="inlineStr"><is><t>项</t></is></c><c r="B1" t="inlineStr"><is><t>{{items.Name}}</t></is></c><c r="C1" t="inlineStr"><is><t>备注</t></is></c></row>
              </sheetData>
              <mergeCells count="1">
                <mergeCell ref="A1:B1"/>
              </mergeCells>
            </worksheet>
            """, "merge_horizontal_tpl.xlsx");

        var outp = TempPath("merge_horizontal_out.xlsx");
        Excel.SaveAsByTemplate(outp, tpl, new Dictionary<string, object?>
        {
            ["items"] = new List<Item>
            {
                new() { Id = 1, Name = "甲", Salary = 1m },
                new() { Id = 2, Name = "乙", Salary = 2m },
            },
        });

        using var zip = ZipFile.OpenRead(outp);
        using var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
        var doc = XDocument.Parse(reader.ReadToEnd().TrimStart('\uFEFF'));
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        Assert.Equal(
            new[] { "A1:B1", "A2:B2" },
            doc.Root!.Element(ns + "mergeCells")!
                .Elements(ns + "mergeCell")
                .Select(e => (string)e.Attribute("ref")!));
    }

    [Fact]
    public void MergeColumns_Rejects_Invalid_Column_Name()
    {
        var tpl = MakeBasicTemplate();
        var ex = Assert.Throws<ArgumentException>(() =>
            Excel.SaveAsByTemplate(TempPath("bad_merge_col.xlsx"), tpl,
                new Dictionary<string, object?> { ["Title"] = "x", ["items"] = new List<Item>() },
                new TemplateOptions { MergeColumns = new[] { "1A" } }));
        Assert.Contains("MergeColumns", ex.Message);
    }

    private string BuildTemplateWithSheet(string sheetXml, string name)
    {
        var p = TempPath(name);
        using (var fs = File.Create(p))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            void Add(string ename, string content)
            {
                var e = zip.CreateEntry(ename);
                using var w = new StreamWriter(e.Open(), new System.Text.UTF8Encoding(false));
                w.Write(content);
            }

            Add("[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);
            Add("_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);
            Add("xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            Add("xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);
            Add("xl/worksheets/sheet1.xml", sheetXml);
        }
        return p;
    }
}
