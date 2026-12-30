# QuickExcel.Legacy（.NET Framework 4.6.2）

本仓 `legacy/net462` 分支：高性能 .xlsx 流式导入导出，支持 DataAnnotations 验证、图片、模板填充。MIT 协议。

> 现代 .NET（net10.0 / net11.0）请用主分支包 `QuickExcel`（11.x）；本分支精确钉 `net462`，不走 netstandard2.0（4.6.1/4.6.2 是 netstandard2.0 的兼容坑区）。

## 安装

```bash
dotnet add package QuickExcel.Legacy --version 5.3.0
```

依赖仅 `System.Memory` 与 `System.ValueTuple` 两个 BCL 补丁包，不含第三方业务依赖，也不再引用 `Microsoft.Bcl.AsyncInterfaces` / `System.Threading.Tasks.Extensions`，避免老项目多版本程序集绑定冲突。命名空间仍是 `QuickExcel`，用 `using QuickExcel;` 即可。

> 老式 `packages.config` 项目需手动安装上述两个依赖包；SDK 风格项目自动传递。4.6.2 无 `DateOnly` / `TimeOnly`，异步 API 保留但内部 I/O 多为同步，详见[使用文档](docs/quickexcel-usage.md)。

## 快速上手

```csharp
using QuickExcel;

// 导出
Excel.SaveAs("orders.xlsx", orderList, new ExportOptions { BoldHeader = true, FreezeHeaderRow = true });

// 导入 + DataAnnotations 验证（错误合并不短路，行号/列名/单元格引用逐条定位）
ImportResult<Employee> result = Excel.Import<Employee>("in.xlsx");
if (result.HasErrors)
    foreach (var e in result.Errors)
        Console.WriteLine($"第{e.RowNumber}行 {e.CellReference} [{e.Header}] {e.Message}");

// 模板填充：{{标量}} / {{items.Field}} 集合行展开 / {{@img}} 图片占位
Excel.SaveAsByTemplate("report.xlsx", "template.xlsx", new Dictionary<string, object?>
{
    ["Title"] = "季度报告",
    ["items"] = orderList,
    ["logo"]  = ExcelImage.FromFile("logo.png"),
});
```

## 特性

- SAX 式写出 + 前向读取，内存与行数无关
- 图片列（`ExcelImage`）导出为浮动图片、导入按锚点回填，兼容 WPS `DISPIMG`；相同字节自动去重
- 库自产消息支持简体中文（默认）、繁體中文、English，可按进程或异步流程切换；附属资源缺席时回退简体中文
- 合并单元格导入自动回填（`FillMergedCells`）；多数据源（POCO / 字典 / ExpandoObject / DataTable / 多 Sheet，含 `ImportAll<T>` 一次导入全部工作表）
- 模板集合行展开支持 `TemplateOptions.MergeColumns` 按列纵向合并展开块，原有合并区随行号平移

## 构建与测试

```bash
dotnet build QuickExcel.slnx
dotnet test tests/QuickExcel.Tests/QuickExcel.Tests.csproj
```

## 文档

见 [docs/quickexcel-usage.md](docs/quickexcel-usage.md)。

版本改动见 [CHANGELOG.md](CHANGELOG.md)。

## License

MIT
