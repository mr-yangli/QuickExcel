# QuickExcel.Legacy 使用文档（.NET Framework 4.6.2）

**QuickExcel.Legacy** 是 QuickExcel 的 `legacy/net462` 分支产物：面向 **.NET Framework 4.6.2** 的高性能 Excel（`.xlsx`）导入导出库，全程流式读写（内存占用与行数无关）、内置 DataAnnotations 数据验证、单元格图片导入导出与模板填充。本文件同时也是 NuGet 包内 README。

> ① 只支持 `.xlsx`（OOXML），不支持老的 `.xls` 二进制格式与 CSV。
> ② 目标框架精确钉 `net462`，不走 netstandard2.0（4.6.1/4.6.2 是 netstandard2.0 的兼容坑区）。现代 .NET（net10/net11）请用主分支包 `QuickExcel`（11.x）。
> ③ 命名空间不变，仍是 `QuickExcel`，一行 `using QuickExcel;` 就够。

## 安装

```bash
dotnet add package QuickExcel.Legacy --version 5.3.0
```

或在 csproj 中写死版本号（写作时点为 `5.3.0`）：

```xml
<PackageReference Include="QuickExcel.Legacy" Version="5.3.0" />
```

依赖只有两个 BCL 补丁包：`System.Memory 4.5.5`（提供 `Span` / `Memory` / 范围运算符）和 `System.ValueTuple 4.5.0`（命名元组），没有第三方业务依赖，也不再引用 `Microsoft.Bcl.AsyncInterfaces` / `System.Threading.Tasks.Extensions`——避免老项目里这两个包多版本共存时抛 `0x80131040`。

> **老式 `packages.config` 项目**：NuGet 不会自动传递依赖，需要手动安装上面两个包；SDK 风格项目会自动传递。若用 `ExcelImage.Data.Span`，`System.Memory` 是必须的。

若刚推送的新版本安装不到，先清本机 NuGet 缓存：`dotnet nuget locals http-cache --clear`。

## 本分支与主分支的差异

- **无 `DateOnly` / `TimeOnly`**：这两个是 .NET 6+ 类型，4.6.2 宿主无法使用，相关序列化分支已移除；日期统一走 `DateTime`。
- **异步 API 保留但内部多为同步 I/O**：`ImportAsync` / `SaveAsAsync` / `SaveAsByTemplateAsync` 仍可照常 `await`，但 net462 的 `ZipArchive` 没有异步构造/收尾，内部 I/O 退化为同步，结果与同步版一致；`ExcelImage.FromFileAsync` 同步读盘，只在入口检查取消令牌。
- **输出流必须可寻址**：`SaveAsByTemplate` / `SaveAsByTemplateAsync` 写入的产物流要能 `Seek` 且能取 `Position`。net462 的 `ZipArchive` 在 `Create` 模式下逐条目回写大小（`ZipArchiveEntry.WriteLocalFileHeader` 读 `Stream.Position`），给它 `HttpResponse.OutputStream` 这类不可寻址流会抛 `NotSupportedException`——这是框架限制，主分支（net10.0/net11.0）才有不可寻址输出的能力。先写 `MemoryStream`/`FileStream` 再转发即可。
- 其余公开 API（方法签名、Options、Attribute）与主分支完全一致。

## 快速上手

### 导出

```csharp
using QuickExcel;

Excel.SaveAs("orders.xlsx", orderList, new ExportOptions
{
    SheetName = "订单",
    BoldHeader = true,
    FreezeHeaderRow = true,
});

byte[] bytes = Excel.GetAsByteArray(orderList);     // 内存产物（Web 下载用）
await Excel.SaveAsAsync("orders.xlsx", orderList);  // 异步 API（net462 内部为同步 I/O，见文首差异说明）
```

`value` 支持五种数据源（见[支持的数据源](#支持的数据源)）；传 `List<ExcelSheet>` 即多 Sheet 导出。

### 导入 + 验证

```csharp
using QuickExcel;
using System.ComponentModel.DataAnnotations;

public class Employee
{
    [ExcelColumn("工号", Order = 1)]
    [Required(ErrorMessage = "工号必填")]
    public int Id { get; set; }

    [ExcelColumn("姓名", Order = 2, Width = 18)]
    [Required]
    [StringLength(20, ErrorMessage = "姓名不能超过20字")]
    public string Name { get; set; } = "";

    [ExcelColumn("薪资", Order = 4)]
    [Range(0, 1_000_000, ErrorMessage = "薪资范围非法")]
    [ExcelFormat("#,##0.00")]
    public decimal Salary { get; set; }

    [ExcelColumn("部门", Aliases = new[] { "Dept", "所属部门" })]  // 表头别名
    public string? Department { get; set; }

    [ExcelIgnore]
    public string InternalCode { get; set; } = "hidden";
}

ImportResult<Employee> result = Excel.Import<Employee>("in.xlsx");
if (result.HasErrors)
    foreach (var e in result.Errors)
        Console.WriteLine($"第{e.RowNumber}行 {e.CellReference} [{e.Header}] {e.Message} ({e.Kind})");
```

验证基于 `System.ComponentModel.DataAnnotations`（`[Required]` / `[StringLength]` / `[Range]` / `[RegularExpression]` 等一切 `ValidationAttribute` 子类都生效），并支持 `IValidatableObject` 跨字段规则。**转换错误与验证错误合并不短路**：同一行的坏日期 + 缺失必填会一起报告，每条错误带行号、列名、单元格引用（如 `C12`）。

多 Sheet 工作簿可一次导入全部工作表，按表名取结果（键大小写不敏感）：

```csharp
Dictionary<string, ImportResult<Employee>> all = Excel.ImportAll<Employee>("in.xlsx");
foreach (var (sheet, result) in all)
    Console.WriteLine($"{sheet}: {result.Data.Count} 行，错误 {result.Errors.Count} 条");
```

### 模板填充

```csharp
Excel.SaveAsByTemplate("report.xlsx", "template.xlsx", new Dictionary<string, object?>
{
    ["Title"] = "季度报告",
    ["When"]  = DateTime.Now,
    ["items"] = orderList,                             // {{items.*}} 集合行展开
    ["logo"]  = ExcelImage.FromFile("logo.png"),       // {{@logo}} 图片占位
});
```

| 占位符 | 含义 |
|---|---|
| `{{Title}}` | 标量替换（独占一格时保留模板样式与原生类型） |
| `{{items.Name}}` | 集合行展开，逐元素克隆模板行（样式保留） |
| `{{@logo}}` | 图片占位符（`ExcelImage` / `byte[]` / `ImagePlaceholder`） |

---

## 多语言

库自身产生的消息（导入错误、`ImportError.ToString()`、异常、`DataAnnotations` 的 `DisplayName`）支持三种语言：**简体中文 / 繁体中文 / English**，默认简体中文。数据模型里自己写的 `ErrorMessage` 由调用方提供，不在此列。

```csharp
using QuickExcel;

ExcelStrings.Language = ExcelLanguage.English;          // 进程级，启动时设一次即可
// 或仅在当前异步流程内临时切换（随异步流程流动，离开作用域自动还原）：
using (ExcelStrings.UseLanguage(ExcelLanguage.TraditionalChinese))
{
    var result = Excel.Import<Employee>("in.xlsx");
    Console.WriteLine(result.TemplateErrors[0]);         // 繁体中文
}

ExcelStrings.Reset();                                   // 回到默认简体中文
```

| `ExcelLanguage` | 语言 | `ExcelStrings.DisplayName` |
| --- | --- | --- |
| `SimplifiedChinese`（默认） | 简体中文 | 简体中文 |
| `TraditionalChinese` | 繁體中文 | 繁體中文 |
| `English` | English | English |

`ExcelStrings.Available` 给出可选清单。语言只影响库生成的文字，不改变表头匹配、数字/日期解析等任何行为。

**net462 线的部署差异**：繁体与英文各是一颗附属程序集（`<输出目录>\zh-Hant\QuickExcel.resources.dll`、`<输出目录>\en\QuickExcel.resources.dll`），简体中文是编进主程序集的中性资源。附属程序集没随包部署时不报错——`ResourceManager` 回退到中性资源，也就是简体中文，不会漏出键名。主分支（net10.0/net11.0）同一套资源，无额外约束。

### 三条边界

- **错误对象的语言冻在产生它的那一刻**：`ImportError.Message` 与 `ToString()` 的包裹语用同一档语言，采集时是什么语言，之后一直是什么语言——切语言不会把一份既有的错误报告改成两种语言混排。要按当前语言重新出话，就重新导入。调用方自己 `new` 出来的 `ImportError` 没记语言，`ToString()` 跟随当前档。
- **BCL 供的那句话看宿主语言包**：属性没写 `ErrorMessage` 时，句子由 `System.ComponentModel.DataAnnotations` 给出。导入器会把线程 `CurrentUICulture` 对齐到所选语言再还原——本线实测装了简体中文语言包时出「Name 字段是必需的。」，切 `en` 出 `"The Name field is required."`；繁体要看装没装繁中语言包，没装就回落英文。类型自带全部文案时这道对齐整段跳过，不碰线程文化。要三语齐且不受宿主摆布，模型自带 `ErrorMessage`。
- **`UseLanguage` 的 scope 只能在同一异步流程内创建并释放**：底层是 `AsyncLocal`，值向下游子任务传播、不向父流程回收。在 A 里取 scope、跑到 B 里 Dispose，A 会永久停在覆盖语言上。

5.2.1 起源码重新带上这批资源层加固：culture 首用才解析并兜底，`(语言, 键)` 模式串走缓存，主程序集标注 `NeutralResourcesLanguage("zh-Hans")`，默认语言取词不再白跑一趟 satellite 查找。

---

## 导出

### 入口方法

| 方法 | 说明 |
| --- | --- |
| `Excel.SaveAs(string path, object value, ExportOptions? = null)` | 覆盖写文件；自动创建父目录 |
| `Excel.SaveAs(Stream stream, object value, ExportOptions? = null)` | 写入流 |
| `Excel.SaveAsAsync(string path, …)` / `SaveAsAsync(Stream, …)` | 异步 API（net462 内部同步 I/O） |
| `Excel.GetAsByteArray(object value, ExportOptions? = null)` | 返回 `byte[]` |
| `Excel.GetSheetNames(string path)` / `GetSheetNames(Stream)` | 列出工作表名 |

### 支持的数据源

`value` 参数为 `object`，支持：

| 数据源 | 列的来源 |
| --- | --- |
| `IEnumerable<T>`（POCO） | 公共可读属性/字段，按 `[ExcelColumn(Order)]` 排序 |
| `List<ExcelSheet>` / 单个 `ExcelSheet` | 多 Sheet；`new ExcelSheet("订单", rows)`，重名自动去重 |
| `IEnumerable<IDictionary<string, object>>` / `ExpandoObject` | **第一行的键集合**为列（空集合无法推断列，抛 `ArgumentException`） |
| `DataTable` | `DataColumns`（`DBNull` → 空单元格） |
| 其他任意 `IEnumerable` | 反射探测元素类型 |

### `ExportOptions`

| 属性 | 默认 | 说明 |
| --- | --- | --- |
| `SheetName` | `"Sheet1"` | 工作表名 |
| `PrintHeader` | `true` | 是否写表头行 |
| `BoldHeader` | `false` | 表头加粗 |
| `FreezeHeaderRow` | `false` | 冻结首行 |
| `StringStorage` | `Inline` | 字符串存储模式 |
| `CompressionLevel` | `Fastest` | zip 压缩档位 |
| `BufferSize` | 1 MiB | 写出缓冲 |

### 列特性（导出）

| 特性 | 作用 |
| --- | --- |
| `[ExcelColumn("列名")]` | 改列名；`Order` 排序（小的在前）；`Width` 列宽（Excel 字符单位）；`Format` 数字格式；`Bold` 整列加粗；`Align` 对齐（`Left/Center/Right`）；`Aliases` 导入时的表头别名；`Required` 必填 |
| `[ExcelColumnWidth(20)]` | 单独设列宽（优先级高于 `ExcelColumn.Width`） |
| `[ExcelFormat("#,##0.00")]` | 单独设数字格式（写入 numFmt，Excel 中真实生效） |
| `[ExcelIgnore]` | 排除该属性 |
| `[ExcelImage]` / `[ExcelImage(Width, Height)]` | 该列按图片导出（`ExcelImage` 类型成员可省略此特性） |

样式能力只有三维度：**加粗**（表头/整列）、**对齐**、**数字格式**，外加列宽与冻结首行。没有填充色、字体颜色、边框、斑马纹——样式是逐列的，不是逐单元格的。

### 值的序列化规则

| CLR 类型 | 单元格内容 |
| --- | --- |
| `null` / 空串 | 空单元格 |
| `bool` | 原生布尔（1/0） |
| 整数 / `decimal` / `float` / `double` | 数字（不变文化格式） |
| `DateTime` / `TimeSpan` | Excel 日期序列值 + 内置格式（午夜值按日期、其余按日期时间）；4.6.2 无 `DateOnly` / `TimeOnly` |
| `Guid` / `Uri` / 枚举（写名）/ 其他对象 | 文本 |
| `byte[]` | **Base64 文本**——要内嵌为图片请标 `[ExcelImage]` 或改用 `ExcelImage` 类型 |
| `ExcelImage` | 空单元格 + 浮动图片 |

## 导入与验证

### 两条读路径

| 方法 | 用途 |
| --- | --- |
| `Excel.Query(path, useHeaderRow = true, ImportOptions?)` | **流式动态行**：`IEnumerable<IDictionary<string, object?>>`，不验证、不建类型；`useHeaderRow=false` 时键为列字母 `"A"/"B"/…` |
| `Excel.Query<T>(path, ImportOptions?)` | **流式强类型**：懒枚举，边读边转；转换失败该成员落默认值、不报错 |
| `Excel.Import<T>(path, ImportOptions?)` | **完整导入 + DataAnnotations 验证**：返回 `ImportResult<T>` |
| `Excel.ImportAsync<T>(…)` | 异步 API（net462 内部同步 I/O） |
| `Excel.ImportAll<T>(path, ImportOptions?)` / `ImportAllAsync<T>(…)` | **一次导入全部工作表**：`Dictionary<string, ImportResult<T>>`，键为表名（大小写不敏感）；另有 Stream 重载 |
| `Excel.ImportByTemplate<T>(dataPath, templatePath, …)` | 表头以模板文件为准（取模板 `HeaderRowIndex` 行） |

`Query` / `Query<T>` 是同步 `IEnumerable`（前向流式），适合大文件逐行处理；`Import<T>` 一次性读全并验证。

### 多 Sheet 导入

`ImportAll<T>` 先列出全部工作表，再逐表调用 `Import<T>`：每张表拿到一份独立的 `ImportOptions` 副本，`SheetName` 自动设为该表名，调用方传入的选项对象不会被修改（`MaxRows` / `TrimStrings` 等其余设置对每张表照常生效）。每个 `ImportResult<T>` 的错误只属于对应表；`ThrowOnError = true` 时第一张出错的表仍会抛 `QuickExcelImportException`。Stream 重载会将不可寻址流缓冲一次，并在每次读表前回到流开头。

### `ImportOptions`

| 属性 | 默认 | 说明 |
| --- | --- | --- |
| `SheetName` | `null` | null = 第一个工作表 |
| `HeaderRowIndex` | `0` | 表头行号（0 基）；`-1` 自动探测第一个非空行 |
| `MatchHeadersByName` | `true` | 按表头名匹配列；否则按位置 |
| `ThrowOnError` | `false` | true = 首错即抛 `QuickExcelImportException`（在 `QuickExcel.Import` 命名空间，带 `Errors` 清单） |
| `MaxRows` | `0` | 最大数据行数，0 = 不限 |
| `TrimStrings` | `true` | 字符串去首尾空白 |
| `IncludeInvalidRowsInData` | `false` | true = 无效行也进 `Data`（配合错误清单定位） |
| `FillMergedCells` | `true` | 合并区左上角的值回填到区内每一行（导出不生成合并区） |

### `ImportResult<T>`

| 成员 | 说明 |
| --- | --- |
| `Data` | `List<T>`，有效行（默认不含无效行） |
| `Errors` | `List<ImportError>`：`RowNumber`（1 基工作表行号）、`FieldName`（属性名）、`Header`（表头名）、`ColumnIndex?`、`CellReference?`（如 `C12`）、`Message`、`Kind`（`Conversion` / `Validation`） |
| `TemplateErrors` | `List<string>`：表头级问题（如必填列整个缺失——这类错误不属于任何一行） |
| `Exception` | 整体性异常（文件损坏等） |
| `TotalRows` | 数据行总数（不含表头） |
| `HasErrors` | `Errors` / `TemplateErrors` / `Exception` 任一非空 |
| `FailedRowNumbers()` | 出错行号（去重升序） |

### 类型转换规则（导入）

- 整数：不变文化解析，容忍 `"1,234"` 与 `"1234.0"`；布尔文本 `true/1/yes/y` 与 `false/0/no/n`（大小写不敏感）
- `DateTime`：数字 → OADate；否则先 `TryParse`（当前文化 → 不变文化），再尝试常见格式（`yyyy-MM-dd`、`yyyy/MM/dd`、`yyyy-MM-dd HH:mm:ss` 等）；`DateTimeOffset` 由同一结果派生（4.6.2 无 `DateOnly`）
- 枚举：按名大小写不敏感解析；`Guid` / `Uri` 直接解析
- 图片目标（`ExcelImage` / `byte[]`）：接受图片对象、字节数组或 Base64 文本
- 失败 → `Conversion` 错误（`Import<T>` 报告；`Query<T>` 落默认值）

## 图片

```csharp
public class Photo
{
    [ExcelColumn("名称")] public string Name { get; set; } = "";

    [ExcelColumn("图片")]
    [ExcelImage(Width = 120)]              // 显式像素尺寸（缺省用图片原生尺寸）
    public ExcelImage? Pic { get; set; }   // 也支持 byte[]（需标 [ExcelImage]）
}

Excel.SaveAs("photos.xlsx", photos);           // 导出：浮动图片锚定到单元格，相同字节自动去重
var back = Excel.Import<Photo>("photos.xlsx"); // 导入：按锚点坐标回填 ExcelImage
```

- `ExcelImage`：`FromFile` / `FromFileAsync` / `FromStream` / `FromStreamAsync`，支持 `byte[]` 隐式转换；格式按魔数识别（PNG/JPEG/GIF/BMP/EMF/WMF/TIFF），尺寸从头解析，识别不出时用 `[ExcelImage(Width, Height)]`。4.6.2 下 `FromFileAsync` 为同步读盘 + 入口检查取消令牌，不能中途取消读取
- 导入兼容 WPS 的 `=DISPIMG()` 单元格图片（读取 `xl/cellimages.xml`）
- `AutoFitRow = true`（默认）自动加高图片所在行

## 模板

### 入口方法

| 方法 | 说明 |
| --- | --- |
| `Excel.SaveAsByTemplate(outputPath, templatePath, value, TemplateOptions?)` | 磁盘进出 |
| `Excel.SaveAsByTemplate(Stream output, Stream template, …)` | 流进出（模板流不可寻址会先缓冲） |
| `Excel.SaveAsByTemplate(Stream output, string templatePath, …)` | 模板来自文件，产物写流 |
| `Excel.SaveAsByTemplateAsync(…)` | 异步 API（net462 内部同步 I/O），形态与同步版一一对应：路径版 / `(Stream output, Stream template, …)` / `(Stream output, string templatePath, …)`；**输出流必须可寻址**（框架 `ZipArchive` 在 `Create` 模式会读 `Stream.Position`，不可寻址直接抛 `NotSupportedException`），流由调用方关闭 |
| `Excel.GetAsByteArrayByTemplate(templatePath, value, TemplateOptions?)` | 内存产物 |
| `Excel.ImportByTemplate<T>(dataPath, templatePath, ImportOptions?)` | 表头取自模板 |

`value`：`IDictionary<string, object?>`（含 `ExpandoObject`，键大小写不敏感）或任意对象（取 public 实例属性）。

### `TemplateOptions`

| 属性 | 默认 | 说明 |
| --- | --- | --- |
| `SheetName` | `null` | null = 第一个工作表 |
| `DateTimeFormat` | `"yyyy-MM-dd HH:mm:ss"` | 日期转文本格式；特殊值 `"serial"` 写 Excel 原生日期序列（保留真日期类型） |
| `DateOnlyFormat` | `"yyyy-MM-dd"` | 为与主分支 API 兼容保留；4.6.2 无 `DateOnly`，实际不生效 |
| `MergeColumns` | 空数组 | 集合展开块纵向合并的列字母（如 `new[] { "A" }`）；块内首行保留值，其余行留空并保留样式 |

### 语法细节

- `{{items.Field}}` 集合展开：**连续的模板行绑定同一集合名**构成一个块，逐元素克隆（样式保留）；空集合时整块行移除；一行里出现两个不同集合名抛 `QuickExcelTemplateException`
- `MergeColumns` 自动合并示例（每个餐次块展开为 N 行，A 列合并为一个餐次格）：

  ```csharp
  Excel.SaveAsByTemplate(output, template, new Dictionary<string, object?>
  {
      ["breakfast"] = new[] { new { Name = "窗口1" }, new { Name = "窗口2" } },
      ["lunch"]     = new[] { new { Name = "窗口1" }, new { Name = "窗口2" } },
  }, new TemplateOptions { MergeColumns = new[] { "A" } });
  ```

  合并后首行保留值，其余行该列为空并保留样式；模板里已有的合并区会随行号展开自动平移。
- `{{@img}}` 图片：锚定为浮动图片、原单元格清空；模板里已有的图片/Logo 会保留（合并而非替换）
- 无法解析的占位符输出**空单元格**；整格独占占位符保留模板样式与原生类型，与文字混排时按内联字符串处理

## 性能

100,000 行 × 7 列，BenchmarkDotNet 0.13.12 / MediumRun，宿主 .NET Framework 4.8（net462 程序集向前兼容运行）：

| 场景 | QuickExcel.Legacy | MiniExcel |
|---|---|---|
| 导出（Sync / Async） | **411.7 / 418.9 ms，214.8 MB 分配** | 619.9 ms，499.5 MB |
| 流式类型化导入（`Query<T>`） | **769.5 ms，141.1 MB** | 1,704.6 ms，1,609.3 MB |
| 模板填充（Sync / Async） | **459.3 / 470.5 ms，151.7 MB** | 2,074.6 ms，1,086.0 MB |

复现：在 `legacy/net462` 分支执行 `dotnet run -c Release --project benchmarks/QuickExcel.Benchmarks`。

## 边界与常见问题

- **只支持 `.xlsx`**；老的 `.xls` 与 CSV 不支持（`ExcelType.Csv` 是占位，尚无实现）
- **模板展开只平移合并区**：`mergeCells` 的行号会随集合展开重新映射；`dataValidation` / `hyperlink` 等其余部件里引用行号的定义仍原样保留，展开区下方可能错位
- 字典/`ExpandoObject` 导出以**第一行的键**为列
- 目标类型需 `class + new()`；带参构造用 `Activator` 回退
- `byte[]` 默认按 Base64 文本导出，不是图片
- 样式没有颜色/边框/逐格样式；需要复杂排版先出数据再用 Excel/WPS 调
- `Query<T>` 静默容忍转换失败（落默认值）；需要错误定位请用 `Import<T>`

## 相关文档

- [QuickSql（ORM）使用文档](../../sql/docs/quicksql/README.md)
- [QuickWord 使用文档](../../word/docs/quickword-usage.md)

## License

MIT
