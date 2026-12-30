# 更新日志

QuickExcel 各版本的变更，倒序排列（最新在上）。

> **口径**
> - 破坏性改动升主版本号，新增升次版本号，缺陷修复升修订号（与主分支同一套口径）。legacy 线的 4.x 起只做「服务 .NET Framework 4.x」的标识，主版本位仍按破坏性信号走：5.0.0 = 该线首个含破坏性变更的档位。
> - 定版时改节名为版本号并标「待发布」（`Directory.Build.props` 的 `<Version>` 与 `PackageReleaseNotes` 版本锚同步就位），上包那天把「待发布」换成日期。
> - 分档为 新增 / 变更 / 修复 / 移除；标 **破坏性** 的改动，消费方升级时要动代码。
> - 版本日期取该版本在 NuGet 上可还原之日，不是提交日。

## 5.3.0 — 2026-12-30（legacy/net462 分支）

### 新增

- **模板集合块按列纵向合并**：`TemplateOptions.MergeColumns` 接受列字母数组（如 `new[] { "A" }`）。集合行展开为多行时，同一展开块在指定列纵向合并：首行保留模板/占位符值，其余行写入空单元格（保留原样式），并生成对应的 `mergeCell` 区域；单行展开与非集合行不受影响。列名不是纯字母或超出 `XFD` 时抛本地化 `ArgumentException`（新增资源键 `InvalidMergeColumn`，三种语言齐备）。

### 修复

- **模板输出残留 BOM 文本节点**：流式拼接 `<sheetData>` 时 `XmlWriter` 默认写 UTF-8 BOM，导致 `</cols>` 与 `<sheetData>` 之间出现非法文本节点；现改为无 BOM 的 UTF-8 编码写出。
- **行/单元格命名空间扩展属性丢前缀**：`x14ac:dyDescent` 等带命名空间的属性此前只写 LocalName，现直接忽略，输出 XML 不再出现未声明前缀的孤立属性。
- **模板原有合并区随集合展开平移**：`<mergeCells>` 的行号按模板行→生成行的映射重算（展开区下方或跨展开行的合并区不再错位；集合行自身的横向合并按每个生成行克隆）；映射不到原行的合并引用会被丢弃。

## 5.2.1 — 2026-12-18（legacy/net462 分支）

### 修复

- **补回已发布 5.2.0 包的本地化加固**：`ExcelStrings` 恢复 culture 首用解析与失败兜底、`(语言, 键)` 模式串缓存、`NeutralResourcesLanguage("zh-Hans")`，并在 DataAnnotations 需要 BCL 默认文案时把当前 UI 文化对齐到所选语言后还原；类型自带全部 `ErrorMessage` 时跳过这道对齐。补 `TypeMetadata.HasBclSuppliedMessages` 作为跳过判定，避免无谓碰线程文化。

### 变更

- **发布口径纠正**：NuGet 上已存在的 `5.2.0` 包比当时提交源码多这批加固，本仓不重发同号；当前源码连同加固一并按 `5.2.1` 发布，避免消费方看到同版本不同内容。

## 5.2.0 — 2026-12-08（legacy/net462 分支）

### 新增

- **消息多语言**：新增 `ExcelLanguage`（`SimplifiedChinese` / `TraditionalChinese` / `English`）与 `ExcelStrings`（进程级 `Language`、`UseLanguage(...)` 异步流程内临时切换、`Reset()`）。库自产消息——导入定位错误/模板错误、异常、`ImportError.ToString()`、验证 `DisplayName`——三语可选，**默认简体中文**（原先为英文）。模型自带 `ErrorMessage` 仍由调用方提供。繁体与英文各是一颗附属程序集，缺席时回退到简体中文的中性资源。

### 变更

- **异常与错误文案不再硬编码**：`ExcelImage`、`SheetBuilder`、`ExcelImporter`、`TemplateEngine`、`XlsxPackageReader`、`ValueConverter` 与 `ImportError.ToString()` 全部改走 `ExcelStrings` 资源层。主分支的宿主 `CurrentUICulture` 对齐、culture 懒解析与模式串缓存未在本笔同步移植；本分支当前口径只追平主分支现有源码。

## 5.1.0 — 2026-12-04（legacy/net462 分支）

### 新增

- **`SaveAsByTemplateAsync(Stream output, string templatePath, object value, TemplateOptions? options = null, CancellationToken ct = default)`**：补齐 `(Stream, string)` 形态的异步位，此前该形态只有同步版。模板按路径异步打开、渲染结果写入调用方提供的流，流不由库关闭；同模板同数据下产物与同步版逐字节一致（实测包体同为 3400 字节）。

### 变更

- **明确输出流必须可寻址**：net462 的 `System.IO.Compression.ZipArchive` 在 `Create` 模式下会读 `Stream.Position`（`ZipArchiveEntry.WriteLocalFileHeader`），不可寻址的输出流直接抛 `NotSupportedException`。这是框架限制、非本库新增行为——同步版与既有 `(Stream, Stream)` 异步版同样如此，此前只是没有写明。主分支（net10.0/net11.0）无此限制，可直接写 `HttpResponse.Body`。

## 5.0.0 — 2026-12-04（legacy/net462 分支）

主分支 11.0.0 审查修复集的 net462 移植。模板多行集合块的展开顺序标 **破坏性**，按口径升主版本号。

### 修复

- **DataTable 导出恢复可用**：在序列枚举判定前单独处理 `DataTable`，避免文档已承诺的 `DataColumns`/`DBNull` 路径永远不可达。
- **数字精度不再先经 `double` 丢失**：worksheet 读取保留数字原文，`long`/`decimal`/整数按原文精确解析；字符串目标也保留原始数字文本。
- **`Query`/`Query<T>` 表头口径对齐**：统一尊重 `HeaderRowIndex`，并实现 `-1` 自动探测第一个非空行；`Import` 与模板表头读取共用同一逻辑，极端行号不再溢出。
- **空值转换不再崩溃**：空白单元格转换到非可空值类型时返回 `default(T)`，`Query<T>` 不再因反装箱 `null` 抛 `NullReferenceException`。
- **整数溢出不再静默截断**：`int` 文本回退转换增加范围检查与 `checked` 转换，越界报告 `Conversion` 错误。
- **`TimeSpan` 使用时间格式**：新增 `Duration` 单元格类别，映射到自定义 `[h]:mm:ss`，超过 24 小时不会回绕；同时保留序列号原文，确保 `TimeSpan` 往返与日期单元格转字符串不回归。
- **模板导出内存收敛**：生成行改为写入删除即关闭的临时文件，不再整页驻留 `MemoryStream`；多行集合块改为按项优先展开并共享同一遍数据源（**破坏性顺序变化**），支持单次枚举集合；渲染循环逐行检查取消令牌，大集合可及时停止。

## 4.0.3 — 2026-12-01（legacy/net462 分支）

### 变更

- **文档全面改为 legacy 口径**：`README.md` 与包内 README（`docs/quickexcel-usage.md`）改用 `QuickExcel.Legacy` 4.0.2+ 安装命令、标明 `net462` 精确目标与仅剩的两个 BCL 依赖、补充 `packages.config` 手动装依赖提示、移除 `DateOnly`/`TimeOnly` 与异步内部同步 I/O 的差异说明、性能表换成 net462 实测 BDN 数据。纯文档更新，代码与 4.0.2 一致。

## 4.0.2 — 2026-12-01（legacy/net462 分支）

### 修复

- **移除异步补丁包依赖**：不再引用 `Microsoft.Bcl.AsyncInterfaces` / `System.Threading.Tasks.Extensions`；库内所有 `IAsyncDisposable` / `await using` / `ValueTask` 改为 `IDisposable` / `using` / `Task`。修复消费方项目同时存在该包 1.x/9.x/11.x 等其他版本时，4.6.2 不做程序集版本统一而抛 `0x80131040`（"找到的程序集清单定义与程序集引用不匹配"）的问题。包依赖仅剩 `System.Memory` 与 `System.ValueTuple`。

## 4.0.1 — 2026-12-01（legacy/net462 分支）

> 4.0.0 首推后 nuget.org 索引/验证延迟约 20 分钟，误判为未放出，期间按家规升修订号重发；4.0.1 修正了包内 repository commit（指向本分支提交），两档均已 Listed，消费方默认取最新 4.0.1。

## 4.0.0 — 2026-12-01

本分支独立服务于 .NET Framework 4.6.2，包名 `QuickExcel.Legacy`，与主分支 `QuickExcel` 10.x 并存、互不覆盖。

### 新增

- **net462 兼容档**：TFM 从 `net10.0;net11.0` 改为 `net462`，精确钉宿主版本；不走 netstandard2.0（4.6.1/4.6.2 是 netstandard2.0 的兼容坑区，facade / bindingRedirect / 缺方法）。引用程序集由 `Microsoft.NETFramework.ReferenceAssemblies` 提供，构建机不必安装 Developer Pack。
- **BCL 补丁包**：`System.Memory`（Span/Memory/Index/Range）、`Microsoft.Bcl.AsyncInterfaces`（IAsyncDisposable）、`System.Threading.Tasks.Extensions`（ValueTask）仅在库工程引用；业务依赖仍保持"零依赖"纪律。

### 变更

- 源码按 net462 口径改写：移除 `required`/`init`，`ZipArchive.CreateAsync` 等现代静态异步 API 换回等价同步构造，其余保持 API 主面一致。

## 10.2.2 — 2026-11-30

### 新增

- **.NET 11 Runtime Async**：`net11.0` 资产启用 `<Features>runtime-async=on</Features>`，异步方法由运行时管理挂起/恢复，不再生成编译器状态机；`net10.0` 资产不受影响。
- **异步 I/O 测试**：`AsyncIoTests` 覆盖 `ImportAsync` / `SaveAsByTemplateAsync` 的异步流调用、调用方流不被关闭、预取消令牌抛异常。

### 变更

- **模板渲染流式化**：生成行不再一次性构建巨型 `XDocument`，改为编译模板行后直接写 `XmlWriter`；表达式每行只解析一次，去掉逐行 `XElement` 深拷贝与正则重跑。10 万行模板导出由约 987 ms / 505 MB 降到约 259 ms / 121 MB，约为 MiniExcel 的 2.2 倍速。
- **热路径降分配**：`ValueConverter` 数值直通、`WorksheetReader` 复用内联字符串 `StringBuilder`、`ValueResolver` 改无锁缓存、`MediaCollector` 内容去重不再复制图片字节。
- **基准对照**：导出/查询/模板三组基准补入 `QuickExcel_Async` 与 MiniExcel 对照，结果见 `artifacts/async-review/`。

### 修复

- 修复模板固定行高（`ht`/`customHeight`）在无图片时被丢弃、以及非 `@` 混合单元格的图片值误增行高的问题。
- 包含 10.2.1（未上架）的 OPC 条目顺序、维度、重名表去重与媒体逐表落盘修复。

## 10.2.0 — 2026-11-25

### 新增

- **多 Sheet 导入**：`Excel.ImportAll<T>` / `ImportAllAsync<T>` 一次导入全部工作表，按表名（大小写不敏感）返回 `Dictionary<string, ImportResult<T>>`；逐表克隆 `ImportOptions` 并设置 `SheetName`，不修改调用方选项。新增 `GetSheetNames(Stream)` 重载。

### 修复

- **Stream 重载不再误关调用方的流**：`Query` / `Import` / `ImportAll` / `GetSheetNames` / 模板与 `ImportByTemplate` 的 Stream 入口现在只释放自己为不可寻址流创建的缓冲副本（`EnsureSeekable` 的 `ownsCopy` 标记此前被忽略）。

## 10.1.0 — 2026-11-18

### 新增

- **多目标 `net10.0;net11.0`**：`QuickExcel` 同包双 TFM（单包双资产），消费方按宿主框架自动还原对应资产，`net11.0` 消费方不用再退回 `net10.0` 资产。包描述与 tags 同步标 .NET 10/11。属新增（非破坏），按家规升次版本号。

## 10.0.0 — 2026-11-09

首个公开版本：QuickExcel 从内部单仓拆为独立仓库（GitHub `mr-yangli/QuickExcel`、Gitee `mr_yangli/quick-excel`），本族 1 颗包 `QuickExcel` 上 NuGet。零第三方依赖，MIT。下面列的是发布内容面，不是相对上一版的 diff——10.0.0 之前没有公开版本。

### 新增

- **导出**：`Excel.SaveAs` 走 SAX 式流式写出，内存与行数无关；`ExportOptions` 支持表头加粗、冻结表头行等版式项。
- **导入与验证**：`Excel.Import<T>` 前向读取 + DataAnnotations 校验；错误合并不短路，逐条给出行号、列名、单元格引用（`ImportResult<T>.HasErrors` / `Errors`）。
- **图片**：`ExcelImage` 导出为浮动图片，导入按锚点回填；兼容 WPS 的 `DISPIMG`；相同字节自动去重，不重复入包。
- **合并单元格**：导入时按 `FillMergedCells` 回填到每一格，避免只有左上角有值。
- **多数据源**：POCO / 字典 / `ExpandoObject` / `DataTable` / 多 Sheet 均可作为一次写出的来源。
- **模板填充**：`Excel.SaveAsByTemplate` 支持 `{{标量}}`、`{{items.Field}}` 集合行展开、`{{@img}}` 图片占位。
- **测试面**：`tests/QuickExcel.Tests` —— 导出/导入往返（`RoundtripTests`）、验证错误定位（`ValidationTests`）、图片与字节去重（`ImageTests`）、WPS `DISPIMG`（`DispImgTests`）、合并单元格（`MergeCellTests`）、模板展开（`TemplateTests`）、转义闸门（`EscapingGuardTests`）、样式（`StyleTests`）。
