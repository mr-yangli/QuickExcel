# 更新日志

QuickExcel 各版本的变更，倒序排列（最新在上）。

> **口径**
> - 版本号跟 .NET 主版本走（.NET 10 → 10.x）。破坏性改动升主版本号，新增升次版本号（10.0.0 → 10.1.0），缺陷修复升修订号。
> - 「未发布」收 main 已合入、尚未定版的改动；定版时改节名为版本号并标「待发布」（`Directory.Build.props` 的 `<Version>` 同步就位），上包那天把「待发布」换成日期。
> - 分档为 新增 / 变更 / 修复 / 移除；标 **破坏性** 的改动，消费方升级时要动代码。
> - 版本日期取该版本在 NuGet 上可还原之日，不是提交日。

## 4.0.3 — 待发布（legacy/net462 分支）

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
