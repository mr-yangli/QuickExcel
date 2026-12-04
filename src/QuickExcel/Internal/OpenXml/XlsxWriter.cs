using System.Globalization;
using System.IO.Compression;
using System.Text;
using QuickExcel.Internal.Metadata;
using QuickExcel.Internal.OpenXml;

namespace QuickExcel.Internal.OpenXml;

/// <summary>
/// Streams a single-sheet (or multi-sheet via <see cref="ExcelSheet"/>) export into a valid xlsx
/// OPC package. Memory is O(1) in row count: rows are serialised one at a time into the worksheet
/// entry stream; media bytes are flushed per sheet; only style/anchor/width bookkeeping is retained.
/// </summary>
internal sealed class XlsxWriter
{
    private const string RelOfficeDocument = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    private const string RelWorksheet = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
    private const string RelStyles = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
    private const string RelSharedStrings = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
    private const string RelDrawing = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";

    private const string CtXml = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    private const string CtWorkbook = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    private const string CtStyles = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
    private const string CtSharedStrings = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
    private const string CtDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml";

    private readonly Stream _output;
    private readonly ExportOptions _options;
    private readonly Stylesheet _styles = new();
    private readonly SharedStrings? _shared;
    private readonly MediaCollector _media = new();

    public XlsxWriter(Stream output, ExportOptions options)
    {
        _output = output;
        _options = options;
        if (options.StringStorage == StringStorageMode.Shared)
            _shared = new SharedStrings();
    }

    public async Task WriteAsync(IEnumerable<SheetInput> sheets, CancellationToken ct)
    {
        var sheetList = sheets as IReadOnlyList<SheetInput> ?? sheets.ToList();
        await using var zip = await ZipArchive.CreateAsync(_output, ZipArchiveMode.Create, leaveOpen: true, Encoding.UTF8, ct).ConfigureAwait(false);

        // OPC（ECMA-376 Part 2）要求 [Content_Types].xml 是包内第一个条目。
        // 表数量/绘图/共享字符串/媒体扩展在表列表确定后即可全部判定，因此头部条目可以前置。
        await WriteContentTypesAsync(zip, sheetList.Count, ct).ConfigureAwait(false);
        await WriteStringEntryAsync(zip, "_rels/.rels", RootRels, ct).ConfigureAwait(false);

        // 表名去重必须覆盖全量名单（workbook 先于工作表写出）。
        var names = DeduplicateSheetNames(sheetList);
        await WriteWorkbookAsync(zip, sheetList, names, ct).ConfigureAwait(false);
        await WriteWorkbookRelsAsync(zip, sheetList.Count, ct).ConfigureAwait(false);

        for (int i = 0; i < sheetList.Count; i++)
        {
            ct.ThrowIfCancellationRequested();
            await WriteSheetAsync(zip, sheetList[i], i + 1, names[i], ct).ConfigureAwait(false);

            // 工作表条目关闭后才能开新媒体条目（ZipArchive 约束）：本 sheet 的新媒体在此收尾，
            // 避免媒体字节累积到最后一次性写出。
            foreach (var media in _media.TakeUnwritten())
                await WriteBinaryEntryAsync(zip, media.PartName, media.Data, ct).ConfigureAwait(false);
        }

        // styles.xml 内容在工作表流式期间定型，此时已就绪；条目顺序在 [Content_Types].xml 之后即可。
        await WriteStringEntryAsync(zip, "xl/styles.xml", _styles.BuildXml(), ct).ConfigureAwait(false);
        await WriteStringEntryAsync(zip, "xl/sharedStrings.xml", SharedStringsXml(), ct).ConfigureAwait(false);
    }

    private string SharedStringsXml() =>
        _shared?.BuildXml()
        ?? "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"0\" uniqueCount=\"0\"/>";

    private async Task WriteSheetAsync(ZipArchive zip, SheetInput sheet, int sheetIndex, string sheetName, CancellationToken ct)
    {
        var partName = $"xl/worksheets/sheet{sheetIndex}.xml";
        var columns = sheet.Columns;
        int colCount = columns.Length;
        var drawing = new DrawingWriter(sheetIndex);

        // Scope the worksheet entry stream: ZipArchive (Create mode) forbids creating new entries
        // while a prior entry stream is still open, so all drawing/rels parts are written after this block.
        {
            var entry = zip.CreateEntry(partName, _options.CompressionLevel);
            await using var entryStream = await entry.OpenAsync(ct).ConfigureAwait(false);
            await using var sw = new StreamWriter(entryStream, new UTF8Encoding(false), _options.BufferSize);

            await sw.WriteAsync("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>").ConfigureAwait(false);
            await sw.WriteAsync("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">").ConfigureAwait(false);
            // dimension 省略：流式写出行数事先未知，而 dimension 元素是可选的（Excel 打开时自动重算）。
            await sw.WriteAsync(BuildSheetViews(sheetIndex)).ConfigureAwait(false);
            await sw.WriteAsync("<sheetFormatPr defaultRowHeight=\"15\"/>").ConfigureAwait(false);

            // column widths (only for columns that declare one)
            string colsXml = BuildCols(columns);
            if (colsXml.Length > 0) await sw.WriteAsync(colsXml).ConfigureAwait(false);

            await sw.WriteAsync("<sheetData>").ConfigureAwait(false);

            var cellBuf = new StringBuilder(256);
            var rowBuf = new StringBuilder(288);
            int rowIndex = 0;

            if (_options.PrintHeader)
            {
                rowIndex = 1;
                rowBuf.Clear();
                rowBuf.Append("<row r=\"1\">");
                for (int c = 0; c < colCount; c++)
                {
                    int headerStyle = _styles.GetStyleIndex(XlCellCategory.Text, null,
                        bold: _options.BoldHeader || columns[c].Bold, align: columns[c].Align);
                    AppendTextCell(rowBuf, rowIndex, c, columns[c].HeaderName, headerStyle);
                }
                rowBuf.Append("</row>");
                await sw.WriteAsync(rowBuf.ToString()).ConfigureAwait(false);
            }

            foreach (var item in sheet.Rows)
            {
                ct.ThrowIfCancellationRequested();
                if (item is null) continue; // tolerate null entries in the sequence
                rowIndex++;

                // Build the row's cells first so we know the tallest image before emitting the <row> open tag.
                cellBuf.Clear();
                double maxRowHeightPx = 0;
                for (int c = 0; c < colCount; c++)
                {
                    var col = columns[c];
                    object? raw = col.Getter(item);
                    WriteCell(cellBuf, rowIndex, c, col, raw, drawing, out double rowPx);
                    if (rowPx > maxRowHeightPx) maxRowHeightPx = rowPx;
                }

                rowBuf.Clear();
                rowBuf.Append("<row r=\"").Append(rowIndex).Append('"');
                if (maxRowHeightPx > 0)
                    rowBuf.Append(" ht=\"").Append((maxRowHeightPx * 0.75).ToString("0.##", CultureInfo.InvariantCulture))
                           .Append("\" customHeight=\"1\""); // height(points) = pixels * 72/96
                rowBuf.Append('>').Append(cellBuf).Append("</row>");
                await sw.WriteAsync(rowBuf.ToString()).ConfigureAwait(false);
            }

            await sw.WriteAsync("</sheetData>").ConfigureAwait(false);

            // 绘图部件始终存在（无锚点时为空 wsDr，合法）：让 [Content_Types].xml 可以前置判定。
            await sw.WriteAsync("<drawing r:id=\"rId1\"/>").ConfigureAwait(false);
            await sw.WriteAsync("</worksheet>").ConfigureAwait(false);
            await sw.FlushAsync(ct).ConfigureAwait(false);
        } // worksheet entry closed here

        // 绘图 XML 与 sheet→drawing 关系文件（空锚点时为合法空 wsDr）。
        var (drawingXml, relsXml) = drawing.Build();
        await WriteStringEntryAsync(zip, $"xl/drawings/drawing{sheetIndex}.xml", drawingXml, ct).ConfigureAwait(false);
        await WriteStringEntryAsync(zip, $"xl/drawings/_rels/drawing{sheetIndex}.xml.rels", relsXml, ct).ConfigureAwait(false);
        await WriteStringEntryAsync(zip, $"xl/worksheets/_rels/sheet{sheetIndex}.xml.rels",
            $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{RelDrawing}\" Target=\"../drawings/drawing{sheetIndex}.xml\"/></Relationships>", ct).ConfigureAwait(false);
    }

    private void WriteCell(StringBuilder buf, int row, int colIndex, ExcelColumnMetadata col, object? raw, DrawingWriter drawing, out double rowPx)
    {
        rowPx = 0;
        // image handling
        if (col.IsImage)
        {
            ExcelImage? img = raw switch
            {
                ExcelImage direct => direct,
                byte[] bytes when bytes.Length > 0 => new ExcelImage(bytes),
                _ => null
            };
            if (img is null) return;
            var media = _media.Add(img);
            int w = col.ImageOptions?.Width is > 0 ? col.ImageOptions!.Width : (img.PixelWidth > 0 ? img.PixelWidth : 80);
            int h = col.ImageOptions?.Height is > 0 ? col.ImageOptions!.Height : (img.PixelHeight > 0 ? img.PixelHeight : 60);
            drawing.Add(new DrawingAnchor(row - 1, colIndex, media, w, h));
            if (col.ImageOptions is null || col.ImageOptions.AutoFitRow) rowPx = h + 4;
            return;
        }

        var cell = ValueSerializer.Serialize(raw, out bool isImg);
        if (isImg && raw is ExcelImage runtimeImg)
        {
            var media = _media.Add(runtimeImg);
            int w = runtimeImg.PixelWidth > 0 ? runtimeImg.PixelWidth : 80;
            int h = runtimeImg.PixelHeight > 0 ? runtimeImg.PixelHeight : 60;
            drawing.Add(new DrawingAnchor(row - 1, colIndex, media, w, h));
            if (rowPx < h) rowPx = h + 4;
            return;
        }

        switch (cell.Category)
        {
            case XlCellCategory.Empty:
                return;
            case XlCellCategory.Bool:
            {
                int s = _styles.GetStyleIndex(XlCellCategory.Bool, col.FormatString, col.Bold, col.Align);
                AppendRef(buf, row, colIndex);
                buf.Append(" s=\"").Append(s).Append("\" t=\"b\"><v>").Append(cell.Value).Append("</v></c>");
                break;
            }
            case XlCellCategory.Number:
            case XlCellCategory.Date:
            case XlCellCategory.Time:
            case XlCellCategory.Duration:
            {
                int s = _styles.GetStyleIndex(cell.Category, col.FormatString, col.Bold, col.Align);
                AppendRef(buf, row, colIndex);
                buf.Append(" s=\"").Append(s).Append("\"><v>").Append(cell.Value).Append("</v></c>");
                break;
            }
            case XlCellCategory.Text:
            default:
            {
                int s = _styles.GetStyleIndex(XlCellCategory.Text, col.FormatString, col.Bold, col.Align);
                if (_shared is not null)
                {
                    int idx = _shared.GetOrAdd(cell.Value);
                    AppendRef(buf, row, colIndex);
                    buf.Append(" s=\"").Append(s).Append("\" t=\"s\"><v>").Append(idx).Append("</v></c>");
                }
                else
                {
                    AppendRef(buf, row, colIndex);
                    buf.Append(" s=\"").Append(s).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">")
                       .Append(XmlUtility.Escape(cell.Value)).Append("</t></is></c>");
                }
                break;
            }
        }
    }

    private void AppendTextCell(StringBuilder buf, int row, int colIndex, string text, int style)
    {
        AppendRef(buf, row, colIndex);
        buf.Append(" s=\"").Append(style).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">")
           .Append(XmlUtility.Escape(text)).Append("</t></is></c>");
    }

    private static void AppendRef(StringBuilder buf, int row, int colIndex)
    {
        buf.Append("<c r=\"").Append(XmlUtility.ColumnLetter(colIndex)).Append(row).Append('"');
    }

    private string BuildSheetViews(int sheetIndex)
    {
        if (!_options.FreezeHeaderRow)
            return "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>";
        // freeze first row
        return "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\">" +
               "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>" +
               "<selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>";
    }

    private static string BuildCols(ExcelColumnMetadata[] columns)
    {
        StringBuilder? sb = null;
        for (int i = 0; i < columns.Length; i++)
        {
            double w = columns[i].Width;
            if (w < 0) continue;
            sb ??= new StringBuilder();
            if (sb.Length == 0) sb.Append("<cols>");
            string letter = XmlUtility.ColumnLetter(i);
            sb.Append("<col min=\"").Append(i + 1).Append("\" max=\"").Append(i + 1)
              .Append("\" width=\"").Append(w.ToString("0.###", CultureInfo.InvariantCulture))
              .Append("\" customWidth=\"1\"/>");
        }
        if (sb is null) return string.Empty;
        sb.Append("</cols>");
        return sb.ToString();
    }

    private async Task WriteContentTypesAsync(ZipArchive zip, int sheetCount, CancellationToken ct)
    {
        var ct2 = new StringBuilder();
        ct2.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
        ct2.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
        ct2.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");

        // 图片扩展无条件声明：未出现的扩展只是空映射，不影响包有效性；
        // 这样 [Content_Types].xml 可以作为首个条目前置（媒体字节在流式期间才出现）。
        foreach (string ext in new[] { "png", "jpeg", "gif", "bmp", "tiff", "emf", "wmf" })
        {
            string mime = ext switch
            {
                "png" => "image/png",
                "jpeg" => "image/jpeg",
                "gif" => "image/gif",
                "bmp" => "image/bmp",
                "tiff" => "image/tiff",
                "emf" => "image/x-emf",
                _ => "image/x-wmf"
            };
            ct2.Append("<Default Extension=\"").Append(ext).Append("\" ContentType=\"").Append(mime).Append("\"/>");
        }

        ct2.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"").Append(CtWorkbook).Append("\"/>");
        for (int i = 1; i <= sheetCount; i++)
            ct2.Append("<Override PartName=\"/xl/worksheets/sheet").Append(i).Append("\" ContentType=\"").Append(CtXml).Append("\"/>");
        ct2.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"").Append(CtStyles).Append("\"/>");
        ct2.Append("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"").Append(CtSharedStrings).Append("\"/>");
        for (int i = 1; i <= sheetCount; i++)
            ct2.Append("<Override PartName=\"/xl/drawings/drawing").Append(i).Append("\" ContentType=\"").Append(CtDrawing).Append("\"/>");
        ct2.Append("</Types>");

        await WriteStringEntryAsync(zip, "[Content_Types].xml", ct2.ToString(), ct).ConfigureAwait(false);
    }

    private async Task WriteWorkbookAsync(ZipArchive zip, IReadOnlyList<SheetInput> sheets, string[] names, CancellationToken ct)
    {
        var wb = new StringBuilder();
        wb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>")
          .Append("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>");
        for (int i = 0; i < sheets.Count; i++)
            wb.Append("<sheet name=\"").Append(XmlUtility.EscapeAttribute(names[i])).Append("\" sheetId=\"")
              .Append(i + 1).Append("\" r:id=\"rId").Append(i + 1).Append("\"/>");
        wb.Append("</sheets></workbook>");
        await WriteStringEntryAsync(zip, "xl/workbook.xml", wb.ToString(), ct).ConfigureAwait(false);
    }

    private async Task WriteWorkbookRelsAsync(ZipArchive zip, int sheetCount, CancellationToken ct)
    {
        var wr = new StringBuilder();
        wr.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        for (int i = 1; i <= sheetCount; i++)
            wr.Append("<Relationship Id=\"rId").Append(i).Append("\" Type=\"").Append(RelWorksheet)
              .Append("\" Target=\"worksheets/sheet").Append(i).Append(".xml\"/>");
        wr.Append("<Relationship Id=\"rId").Append(sheetCount + 1).Append("\" Type=\"").Append(RelStyles).Append("\" Target=\"styles.xml\"/>");
        wr.Append("<Relationship Id=\"rId").Append(sheetCount + 2).Append("\" Type=\"").Append(RelSharedStrings).Append("\" Target=\"sharedStrings.xml\"/>");
        wr.Append("</Relationships>");
        await WriteStringEntryAsync(zip, "xl/_rels/workbook.xml.rels", wr.ToString(), ct).ConfigureAwait(false);
    }

    private static string RootRels =
        $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{RelOfficeDocument}\" Target=\"xl/workbook.xml\"/></Relationships>";

    /// <summary>清洗单个表名：非法字符替换、31 字符截断、空名回退 SheetN。</summary>
    private static string SanitizeSheetName(string baseName, int index)
    {
        string name = string.IsNullOrEmpty(baseName) ? $"Sheet{index + 1}" : baseName;
        foreach (char c in new[] { '[', ']', ':', '*', '?', '/', '\\' })
            name = name.Replace(c, '_');
        if (name.Length > 31) name = name[..31];
        return name;
    }

    /// <summary>
    /// 全量去重表名：Excel 要求表名唯一（不区分大小写）。冲突按 " (2)"、" (3)" 递增，截断上限 31 字符。
    /// 必须覆盖全量名单后一次算定——workbook.xml 先于工作表条目写出。
    /// </summary>
    private static string[] DeduplicateSheetNames(IReadOnlyList<SheetInput> sheets)
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var names = new string[sheets.Count];
        for (int i = 0; i < sheets.Count; i++)
        {
            string name = SanitizeSheetName(sheets[i].Name, i + 1);
            string candidate = name;
            int suffix = 2;
            while (!used.Add(candidate))
            {
                string suffixText = $" ({suffix++})";
                int maxLen = 31 - suffixText.Length;
                candidate = (name.Length > maxLen ? name[..maxLen] : name) + suffixText;
            }

            names[i] = candidate;
        }

        return names;
    }

    private static async Task WriteStringEntryAsync(ZipArchive zip, string partName, string content, CancellationToken ct)
    {
        var entry = zip.CreateEntry(partName, CompressionLevel.Fastest);
        await using var s = await entry.OpenAsync(ct).ConfigureAwait(false);
        await using var sw = new StreamWriter(s, new UTF8Encoding(false));
        await sw.WriteAsync(content.AsMemory(), ct).ConfigureAwait(false);
        await sw.FlushAsync(ct).ConfigureAwait(false);
    }

    private static async Task WriteBinaryEntryAsync(ZipArchive zip, string partName, byte[] data, CancellationToken ct)
    {
        var entry = zip.CreateEntry(partName, CompressionLevel.NoCompression);
        await using var s = await entry.OpenAsync(ct).ConfigureAwait(false);
        await s.WriteAsync(data.AsMemory(), ct).ConfigureAwait(false);
    }
}

internal sealed record SheetInput(string Name, IEnumerable<object?> Rows, ExcelColumnMetadata[] Columns);
