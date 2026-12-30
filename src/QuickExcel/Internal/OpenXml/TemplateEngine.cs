using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace QuickExcel.Internal.OpenXml;

/// <summary>
/// MiniExcel-style template renderer: loads an .xlsx template, substitutes <c>{{Name}}</c>
/// placeholders, expands <c>{{collection.field}}</c> rows (preserving cell styles), embeds
/// <c>{{@image}}</c> placeholders as floating pictures, and re-packages everything else
/// (styles, theme, template logos, other sheets) byte-for-byte.
/// </summary>
internal static class TemplateEngine
{
    private static readonly Regex PlaceholderRx = new(@"\{\{\s*([^{}]+?)\s*\}\}", RegexOptions.Compiled);
    private static readonly XNamespace Rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static void Render(Stream templateStream, Stream outputStream, object value, TemplateOptions options) =>
        RenderAsync(templateStream, outputStream, value, options, CancellationToken.None).GetAwaiter().GetResult();

    public static async Task RenderAsync(Stream templateStream, Stream outputStream, object value, TemplateOptions options, CancellationToken ct)
    {
        ArgumentNullException.ThrowIfNull(value);

        await using var pkg = await XlsxPackageReader.OpenAsync(templateStream, ct).ConfigureAwait(false);
        var sheetInfo = pkg.ResolveSheet(options.SheetName);
        string sheetPart = sheetInfo.PartPath;
        string[] sst = pkg.SharedStrings;

        var sheetEntry = pkg.Archive.GetEntry(sheetPart)
            ?? throw new InvalidDataException($"Template worksheet part '{sheetPart}' is missing.");
        XDocument doc;
        await using (var es = await sheetEntry.OpenAsync(ct).ConfigureAwait(false))
            doc = await XDocument.LoadAsync(es, LoadOptions.None, ct).ConfigureAwait(false);

        var ns = doc.Root!.Name.Namespace;
        var sheetData = doc.Root.Element(ns + "sheetData");
        if (sheetData is null)
        {
            sheetData = new XElement(ns + "sheetData");
            doc.Root.Add(sheetData);
        }

        // ---- analyse & render ----
        var templateRows = sheetData.Elements(ns + "row").ToList();
        sheetData.RemoveNodes(); // the template doc now holds metadata only; generated rows are streamed
        int[] mergeColumns = ResolveMergeColumns(options);
        List<MergeRange> templateMerges = ReadTemplateMerges(doc, ns);
        doc.Root!.Element(ns + "mergeCells")?.Remove();

        var media = new MediaCollector(NextMediaIndex(pkg.Archive));
        var anchors = new List<DrawingAnchor>();

        // Each template row is compiled once (cells, placeholders and attributes), then emitted
        // straight to the XmlWriter for every generated row. No XElement is cloned per item and
        // the regex is never re-run per row.
        var analyzed = new CompiledRow[templateRows.Count];
        int maxExpressions = 0;
        for (int r = 0; r < templateRows.Count; r++)
        {
            analyzed[r] = AnalyzeRow(templateRows[r], ns, sst, value, TemplateRowNumber(templateRows[r], r + 1));
            maxExpressions = Math.Max(maxExpressions, analyzed[r].ExpressionCount);
        }
        var resolved = new object?[maxExpressions]; // reused for all generated rows

        // Generated rows are spooled to a delete-on-close temporary file instead of a giant
        // MemoryStream. This keeps working memory bounded while still allowing the worksheet
        // body to be spliced into the package after drawings/content types are finalized.
        using var sheetBody = new FileStream(
            Path.Combine(Path.GetTempPath(), Path.GetRandomFileName()),
            FileMode.CreateNew,
            FileAccess.ReadWrite,
            FileShare.None,
            1 << 20,
            FileOptions.DeleteOnClose | FileOptions.Asynchronous);
        using (var bodyWriter = XmlWriter.Create(sheetBody, new XmlWriterSettings
        {
            OmitXmlDeclaration = true,
            Indent = false,
            CloseOutput = false,
            Encoding = new UTF8Encoding(false), // 不写 BOM：它会被拼到 <sheetData> 前面，成为非法文本节点
        }))
        {
            bodyWriter.WriteStartElement("sheetData", ns.NamespaceName);
            int curRow = 1;
            int maxCol = 0;
            int i = 0;
            var rowMap = new Dictionary<int, RowPlacement>();
            var dynamicMerges = new List<MergeRange>();
            while (i < templateRows.Count)
            {
                var info = analyzed[i];
                if (info.CollectionName is null)
                {
                    ct.ThrowIfCancellationRequested();
                    RenderRow(bodyWriter, info, curRow, item: null, collectionName: null, root: value,
                              options, media, anchors, resolved, blankColumns: null);
                    maxCol = Math.Max(maxCol, info.MaxColumn);
                    rowMap[info.TemplateRowNumber] = new RowPlacement(curRow, curRow, 1, 1);
                    curRow++;
                    i++;
                    continue;
                }

                // consecutive rows bound to the same collection form one expansion block
                int j = i;
                while (j < templateRows.Count)
                {
                    var next = analyzed[j];
                    if (next.CollectionName is null ||
                        !string.Equals(next.CollectionName, info.CollectionName, StringComparison.OrdinalIgnoreCase))
                        break;
                    j++;
                }

                int blockStart = curRow;
                int blockLen = j - i;
                bool firstGeneratedRow = true;
                if (info.CollectionSource is not null)
                {
                    foreach (object? item in info.CollectionSource)
                    {
                        for (int k = i; k < j; k++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var bi = analyzed[k];
                            RenderRow(bodyWriter, bi, curRow, item, info.CollectionName, value,
                                      options, media, anchors, resolved,
                                      firstGeneratedRow ? null : mergeColumns);
                            maxCol = Math.Max(maxCol, bi.MaxColumn);
                            curRow++;
                            firstGeneratedRow = false;
                        }
                    }
                }
                // collection empty => the block's rows are dropped entirely
                int generated = curRow - blockStart;
                if (generated > 0)
                {
                    int itemCount = generated / blockLen;
                    for (int k = i; k < j; k++)
                    {
                        int first = blockStart + (k - i);
                        int last = first + (itemCount - 1) * blockLen;
                        rowMap[analyzed[k].TemplateRowNumber] = new RowPlacement(first, last, itemCount, blockLen);
                    }
                }
                if (mergeColumns.Length > 0 && generated > 1)
                {
                    for (int c = 0; c < mergeColumns.Length; c++)
                        dynamicMerges.Add(new MergeRange(blockStart, mergeColumns[c], curRow - 1, mergeColumns[c]));
                }
                i = j;
            }

            bodyWriter.WriteEndElement();
            UpdateDimension(doc, ns, curRow - 1, maxCol);
            List<XElement> mergeEls = BuildMergeCells(ns, templateMerges, rowMap, dynamicMerges);
            if (mergeEls.Count > 0)
                sheetData.AddAfterSelf(new XElement(ns + "mergeCells",
                    new XAttribute("count", mergeEls.Count), mergeEls));
        }
        sheetBody.Position = 0;

        // ---- package assembly ----
        string sheetRelsPart = RelsPath(sheetPart);
        string? existingSheetRels = pkg.Archive.GetEntry(sheetRelsPart) is { } sre
            ? Encoding.UTF8.GetString(await ReadEntryAsync(sre, ct).ConfigureAwait(false))
            : null;
        existingSheetRels = existingSheetRels?.Trim().Trim('\uFEFF').Trim();
        bool hasEmptySheetRels = string.IsNullOrWhiteSpace(existingSheetRels);
        existingSheetRels = hasEmptySheetRels ? null : existingSheetRels;
        string? existingDrawingPart = FindDrawingTarget(existingSheetRels, sheetPart);

        var overrides = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        if (hasEmptySheetRels)
            overrides[sheetRelsPart] = Encoding.UTF8.GetBytes(EmptyRelationships());
        var additions = new List<(string Name, byte[] Data)>();
        string contentTypes = Encoding.UTF8.GetString(await ReadEntryAsync(
            pkg.Archive.GetEntry("[Content_Types].xml")
            ?? throw new InvalidDataException("Template has no [Content_Types].xml."), ct).ConfigureAwait(false));

        if (anchors.Count > 0)
        {
            var dw = new DrawingWriter(NextDrawingIndex(pkg.Archive));
            foreach (var a in anchors) dw.Add(a);
            var (ourDrawingXml, ourDrawingRels) = dw.Build();

            if (existingDrawingPart is not null && pkg.Archive.GetEntry(existingDrawingPart) is { } edp)
            {
                // Case A: merge our anchors into the template's drawing so logos survive.
                var drawingRelsEntry = pkg.Archive.GetEntry(RelsPath(existingDrawingPart));
                string existingDrawingRels = drawingRelsEntry is not null
                    ? Encoding.UTF8.GetString(await ReadEntryAsync(drawingRelsEntry, ct).ConfigureAwait(false)) : "";
                int ridOffset = MaxRid(existingDrawingRels);
                var mergedDrawing = MergeDrawings(Encoding.UTF8.GetString(await ReadEntryAsync(edp, ct).ConfigureAwait(false)), ourDrawingXml, ridOffset);
                string mergedRels = MergeRelationships(
                    drawingRelsEntry is not null ? existingDrawingRels : EmptyRelationships(),
                    ourDrawingRels, ridOffset);
                overrides[existingDrawingPart] = Encoding.UTF8.GetBytes(mergedDrawing);
                overrides[RelsPath(existingDrawingPart)] = Encoding.UTF8.GetBytes(mergedRels);
            }
            else
            {
                // Case B: brand-new drawing part + rels + sheet rel + <drawing> element.
                string drawingPart = dw.PartName;
                int rid = MaxRid(existingSheetRels ?? "") + 1;
                string ridName = "rId" + rid;
                string target = "../drawings/" + NameOf(drawingPart);
                string newSheetRels = AddRelationship(existingSheetRels, ridName,
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing", target);

                if (pkg.Archive.GetEntry(sheetRelsPart) is not null)
                    overrides[sheetRelsPart] = Encoding.UTF8.GetBytes(newSheetRels);
                else
                    additions.Add((sheetRelsPart, Encoding.UTF8.GetBytes(newSheetRels)));

                additions.Add((drawingPart, Encoding.UTF8.GetBytes(ourDrawingXml)));
                additions.Add((RelsPath(drawingPart), Encoding.UTF8.GetBytes(ourDrawingRels)));

                AddDrawingElement(doc, ns, ridName);
                contentTypes = EnsureContentType(contentTypes,
                    $"<Override PartName=\"/{drawingPart}\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>");
            }

            foreach (var part in media.Parts)
            {
                additions.Add((part.PartName, part.Data));
                contentTypes = EnsureContentType(contentTypes,
                    $"<Default Extension=\"{part.Extension}\" ContentType=\"{part.ContentType}\"/>",
                    probe: true);
            }
        }

        // Serialize the (small) metadata-only sheet once; generated rows are spliced in from
        // sheetBody while the package is written, so nothing proportional to row count is retained.
        (string sheetPrefix, string sheetSuffix) = SplitAtEmptySheetData(GetXmlString(doc));
        byte[] prefixBytes = Encoding.UTF8.GetBytes(sheetPrefix);
        byte[] suffixBytes = Encoding.UTF8.GetBytes(sheetSuffix);

        await using var outZip = await ZipArchive.CreateAsync(outputStream, ZipArchiveMode.Create, leaveOpen: true, entryNameEncoding: null, ct).ConfigureAwait(false);

        foreach (var e in pkg.Archive.Entries)
        {
            if (e.FullName == "[Content_Types].xml")
            {
                await WriteEntryAsync(outZip, e.FullName, Encoding.UTF8.GetBytes(contentTypes), ct: ct).ConfigureAwait(false);
                continue;
            }
            if (e.FullName == sheetPart)
            {
                var entry = outZip.CreateEntry(e.FullName, CompressionLevel.Optimal);
                await using var sheetDst = await entry.OpenAsync(ct).ConfigureAwait(false);
                await sheetDst.WriteAsync(prefixBytes, ct).ConfigureAwait(false);
                sheetBody.Position = 0;
                await sheetBody.CopyToAsync(sheetDst, ct).ConfigureAwait(false);
                await sheetDst.WriteAsync(suffixBytes, ct).ConfigureAwait(false);
                continue;
            }
            if (overrides.TryGetValue(e.FullName, out var replaced))
            {
                await WriteEntryAsync(outZip, e.FullName, replaced, ct: ct).ConfigureAwait(false);
                continue;
            }
            await using var src = await e.OpenAsync(ct).ConfigureAwait(false);
            var copy = outZip.CreateEntry(e.FullName, CompressionLevel.Optimal);
            await using var dst = await copy.OpenAsync(ct).ConfigureAwait(false);
            await src.CopyToAsync(dst, ct).ConfigureAwait(false);
        }

        foreach (var (name, data) in additions)
            await WriteEntryAsync(outZip, name, data,
                name.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase)
                    ? CompressionLevel.NoCompression : CompressionLevel.Optimal, ct).ConfigureAwait(false);
    }

    // ------------------------------------------------------------------ row analysis

    private enum CellKind : byte { Static, Whole, Mixed }

    private readonly record struct Attr(string Name, string Value);

    /// <summary>A template cell compiled once: no XElement is created per generated row.</summary>
    private sealed class CompiledCell
    {
        public required int Column;
        public CellKind Kind;
        public XElement? Original;                 // Static cells only: written via WriteTo
        public Attr[] Attrs = [];                  // placeholder cells: attributes except r/t
        public string[] Expressions = [];
        public bool[] ImageFlags = [];
        public string[] Literals = [];             // Expressions.Length + 1 literal chunks
        public int ExprOffset;                     // slot in the per-row resolved-values buffer
    }

    private sealed class CompiledRow
    {
        public int TemplateRowNumber;
        public Attr[] RowAttrs = [];
        public double? ExistingHeight;
        public CompiledCell[] Cells = [];
        public int MaxColumn;
        public int ExpressionCount;
        public string? CollectionName;
        public System.Collections.IEnumerable? CollectionSource;
    }

    private static Attr[] CompileAttrs(XElement element, bool skipT)
    {
        var attrs = new List<Attr>(element.Attributes().Count());
        foreach (var a in element.Attributes())
        {
            if (a.IsNamespaceDeclaration) continue;
            // Namespaced extension attributes (x14ac:dyDescent etc.) are dropped: the streamed body
            // writer has no prefix declarations, so keeping only LocalName would emit invalid XML.
            if (a.Name.Namespace != XNamespace.None) continue;
            if (a.Name.LocalName == "r" || (skipT && a.Name.LocalName == "t")) continue;
            attrs.Add(new Attr(a.Name.LocalName, a.Value));
        }
        return attrs.ToArray();
    }

    private static CompiledRow AnalyzeRow(XElement row, XNamespace ns, string[] sst, object root, int templateRowNumber)
    {
        var info = new CompiledRow
        {
            TemplateRowNumber = templateRowNumber,
            RowAttrs = CompileAttrs(row, skipT: false), // keeps ht/customHeight for image-free rows
            ExistingHeight = TryGetDouble(row.Attribute("ht")),
        };

        var cells = new List<CompiledCell>();
        int fallbackCol = 0;
        int exprCount = 0;
        foreach (var c in row.Elements(ns + "c"))
        {
            int col = ColumnOf(c);
            if (c.Attribute("r") is null) col = fallbackCol;
            fallbackCol = col + 1;
            info.MaxColumn = Math.Max(info.MaxColumn, col);

            var cell = new CompiledCell { Column = col, Kind = CellKind.Static, Original = c };

            string? text = GetDisplayText(c, ns, sst);
            if (text is not null && text.Contains("{{"))
            {
                var matches = PlaceholderRx.Matches(text);
                if (matches.Count > 0)
                {
                    cell.Kind = matches.Count == 1 && matches[0].Index == 0 && matches[0].Length == text.Length
                        ? CellKind.Whole : CellKind.Mixed;
                    cell.Original = null;
                    cell.Attrs = CompileAttrs(c, skipT: true);
                    cell.ExprOffset = exprCount;
                    exprCount += matches.Count;

                    var expressions = new string[matches.Count];
                    var imageFlags = new bool[matches.Count];
                    var literals = new string[matches.Count + 1];
                    int pos = 0;
                    for (int mi = 0; mi < matches.Count; mi++)
                    {
                        literals[mi] = text[pos..matches[mi].Index];
                        pos = matches[mi].Index + matches[mi].Length;
                        string expr = matches[mi].Groups[1].Value;
                        if (expr.StartsWith('@')) { expr = expr[1..]; imageFlags[mi] = true; }
                        expressions[mi] = expr;

                        if (imageFlags[mi]) continue; // image placeholder: no collection expansion
                        int dot = expr.IndexOf('.');
                        if (dot <= 0) continue;
                        string head = expr[..dot];
                        if (ValueResolver.TryGetMember(root, head, out object? coll) && ValueResolver.IsEnumerableValue(coll))
                        {
                            if (info.CollectionName is not null &&
                                !string.Equals(info.CollectionName, head, StringComparison.OrdinalIgnoreCase))
                                throw new QuickExcelTemplateException(
                                    $"Row {row.Attribute("r")?.Value}: multiple collections in one template row are not supported " +
                                    $"('{info.CollectionName}' and '{head}').");
                            info.CollectionName = head;
                            info.CollectionSource = (System.Collections.IEnumerable)coll!;
                        }
                    }
                    literals[matches.Count] = text[pos..];
                    cell.Expressions = expressions;
                    cell.ImageFlags = imageFlags;
                    cell.Literals = literals;
                }
            }
            cells.Add(cell);
        }
        info.Cells = cells.ToArray();
        info.ExpressionCount = exprCount;
        return info;
    }

    // ------------------------------------------------------------------ row rendering

    /// <summary>
    /// Renders a compiled row straight into the worksheet's XmlWriter. Expressions are resolved
    /// once into <paramref name="resolved"/> (sized once for the whole template) so image row-height
    /// detection does not repeat the reflection work done while writing cells.
    /// </summary>
    private static void RenderRow(XmlWriter writer, CompiledRow row, int rowNum,
        object? item, string? collectionName, object root, TemplateOptions options,
        MediaCollector media, List<DrawingAnchor> anchors, object?[] resolved, int[]? blankColumns)
    {
        string rowNumText = rowNum.ToString(CultureInfo.InvariantCulture);

        // Resolve every expression up front (no side effects) so row attributes can be written
        // before the cell elements — XmlWriter requires attributes to come first. Only image
        // placeholders can anchor pictures: a whole cell accepts any image-like value, but a
        // mixed cell only anchors values marked with '@' (matching the pre-refactor behaviour).
        int maxPx = 0;
        foreach (var cell in row.Cells)
        {
            if (IsBlankColumn(blankColumns, cell.Column)) continue;
            for (int s = 0; s < cell.Expressions.Length; s++)
            {
                TryResolveExpr(cell.Expressions[s], item, collectionName, root, out object? v);
                resolved[cell.ExprOffset + s] = v;
                if ((cell.Kind == CellKind.Whole || cell.ImageFlags[s]) &&
                    TryGetImageSize(v, out _, out _, out int h))
                    maxPx = Math.Max(maxPx, h);
            }
        }

        writer.WriteStartElement("row");
        writer.WriteAttributeString("r", rowNumText);
        foreach (var a in row.RowAttrs)
        {
            // An image overrides the template's fixed height; otherwise keep it as-is.
            if (maxPx > 0 && a.Name is "ht" or "customHeight") continue;
            writer.WriteAttributeString(a.Name, a.Value);
        }
        if (maxPx > 0)
        {
            double neededPx = maxPx * 0.75; // pt = px * 72/96
            double ht = Math.Max(row.ExistingHeight ?? 0, neededPx);
            writer.WriteAttributeString("ht", ht.ToString("0.###", CultureInfo.InvariantCulture));
            writer.WriteAttributeString("customHeight", "1");
        }

        bool imageAnchored = false;
        foreach (var cell in row.Cells)
        {
            string cellRef = XmlUtility.ColumnLetter(cell.Column) + rowNumText;
            bool blank = IsBlankColumn(blankColumns, cell.Column);
            if (cell.Kind == CellKind.Static)
            {
                var original = cell.Original!;
                if (blank)
                {
                    WriteBlankCell(writer, cellRef, original);
                    continue;
                }
                string? oldR = (string?)original.Attribute("r");
                original.SetAttributeValue("r", cellRef);
                original.WriteTo(writer);
                original.SetAttributeValue("r", oldR);
                continue;
            }

            writer.WriteStartElement("c");
            writer.WriteAttributeString("r", cellRef);
            foreach (var a in cell.Attrs) writer.WriteAttributeString(a.Name, a.Value);
            if (blank)
            {
                writer.WriteEndElement(); // c
                continue;
            }

            if (cell.Kind == CellKind.Whole)
            {
                string expr = cell.Expressions[0];
                bool imageExpr = cell.ImageFlags[0];
                object? v = resolved[cell.ExprOffset];
                if (TryWriteImage(v, cell.Column, rowNum, media, anchors))
                    imageAnchored = true;
                else if (!imageExpr && v is not null)
                    WriteTyped(writer, v, options);
            }
            else // mixed literal/expression text
            {
                var sb = new StringBuilder();
                bool imageOnly = true;
                for (int s = 0; s < cell.Expressions.Length; s++)
                {
                    sb.Append(cell.Literals[s]);
                    object? v = resolved[cell.ExprOffset + s];
                    if (cell.ImageFlags[s])
                    {
                        if (v is not null && TryWriteImage(v, cell.Column, rowNum, media, anchors))
                            imageAnchored = true;
                        continue;
                    }
                    imageOnly = false;
                    if (v is not null) sb.Append(Formatted(v, options));
                }
                sb.Append(cell.Literals[^1]);
                if (!(imageOnly && imageAnchored && sb.Length == 0))
                    WriteInlineString(writer, sb.ToString());
            }
            writer.WriteEndElement(); // c
        }
        writer.WriteEndElement(); // row
    }

    private static void WriteBlankCell(XmlWriter writer, string cellRef, XElement original)
    {
        writer.WriteStartElement("c");
        writer.WriteAttributeString("r", cellRef);
        foreach (var a in original.Attributes())
        {
            if (a.IsNamespaceDeclaration) continue;
            if (a.Name.Namespace != XNamespace.None) continue;
            if (a.Name.LocalName is "r" or "t") continue;
            writer.WriteAttributeString(a.Name.LocalName, a.Value);
        }
        writer.WriteEndElement(); // c
    }

    private static bool IsBlankColumn(int[]? blankColumns, int column) =>
        blankColumns is not null && blankColumns.Length > 0 && Array.IndexOf(blankColumns, column) >= 0;

    private static int TemplateRowNumber(XElement row, int fallback) =>
        int.TryParse((string?)row.Attribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > 0
            ? n
            : fallback;

    private static int[] ResolveMergeColumns(TemplateOptions options)
    {
        if (options.MergeColumns is null || options.MergeColumns.Length == 0) return Array.Empty<int>();
        var columns = new SortedSet<int>();
        foreach (string? raw in options.MergeColumns)
        {
            string name = raw?.Trim() ?? "";
            bool valid = name.Length > 0;
            foreach (char ch in name)
            {
                if (!((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z'))) { valid = false; break; }
            }
            int column = valid ? CellReference.ParseColumn(name) : -1;
            if (!valid || column < 0 || column > 16_383)
                throw new ArgumentException($"Invalid MergeColumns column '{raw ?? ""}'; expected column letters such as A or B.");
            columns.Add(column);
        }
        return columns.ToArray();
    }

    private static List<MergeRange> ReadTemplateMerges(XDocument doc, XNamespace ns)
    {
        var merges = new List<MergeRange>();
        XElement? container = doc.Root?.Element(ns + "mergeCells");
        if (container is null) return merges;
        foreach (XElement el in container.Elements(ns + "mergeCell"))
        {
            if (MergeCellScanner.TryParseRef((string?)el.Attribute("ref"), out MergeRange range))
                merges.Add(range);
        }
        return merges;
    }

    private readonly struct RowPlacement
    {
        public readonly int First, Last, Count, Stride;

        public RowPlacement(int first, int last, int count, int stride)
        {
            First = first;
            Last = last;
            Count = count;
            Stride = stride;
        }

        public int RowAt(int index) => First + index * Stride;
    }

    private static List<XElement> BuildMergeCells(XNamespace ns, List<MergeRange> templateMerges,
        Dictionary<int, RowPlacement> rowMap, List<MergeRange> dynamicMerges)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var result = new List<XElement>();

        void Add(MergeRange range)
        {
            if (range.Row0 == range.Row1 && range.Col0 == range.Col1) return;
            string reference =
                $"{XmlUtility.ColumnLetter(range.Col0)}{range.Row0}:{XmlUtility.ColumnLetter(range.Col1)}{range.Row1}";
            if (!seen.Add(reference)) return;
            result.Add(new XElement(ns + "mergeCell", new XAttribute("ref", reference)));
        }

        foreach (MergeRange merge in templateMerges)
        {
            if (!rowMap.TryGetValue(merge.Row0, out RowPlacement start) ||
                !rowMap.TryGetValue(merge.Row1, out RowPlacement end))
                continue;
            if (merge.Row0 == merge.Row1)
            {
                // horizontal merge on a collection row: keep one copy per generated row
                for (int n = 0; n < start.Count; n++)
                {
                    int row = start.RowAt(n);
                    Add(new MergeRange(row, merge.Col0, row, merge.Col1));
                }
                continue;
            }
            int row0 = start.First, row1 = end.Last;
            if (row1 < row0) (row0, row1) = (row1, row0);
            Add(new MergeRange(row0, merge.Col0, row1, merge.Col1));
        }
        foreach (MergeRange merge in dynamicMerges) Add(merge);
        return result;
    }

    private static bool TryResolveExpr(string expr, object? item, string? collectionName, object root, out object? value)
    {
        if (item is not null && collectionName is not null)
        {
            int dot = expr.IndexOf('.');
            string head = dot > 0 ? expr[..dot] : expr;
            if (string.Equals(head, collectionName, StringComparison.OrdinalIgnoreCase))
                return ValueResolver.TryResolve(item, dot > 0 ? expr[dot..][1..] : "", out value);
        }
        return ValueResolver.TryResolve(root, expr, out value);
    }

    /// <summary>Pure image-shape probe used by the row-height pre-pass (no media/anchor side effects).</summary>
    private static bool TryGetImageSize(object? value, out ExcelImage img, out int width, out int height)
    {
        img = null!;
        width = height = 0;
        switch (value)
        {
            case ImagePlaceholder ph:
                img = ph.Image; width = ph.EffectiveWidth; height = ph.EffectiveHeight;
                break;
            case ExcelImage ei:
                img = ei; width = ei.PixelWidth > 0 ? ei.PixelWidth : 100; height = ei.PixelHeight > 0 ? ei.PixelHeight : 100;
                break;
            case byte[] bytes when bytes.Length > 0:
                img = new ExcelImage(bytes);
                width = img.PixelWidth > 0 ? img.PixelWidth : 100;
                height = img.PixelHeight > 0 ? img.PixelHeight : 100;
                break;
            default:
                return false;
        }
        return true;
    }

    /// <summary>Writes an anchor when <paramref name="value"/> is image-like; leaves the cell empty.</summary>
    private static bool TryWriteImage(object? value, int col, int rowNum,
        MediaCollector media, List<DrawingAnchor> anchors)
    {
        if (!TryGetImageSize(value, out var img, out int w, out int h)) return false;
        var mp = media.Add(img);
        anchors.Add(new DrawingAnchor(rowNum - 1, col, mp, w, h));
        return true;
    }

    // ------------------------------------------------------------------ cell writers

    private static string Formatted(object? value, TemplateOptions options) => value switch
    {
        DateTime dtv when !string.Equals(options.DateTimeFormat, "serial", StringComparison.OrdinalIgnoreCase)
            => dtv.ToString(options.DateTimeFormat, CultureInfo.InvariantCulture),
        DateOnly dov => dov.ToString(options.DateOnlyFormat, CultureInfo.InvariantCulture),
        _ => ValueResolver.ToDisplay(value)
    };

    private static void WriteTyped(XmlWriter writer, object? value, TemplateOptions options)
    {
        switch (value)
        {
            case null:
                break; // empty cell
            case bool b:
                writer.WriteAttributeString("t", "b");
                writer.WriteElementString("v", b ? "1" : "0");
                break;
            case sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal:
                writer.WriteElementString("v", ((IFormattable)value).ToString(null, CultureInfo.InvariantCulture));
                break;
            case DateTime dt:
                if (string.Equals(options.DateTimeFormat, "serial", StringComparison.OrdinalIgnoreCase))
                    writer.WriteElementString("v", dt.ToOADate().ToString("0.#########", CultureInfo.InvariantCulture));
                else
                    WriteInlineString(writer, dt.ToString(options.DateTimeFormat, CultureInfo.InvariantCulture));
                break;
            case DateOnly dod:
                if (string.Equals(options.DateOnlyFormat, "serial", StringComparison.OrdinalIgnoreCase))
                    writer.WriteElementString("v", (dod.DayNumber - 693595).ToString(CultureInfo.InvariantCulture));
                else
                    WriteInlineString(writer, dod.ToString(options.DateOnlyFormat, CultureInfo.InvariantCulture));
                break;
            default:
                WriteInlineString(writer, ValueResolver.ToDisplay(value));
                break;
        }
    }

    private static void WriteInlineString(XmlWriter writer, string text)
    {
        if (text.Length == 0) return;
        writer.WriteAttributeString("t", "inlineStr");
        writer.WriteStartElement("is");
        writer.WriteStartElement("t");
        writer.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
        writer.WriteString(text);
        writer.WriteEndElement(); // t
        writer.WriteEndElement(); // is
    }

    // ------------------------------------------------------------------ sheet helpers

    private static string? GetDisplayText(XElement c, XNamespace ns, string[] sst)
    {
        var t = (string?)c.Attribute("t");
        if (t == "s")
        {
            var v = c.Element(ns + "v");
            if (v is null || !int.TryParse(v.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int idx)
                || idx < 0 || idx >= sst.Length)
                return null;
            return sst[idx];
        }
        if (t == "inlineStr")
        {
            var isEl = c.Element(ns + "is");
            return isEl is null ? null : string.Concat(isEl.DescendantNodes().OfType<XText>().Select(x => x.Value));
        }
        if (t == "str")
            return c.Element(ns + "v")?.Value;
        return null; // numeric / bool / error / formula-with-cached-number
    }

    private static int ColumnOf(XElement c) =>
        c.Attribute("r") is { } r ? CellReference.ParseColumn(r.Value) : 0;

    private static double? TryGetDouble(XAttribute? attr) =>
        attr is not null && double.TryParse(attr.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : null;

    private static void UpdateDimension(XDocument doc, XNamespace ns, int lastRow, int maxCol)
    {
        var dim = doc.Root?.Element(ns + "dimension");
        if (dim is null) return;
        string refValue = lastRow <= 0 ? "A1" : $"A1:{XmlUtility.ColumnLetter(Math.Max(0, maxCol))}{lastRow}";
        dim.SetAttributeValue("ref", refValue);
    }

    private static void AddDrawingElement(XDocument doc, XNamespace ns, string rid)
    {
        var root = doc.Root!;
        root.Elements(ns + "drawing").Remove();
        var el = new XElement(ns + "drawing", new XAttribute(Rns + "id", rid));
        string[] afterMe = ["legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls", "tableParts", "extLst"];
        XElement? anchor = null;
        foreach (var name in afterMe)
        {
            anchor = root.Element(ns + name);
            if (anchor is not null) break;
        }
        if (anchor is not null) anchor.AddBeforeSelf(el);
        else root.Add(el);
    }

    // ------------------------------------------------------------------ zip / parts plumbing

    private static string RelsPath(string partPath)
    {
        int slash = partPath.LastIndexOf('/');
        return slash < 0 ? $"_rels/{partPath}.rels"
            : $"{partPath[..slash]}/_rels/{partPath[(slash + 1)..]}.rels";
    }

    private static string DirOf(string partPath)
    {
        int slash = partPath.LastIndexOf('/');
        return slash < 0 ? "" : partPath[..slash];
    }

    private static string NameOf(string partPath)
    {
        int slash = partPath.LastIndexOf('/');
        return slash < 0 ? partPath : partPath[(slash + 1)..];
    }

    /// <summary>Finds the absolute part path of the drawing referenced by a sheet's rels, if any.</summary>
    private static string? FindDrawingTarget(string? sheetRelsXml, string sheetPartPath)
    {
        if (sheetRelsXml is null) return null;
        using var xml = XmlReader.Create(new StringReader(sheetRelsXml), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
        while (xml.Read())
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "Relationship")
            {
                var type = xml.GetAttribute("Type") ?? "";
                if (type.EndsWith("/drawing", StringComparison.OrdinalIgnoreCase))
                {
                    var target = xml.GetAttribute("Target") ?? "";
                    return ResolveTarget(target, DirOf(sheetPartPath));
                }
            }
        }
        return null;
    }

    private static string ResolveTarget(string target, string baseDir)
    {
        if (target.StartsWith('/')) return target[1..];
        string combined = baseDir + "/" + target;
        // normalize ../ segments
        var parts = new List<string>();
        foreach (var seg in combined.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (seg == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else if (seg != ".") parts.Add(seg);
        }
        return string.Join('/', parts);
    }

    private static int MaxRid(string? relsXml)
    {
        if (relsXml is null) return 0;
        int max = 0;
        foreach (Match m in Regex.Matches(relsXml, "Id=\"rId(\\d+)\""))
            if (int.TryParse(m.Groups[1].Value, out int n)) max = Math.Max(max, n);
        return max;
    }

    private static string AddRelationship(string? existingRelsXml, string rid, string type, string target)
    {
        string rel = $"<Relationship Id=\"{rid}\" Type=\"{type}\" Target=\"{target}\"/>";
        if (existingRelsXml is null)
            return EmptyRelationships().Replace("</Relationships>", rel + "</Relationships>");
        return existingRelsXml.Replace("</Relationships>", rel + "</Relationships>");
    }

    private static string EmptyRelationships() =>
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";

    /// <summary>Appends our anchor elements (with shifted embed rIds) to the template's existing drawing xml.</summary>
    private static string MergeDrawings(string existingDrawingXml, string ourDrawingXml, int ridOffset)
    {
        var ours = XDocument.Parse(ourDrawingXml);
        var existing = XDocument.Parse(existingDrawingXml);
        var root = existing.Root!;

        var anchorEls = ours.Root!.Elements().ToList();
        foreach (var a in anchorEls)
        {
            foreach (var blip in a.Descendants().Where(e => e.Name.LocalName == "blip"))
            {
                var embed = blip.Attributes().FirstOrDefault(x => x.Name.LocalName == "embed");
                if (embed is not null &&
                    int.TryParse(embed.Value.AsSpan(3), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n))
                    embed.SetValue("rId" + (n + ridOffset));
            }
        }
        // clone into existing tree (drops the redundant root-level ns declarations via XDocument round-trip)
        foreach (var a in anchorEls)
            root.Add(XElement.Parse(a.ToString(SaveOptions.DisableFormatting)));
        return existing.ToString(SaveOptions.DisableFormatting);
    }

    private static string MergeRelationships(string existingRelsXml, string ourRelsXml, int ridOffset)
    {
        var ours = XDocument.Parse(ourRelsXml);
        var sb = new StringBuilder();
        foreach (var rel in ours.Root!.Elements())
        {
            var id = (string?)rel.Attribute("Id") ?? "rId1";
            int n = int.TryParse(id.AsSpan(3), out var parsed) ? parsed : 1;
            var target = (string?)rel.Attribute("Target") ?? "";
            var type = (string?)rel.Attribute("Type") ?? "";
            sb.Append($"<Relationship Id=\"rId{n + ridOffset}\" Type=\"{type}\" Target=\"{target}\"/>");
        }
        return existingRelsXml.Replace("</Relationships>", sb + "</Relationships>");
    }

    private static string EnsureContentType(string contentTypes, string fragment, bool probe = false)
    {
        if (contentTypes.Contains(fragment[..Math.Min(fragment.Length, 60)])) return contentTypes;
        if (probe)
        {
            // fragment like <Default Extension="png" ...>
            var extMatch = Regex.Match(fragment, "Extension=\"([^\"]+)\"");
            if (extMatch.Success && contentTypes.Contains($"Extension=\"{extMatch.Groups[1].Value}\""))
                return contentTypes;
        }
        int idx = contentTypes.LastIndexOf("</Types>", StringComparison.Ordinal);
        if (idx < 0) return contentTypes;
        return contentTypes.Insert(idx, fragment);
    }

    private static int NextMediaIndex(ZipArchive zip)
    {
        int max = 0;
        foreach (var e in zip.Entries)
        {
            var m = Regex.Match(e.FullName, @"^xl/media/image(\d+)\.[^.]+$", RegexOptions.IgnoreCase);
            if (m.Success && int.TryParse(m.Groups[1].Value, out int n)) max = Math.Max(max, n);
        }
        return max + 1;
    }

    private static int NextDrawingIndex(ZipArchive zip)
    {
        int max = 0;
        foreach (var e in zip.Entries)
        {
            var m = Regex.Match(e.FullName, @"^xl/drawings/drawing(\d+)\.xml$", RegexOptions.IgnoreCase);
            if (m.Success && int.TryParse(m.Groups[1].Value, out int n)) max = Math.Max(max, n);
        }
        return max + 1;
    }

    private static async Task<byte[]> ReadEntryAsync(ZipArchiveEntry e, CancellationToken ct)
    {
        await using var s = await e.OpenAsync(ct).ConfigureAwait(false);
        using var ms = new MemoryStream();
        await s.CopyToAsync(ms, ct).ConfigureAwait(false);
        return ms.ToArray();
    }

    private static string GetXmlString(XDocument doc) => doc.ToString(SaveOptions.DisableFormatting);

    /// <summary>Splits a metadata-only worksheet around its empty <c>&lt;sheetData/&gt;</c> element.</summary>
    private static (string Prefix, string Suffix) SplitAtEmptySheetData(string xml)
    {
        // The element may carry a namespace prefix (e.g. MiniExcel emits <x:sheetData/>), so find
        // the local name first and then the surrounding tags.
        int at = xml.IndexOf("sheetData", StringComparison.Ordinal);
        int start = at < 0 ? -1 : xml.LastIndexOf('<', at);
        int gt = at < 0 ? -1 : xml.IndexOf('>', at);
        if (start < 0 || gt < 0 || xml[gt - 1] != '/')
            throw new InvalidDataException("Rendered worksheet has no empty <sheetData/> placeholder.");
        return (xml[..start], xml[(gt + 1)..]);
    }

    private static async Task WriteEntryAsync(ZipArchive zip, string name, byte[] data,
        CompressionLevel level = CompressionLevel.Optimal, CancellationToken ct = default)
    {
        var e = zip.CreateEntry(name, level);
        await using var s = await e.OpenAsync(ct).ConfigureAwait(false);
        await s.WriteAsync(data, ct).ConfigureAwait(false);
    }
}
