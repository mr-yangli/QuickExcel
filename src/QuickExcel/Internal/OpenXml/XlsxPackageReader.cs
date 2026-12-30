using System.IO.Compression;
using System.Text;
using System.Xml;

namespace QuickExcel.Internal.OpenXml;

internal sealed record WorksheetInfo(string Name, string PartPath, string SheetId);

/// <summary>
/// Opens an .xlsx OPC package and exposes forward-only worksheet enumeration. Loads the parts that
/// must be random-accessible (sharedStrings, styles) up front, then streams each sheet with an
/// <see cref="XmlReader"/> so row memory stays O(width), not O(rows).
/// </summary>
internal sealed class XlsxPackageReader : IDisposable, IAsyncDisposable
{
    private readonly ZipArchive _zip;
    private readonly List<WorksheetInfo> _sheets = new();
    private string[]? _sharedStrings;
    private StylesReader? _styles;

    private XlsxPackageReader(ZipArchive zip) => _zip = zip;

    public IReadOnlyList<WorksheetInfo> Sheets => _sheets;

    public static XlsxPackageReader Open(Stream stream)
    {
        var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var reader = new XlsxPackageReader(zip);
        reader.LoadStructure();
        return reader;
    }

    public static async Task<XlsxPackageReader> OpenAsync(Stream stream, CancellationToken ct)
    {
        var zip = await ZipArchive.CreateAsync(stream, ZipArchiveMode.Read, leaveOpen: true, Encoding.UTF8, ct).ConfigureAwait(false);
        var reader = new XlsxPackageReader(zip);
        try
        {
            await reader.LoadStructureAsync(ct).ConfigureAwait(false);
            return reader;
        }
        catch
        {
            await zip.DisposeAsync().ConfigureAwait(false);
            throw;
        }
    }

    private void LoadStructure()
    {
        // workbook.xml: sheet names + their rIds, in document order.
        var wb = Find("xl/workbook.xml");
        if (wb is null) throw new InvalidDataException(ExcelStrings.Get("NotValidXlsx"));
        var declared = new List<(string name, string rid, string sid)>();
        using (var xml = XmlReader.Create(wb.Open(), Settings))
        {
            while (xml.Read())
            {
                if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "sheet")
                    declared.Add((xml.GetAttribute("name") ?? "Sheet", ReadRId(xml), xml.GetAttribute("sheetId") ?? "0"));
            }
        }

        // workbook rels: rId -> target part (relative to xl/).
        var idToTarget = new Dictionary<string, string>();
        var rels = Find("xl/_rels/workbook.xml.rels");
        if (rels is not null)
        {
            using var xml = XmlReader.Create(rels.Open(), Settings);
            while (xml.Read())
                if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "Relationship")
                    idToTarget[xml.GetAttribute("Id") ?? ""] = xml.GetAttribute("Target") ?? "";
        }

        foreach (var (name, rid, sid) in declared)
        {
            string target = idToTarget.TryGetValue(rid, out var t) && t.Length > 0
                ? t
                : $"worksheets/sheet{_sheets.Count + 1}.xml";
            string partPath = target.StartsWith("/") ? target[1..] : "xl/" + target;
            _sheets.Add(new WorksheetInfo(name, partPath, sid));
        }
        if (_sheets.Count == 0)
            throw new InvalidDataException(ExcelStrings.Get("WorkbookDeclaresNoWorksheets"));

        LoadSharedStrings();
        LoadStyles();
    }

    private async Task LoadStructureAsync(CancellationToken ct)
    {
        var wb = Find("xl/workbook.xml");
        if (wb is null) throw new InvalidDataException(ExcelStrings.Get("NotValidXlsx"));
        var declared = new List<(string name, string rid, string sid)>();
        await using (var stream = await wb.OpenAsync(ct).ConfigureAwait(false))
        using (var xml = XmlReader.Create(stream, Settings))
        {
            while (await xml.ReadAsync().ConfigureAwait(false))
            {
                if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "sheet")
                    declared.Add((xml.GetAttribute("name") ?? "Sheet", ReadRId(xml), xml.GetAttribute("sheetId") ?? "0"));
            }
        }

        var idToTarget = new Dictionary<string, string>();
        var rels = Find("xl/_rels/workbook.xml.rels");
        if (rels is not null)
        {
            await using var stream = await rels.OpenAsync(ct).ConfigureAwait(false);
            using var xml = XmlReader.Create(stream, Settings);
            while (await xml.ReadAsync().ConfigureAwait(false))
                if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "Relationship")
                    idToTarget[xml.GetAttribute("Id") ?? ""] = xml.GetAttribute("Target") ?? "";
        }

        foreach (var (name, rid, sid) in declared)
        {
            string target = idToTarget.TryGetValue(rid, out var t) && t.Length > 0
                ? t
                : $"worksheets/sheet{_sheets.Count + 1}.xml";
            string partPath = target.StartsWith("/") ? target[1..] : "xl/" + target;
            _sheets.Add(new WorksheetInfo(name, partPath, sid));
        }
        if (_sheets.Count == 0)
            throw new InvalidDataException(ExcelStrings.Get("WorkbookDeclaresNoWorksheets"));

        await LoadSharedStringsAsync(ct).ConfigureAwait(false);
        await LoadStylesAsync(ct).ConfigureAwait(false);
    }

    private void LoadSharedStrings()
    {
        var sst = Find("xl/sharedStrings.xml");
        if (sst is null) { _sharedStrings = Array.Empty<string>(); return; }
        var list = new List<string>();
        using var xml = XmlReader.Create(sst.Open(), Settings);
        var sb = new System.Text.StringBuilder();
        bool inSi = false;
        while (xml.Read())
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "si") { inSi = true; sb.Clear(); }
            else if (xml.NodeType == XmlNodeType.Text && inSi)
            {
                sb.Append(xml.Value);
            }
            else if (xml.NodeType == XmlNodeType.EndElement && xml.LocalName == "si")
            {
                list.Add(sb.ToString());
                inSi = false;
            }
        }
        _sharedStrings = list.ToArray();
    }

    private async Task LoadSharedStringsAsync(CancellationToken ct)
    {
        var sst = Find("xl/sharedStrings.xml");
        if (sst is null) { _sharedStrings = Array.Empty<string>(); return; }
        var list = new List<string>();
        await using var stream = await sst.OpenAsync(ct).ConfigureAwait(false);
        using var xml = XmlReader.Create(stream, Settings);
        var sb = new System.Text.StringBuilder();
        bool inSi = false;
        while (await xml.ReadAsync().ConfigureAwait(false))
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "si") { inSi = true; sb.Clear(); }
            else if (xml.NodeType == XmlNodeType.Text && inSi)
            {
                sb.Append(xml.Value);
            }
            else if (xml.NodeType == XmlNodeType.EndElement && xml.LocalName == "si")
            {
                list.Add(sb.ToString());
                inSi = false;
            }
        }
        _sharedStrings = list.ToArray();
    }

    private void LoadStyles()
    {
        var st = Find("xl/styles.xml");
        _styles = st is not null ? StylesReader.Parse(st.Open()) : StylesReader.Empty;
    }

    private async Task LoadStylesAsync(CancellationToken ct)
    {
        var st = Find("xl/styles.xml");
        if (st is null) { _styles = StylesReader.Empty; return; }
        await using var stream = await st.OpenAsync(ct).ConfigureAwait(false);
        _styles = await StylesReader.ParseAsync(stream, ct).ConfigureAwait(false);
    }

    public async Task<WorksheetReader> ReadSheetAsync(ImportOptions? options = null, CancellationToken ct = default)
    {
        WorksheetInfo info = ResolveSheet(options);
        var entry = _zip.GetEntry(info.PartPath)
            ?? throw new InvalidDataException(ExcelStrings.Format("WorksheetPartMissing", info.PartPath));
        bool fill = options?.FillMergedCells ?? true;
        List<MergeRange>? merges = fill ? await MergeCellScanner.ScanAsync(entry, ct).ConfigureAwait(false) : null;
        var stream = await entry.OpenAsync(ct).ConfigureAwait(false);
        var xml = XmlReader.Create(stream, Settings);
        return new WorksheetReader(xml, _sharedStrings!, _styles!, merges);
    }

    public WorksheetReader ReadSheet(ImportOptions? options = null)
    {
        WorksheetInfo info = ResolveSheet(options);
        var entry = _zip.GetEntry(info.PartPath)
            ?? throw new InvalidDataException(ExcelStrings.Format("WorksheetPartMissing", info.PartPath));
        bool fill = options?.FillMergedCells ?? true;
        List<MergeRange>? merges = fill ? MergeCellScanner.Scan(entry) : null;
        var xml = XmlReader.Create(entry.Open(), Settings);
        return new WorksheetReader(xml, _sharedStrings!, _styles!, merges);
    }

    /// <summary>Returns anchored images (keyed by zero-based row/col) for the sheet selected in <paramref name="options"/>.</summary>
    public Dictionary<(int row, int col), ExcelImage> ReadImagesFor(ImportOptions? options = null)
    {
        var info = ResolveSheet(options);
        return new SheetImageReader(_zip).ReadAnchored(info.PartPath);
    }

    public async Task<Dictionary<(int row, int col), ExcelImage>> ReadImagesForAsync(ImportOptions? options = null, CancellationToken ct = default)
    {
        var info = ResolveSheet(options);
        return await new SheetImageReader(_zip).ReadAnchoredAsync(info.PartPath, ct).ConfigureAwait(false);
    }

    public ZipArchive Archive => _zip;

    /// <summary>Shared string table, empty when the package stores strings inline.</summary>
    public string[] SharedStrings => _sharedStrings ?? Array.Empty<string>();

    public WorksheetInfo ResolveSheet(string? sheetName)
    {
        return _sheets.Count == 0
            ? throw new InvalidOperationException(ExcelStrings.Get("WorkbookHasNoWorksheets"))
            : sheetName is null
                ? _sheets[0]
                : _sheets.Find(s => string.Equals(s.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                  ?? throw new InvalidOperationException(ExcelStrings.Format("SheetNotFound", sheetName));
    }

    private WorksheetInfo ResolveSheet(ImportOptions? options) => ResolveSheet(options?.SheetName);

    private ZipArchiveEntry? Find(string path) => _zip.GetEntry(path);

    private static string ReadRId(XmlReader xml)
    {
        for (int i = 0; i < xml.AttributeCount; i++)
        {
            xml.MoveToAttribute(i);
            if (xml.LocalName == "id" && xml.NamespaceURI.EndsWith("relationships"))
            {
                string v = xml.Value;
                xml.MoveToElement();
                return v;
            }
            xml.MoveToElement();
        }
        // some writers use r:id without ns detection fallback
        return xml.GetAttribute("r:id") ?? xml.GetAttribute("id") ?? "";
    }

    private static Stream EmptyStream() => new MemoryStream(Array.Empty<byte>());

    internal static readonly XmlReaderSettings Settings = new()
    {
        Async = true,
        IgnoreComments = true,
        IgnoreWhitespace = true,
        DtdProcessing = DtdProcessing.Prohibit,
        CloseInput = true
    };

    public void Dispose() => _zip.Dispose();

    public async ValueTask DisposeAsync() => await _zip.DisposeAsync().ConfigureAwait(false);
}
