using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace SpreadSheetTasks;

/// <summary>
/// An editable in-memory workbook model (the <c>load_workbook</c> analogue):
/// values are loaded per worksheet and edited by A1 coordinate; saving
/// applies only the changed cells through the format updaters, preserving
/// styles, objects and untouched sheets. Remote (http/https) workbooks load
/// read-only and cannot be saved.
/// </summary>
public sealed class Workbook : IDisposable
{
    private string? _sourcePath;
    private bool _isXlsb;
    private bool _isNew;
    private readonly List<Worksheet> _sheets;
    private List<string> _originalSheetOrder;
    private readonly List<NamedStyle> _namedStyles;
    private readonly HashSet<string> _persistedNamedStyles;
    private bool _disposed;

    private Workbook(string? sourcePath, bool isXlsb, List<Worksheet> sheets, bool isNew = false,
        List<NamedStyle>? namedStyles = null)
    {
        _sourcePath = sourcePath;
        _isXlsb = isXlsb;
        _sheets = sheets;
        _isNew = isNew;
        _originalSheetOrder = isNew ? [] : sheets.Select(sheet => sheet.Name).ToList();
        _namedStyles = namedStyles ?? [];
        _persistedNamedStyles = new HashSet<string>(
            isNew ? [] : _namedStyles.Select(style => style.Name),
            StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Creates an empty, unsaved workbook. Add worksheets with
    /// <see cref="AddSheet"/> and persist with <c>Save(path)</c> (.xlsx, .xlsm or .xlsb).
    /// </summary>
    public static Workbook Create() => new(null, false, [], isNew: true);

    /// <summary>Loads a workbook (XLSX, XLSM or XLSB; http/https URIs read-only) into memory.</summary>
    public static Workbook Load(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        bool remote = path.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
            || path.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

        bool isXlsb;
        var sheets = new List<Worksheet>();
        using (var reader = new XlsxOrXlsbReadOrEdit())
        {
            reader.Open(path);
            isXlsb = reader.IsXlsbMode;
            HashSet<string> chartsheetNameSet = remote
                ? new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                : DetectChartsheetNames(Path.GetFullPath(path), isXlsb);
            foreach (string sheetName in reader.GetSheetNames())
            {
                if (chartsheetNameSet.Contains(sheetName))
                    continue;
                try
                {
                    reader.ActualSheetName = sheetName;
                }
                catch (KeyNotFoundException)
                {
                    // A chartsheet (or other non-worksheet) entry the reader
                    // cannot open as a worksheet: it is exposed via Chartsheets.
                    continue;
                }
                var cells = new Dictionary<(int Row, int Column), object?>();
                while (reader.Read())
                {
                    int row = reader.AbsoluteRowIndex;
                    if (row < 0)
                        continue;
                    int baseColumn = Math.Max(0, reader.AbsoluteColumnBase);
                    var values = new object[reader.FieldCount];
                    reader.GetValues(values);
                    for (int i = 0; i < values.Length; i++)
                    {
                        object? value = values[i] is DBNull ? null : values[i];
                        if (value is not null)
                            cells[(row, baseColumn + i)] = value;
                    }
                }
                sheets.Add(new Worksheet(sheetName, cells));
            }
        }
        List<NamedStyle> namedStyles = remote
            ? []
            : ParseNamedStyles(Path.GetFullPath(path), isXlsb);
        var workbook = new Workbook(remote ? null : Path.GetFullPath(path), isXlsb, sheets, namedStyles: namedStyles);
        if (!remote)
        {
            workbook.ParseLoadedPivots(Path.GetFullPath(path), isXlsb);
            workbook.ParseLoadedSlicers(Path.GetFullPath(path), isXlsb);
            workbook.ParseLoadedHyperlinks(Path.GetFullPath(path), isXlsb);
            workbook.ParseLoadedCharts(Path.GetFullPath(path), isXlsb);
        }
        return workbook;
    }

    private readonly List<Chartsheet> _chartsheets = [];

    /// <summary>Chartsheets in this workbook (loaded ones parsed on <see cref="Load"/>; added ones pending save).</summary>
    public IReadOnlyList<Chartsheet> Chartsheets
    {
        get
        {
            ThrowIfDisposed();
            return _chartsheets;
        }
    }

    /// <summary>
    /// Adds a chartsheet holding <paramref name="chart"/> over the source
    /// worksheet's data (first worksheet by default). Written on save
    /// (XLSX workbooks only).
    /// </summary>
    public Chartsheet AddChartsheet(string name, Chart chart, string? sourceSheet = null)
    {
        ThrowIfDisposed();
        ValidateSheetName(name);
        ArgumentNullException.ThrowIfNull(chart);
        if (_sheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase))
            || _chartsheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)))
        {
            throw new ArgumentException($"A sheet named '{name}' already exists.", nameof(name));
        }
        var chartsheet = new Chartsheet(name) { Chart = chart, SourceSheetName = sourceSheet };
        _chartsheets.Add(chartsheet);
        return chartsheet;
    }

    /// <summary>Named cell styles registered on this workbook (Normal first for loaded files).</summary>
    public IReadOnlyList<NamedStyle> NamedStyles
    {
        get
        {
            ThrowIfDisposed();
            return _namedStyles;
        }
    }

    /// <summary>
    /// Registers a named cell style, replacing any style with the same name.
    /// New definitions are written on save: through the streaming writers for
    /// workbooks from <see cref="Create"/>, through the format updaters for
    /// loaded workbooks.
    /// </summary>
    public void AddNamedStyle(NamedStyle style)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(style);
        int existing = _namedStyles.FindIndex(entry =>
            string.Equals(entry.Name, style.Name, StringComparison.OrdinalIgnoreCase));
        if (existing >= 0)
            _namedStyles[existing] = style;
        else
            _namedStyles.Add(style);
    }

    private static List<NamedStyle> ParseNamedStyles(string fullPath, bool isXlsb)
    {
        try
        {
            using var archive = ZipFile.OpenRead(fullPath);
            if (isXlsb)
            {
                var entry = archive.GetEntry("xl/styles.bin");
                if (entry is null)
                    return [];
                using var stream = entry.Open();
                using var memory = new MemoryStream();
                stream.CopyTo(memory);
                byte[] data = memory.ToArray();
                var result = new List<NamedStyle>();
                foreach (var record in XlsbFormulaContext.ReadRecords(data))
                {
                    if (record.Id != 0x30 || record.DataEnd - record.DataStart < 12)
                        continue;
                    uint ixf = BitConverter.ToUInt32(data, record.DataStart);
                    ushort grbit = BitConverter.ToUInt16(data, record.DataStart + 4);
                    byte builtin = data[record.DataStart + 6];
                    uint count = BitConverter.ToUInt32(data, record.DataStart + 8);
                    int available = (record.DataEnd - record.DataStart - 12) / 2;
                    string name = Encoding.Unicode.GetString(data, record.DataStart + 12, (int)Math.Min(count, (uint)available) * 2);
                    if (name.Length == 0)
                        continue;
                    _ = ixf;
                    result.Add(new NamedStyle(name)
                    {
                        BuiltinId = (grbit & 0x01) != 0 ? builtin : null,
                        Hidden = (grbit & 0x02) != 0,
                    });
                }
                return result;
            }

            var stylesEntry = archive.GetEntry("xl/styles.xml");
            if (stylesEntry is null)
                return [];
            using var stylesStream = stylesEntry.Open();
            XDocument document = XDocument.Load(stylesStream);
            XElement root = document.Root!;
            XNamespace ns = root.Name.Namespace;
            var formats = new Dictionary<int, string>();
            foreach (XElement numFmt in root.Element(ns + "numFmts")?.Elements(ns + "numFmt") ?? [])
            {
                if (int.TryParse(numFmt.Attribute("numFmtId")?.Value, out int id)
                    && numFmt.Attribute("formatCode")?.Value is { } code)
                {
                    formats[id] = code;
                }
            }
            var fonts = new List<Font?>();
            foreach (XElement fontElement in root.Element(ns + "fonts")?.Elements(ns + "font") ?? [])
                fonts.Add(ParseFont(fontElement, ns));
            var fills = new List<IFill?>();
            foreach (XElement fillElement in root.Element(ns + "fills")?.Elements(ns + "fill") ?? [])
                fills.Add(ParseFill(fillElement, ns));
            var styleXfs = root.Element(ns + "cellStyleXfs")?.Elements(ns + "xf").ToList() ?? [];
            var result2 = new List<NamedStyle>();
            foreach (XElement cellStyle in root.Element(ns + "cellStyles")?.Elements(ns + "cellStyle") ?? [])
            {
                string name = cellStyle.Attribute("name")?.Value ?? string.Empty;
                if (name.Length == 0)
                    continue;
                int ixf = int.TryParse(cellStyle.Attribute("xfId")?.Value, out int parsed) ? parsed : 0;
                var named = new NamedStyle(name)
                {
                    BuiltinId = int.TryParse(cellStyle.Attribute("builtinId")?.Value, out int builtin) ? builtin : null,
                    Hidden = cellStyle.Attribute("hidden")?.Value is "1" or "true",
                };
                if (ixf >= 0 && ixf < styleXfs.Count)
                {
                    XElement xf = styleXfs[ixf];
                    named.Font = fonts.ElementAtOrDefault(GetInt(xf, "fontId")) ?? fonts.ElementAtOrDefault(0);
                    named.Fill = fills.ElementAtOrDefault(GetInt(xf, "fillId"));
                    int numFmtId = GetInt(xf, "numFmtId");
                    named.NumberFormat = numFmtId != 0 && formats.TryGetValue(numFmtId, out string? code) ? code : null;
                    named.Alignment = ParseAlignment(xf.Element(ns + "alignment"), ns);
                    named.Protection = ParseProtection(xf.Element(ns + "protection"));
                }
                result2.Add(named);
            }
            return result2;
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or System.Xml.XmlException)
        {
            return [];
        }
    }

    private void ParseLoadedPivots(string fullPath, bool isXlsb)
    {
        try
        {
            using var archive = ZipFile.OpenRead(fullPath);
            Dictionary<string, List<PivotInfo>> bySheet = isXlsb
                ? ParsePivotsXlsb(archive)
                : ParsePivotsXlsx(archive);
            foreach (Worksheet sheet in _sheets)
            {
                if (bySheet.TryGetValue(sheet.Name, out var pivots))
                {
                    foreach (PivotInfo pivot in pivots)
                        pivot.AcceptDefinition();
                    sheet.SetPivots(pivots);
                }
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or System.Xml.XmlException or KeyNotFoundException)
        {
            // Pivot exposure is best-effort; values remain loadable without it.
        }
    }

    private static byte[]? ReadEntryBytes(ZipArchive archive, string name)
    {
        var entry = archive.GetEntry(name);
        if (entry is null)
            return null;
        using var stream = entry.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    private static Dictionary<string, string> ReadRelationships(ZipArchive archive, string relsPath)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        byte[]? bytes = ReadEntryBytes(archive, relsPath);
        if (bytes is null)
            return result;
        using var stream = new MemoryStream(bytes, writable: false);
        XDocument document = XDocument.Load(stream);
        XNamespace ns = document.Root!.Name.Namespace;
        foreach (XElement rel in document.Root.Elements(ns + "Relationship"))
        {
            string id = rel.Attribute("Id")?.Value ?? string.Empty;
            string target = rel.Attribute("Target")?.Value ?? string.Empty;
            string type = rel.Attribute("Type")?.Value ?? string.Empty;
            result[id] = target;
            _ = type;
        }
        return result;
    }

    private static string NormalizePivotTarget(string baseDirectory, string target)
    {
        if (target.StartsWith('/'))
            return target[1..];
        var parts = new List<string>(baseDirectory.Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (string segment in target.Split('/'))
        {
            if (segment is "." or "")
                continue;
            if (segment == "..")
            {
                if (parts.Count > 0)
                    parts.RemoveAt(parts.Count - 1);
            }
            else
            {
                parts.Add(segment);
            }
        }
        return string.Join('/', parts);
    }

    private static Dictionary<string, List<PivotInfo>> ParsePivotsXlsx(ZipArchive archive)
    {
        var bySheet = new Dictionary<string, List<PivotInfo>>(StringComparer.OrdinalIgnoreCase);
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.xml");
        if (workbookBytes is null)
            return bySheet;
        XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var wbStream = new MemoryStream(workbookBytes, writable: false);
        XDocument workbook = XDocument.Load(wbStream);
        XNamespace ns = workbook.Root!.Name.Namespace;
        Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.xml.rels");

        var formats = new Dictionary<int, string>();
        if (ReadEntryBytes(archive, "xl/styles.xml") is { } stylesBytes)
        {
            using var stylesStream = new MemoryStream(stylesBytes, writable: false);
            var stylesDoc = XDocument.Load(stylesStream);
            XNamespace stylesNs = stylesDoc.Root!.Name.Namespace;
            foreach (XElement numFmt in stylesDoc.Root.Element(stylesNs + "numFmts")?.Elements(stylesNs + "numFmt") ?? [])
            {
                if (int.TryParse(numFmt.Attribute("numFmtId")?.Value, out int id)
                    && numFmt.Attribute("formatCode")?.Value is { } code)
                {
                    formats[id] = code;
                }
            }
        }

        // Cache definitions by cacheId.
        var caches = new Dictionary<int, (string? Table, string? Sheet, string? Ref, List<string> Fields, List<List<object?>> Shared)>();
        foreach (XElement cache in workbook.Root.Element(ns + "pivotCaches")?.Elements(ns + "pivotCache") ?? [])
        {
            int cacheId = int.TryParse(cache.Attribute("cacheId")?.Value, out int parsed) ? parsed : -1;
            string? rid = cache.Attribute(relNs + "id")?.Value;
            if (rid is null || !wbRels.TryGetValue(rid, out string? target))
                continue;
            string cachePath = NormalizePivotTarget("xl", target);
            (string? Table, string? Sheet, string? Ref, List<string> Fields, List<List<object?>> Shared) info = (null, null, null, [], []);
            if (ReadEntryBytes(archive, cachePath) is { } cacheBytes)
            {
                using var cacheStream = new MemoryStream(cacheBytes, writable: false);
                XDocument cacheDoc = XDocument.Load(cacheStream);
                XNamespace cns = cacheDoc.Root!.Name.Namespace;
                XElement? source = cacheDoc.Root.Element(cns + "cacheSource")?.Element(cns + "worksheetSource");
                if (source is not null)
                {
                    info = (source.Attribute("name")?.Value, source.Attribute("sheet")?.Value,
                        source.Attribute("ref")?.Value, info.Fields, info.Shared);
                }
                var fields = new List<string>();
                var sharedByField = new List<List<object?>>();
                foreach (XElement field in cacheDoc.Root.Element(cns + "cacheFields")?.Elements(cns + "cacheField") ?? [])
                {
                    fields.Add(field.Attribute("name")?.Value ?? field.Attribute("caption")?.Value ?? string.Empty);
                    var items = new List<object?>();
                    XElement? sharedItems = field.Element(cns + "sharedItems");
                    if (sharedItems is not null)
                    {
                        foreach (XElement item in sharedItems.Elements())
                        {
                            string? v = item.Attribute("v")?.Value;
                            items.Add(item.Name.LocalName switch
                            {
                                "s" => v,
                                "n" => double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out double dv) ? dv : v,
                                "b" => v is "1" or "true",
                                "d" => DateTime.TryParse(v, CultureInfo.InvariantCulture,
                                    DateTimeStyles.RoundtripKind, out DateTime dt) ? dt : v,
                                "e" => "\u0001error:" + v,
                                _ => null,
                            });
                        }
                    }
                    sharedByField.Add(items);
                }
                info.Fields = fields;
                info.Shared = sharedByField;
            }
            caches[cacheId] = info;
        }

        foreach (XElement sheetElement in workbook.Root.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
        {
            string sheetName = sheetElement.Attribute("name")?.Value ?? string.Empty;
            string? rid = sheetElement.Attribute(relNs + "id")?.Value;
            if (rid is null || !wbRels.TryGetValue(rid, out string? sheetTarget))
                continue;
            string sheetPath = NormalizePivotTarget("xl", sheetTarget);
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            string fileName = sheetPath[(sheetPath.LastIndexOf('/') + 1)..];
            Dictionary<string, string> sheetRels = ReadRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            var pivots = new List<PivotInfo>();
            foreach (string relTarget in sheetRels.Values)
            {
                if (!relTarget.Contains("pivotTables/", StringComparison.Ordinal))
                    continue;
                string pivotPath = NormalizePivotTarget(directory, relTarget);
                if (ReadEntryBytes(archive, pivotPath) is not { } pivotBytes)
                    continue;
                pivots.Add(ParsePivotTableXml(pivotBytes, caches, formats));
            }
            if (pivots.Count > 0)
                bySheet[sheetName] = pivots;
        }
        return bySheet;
    }

    private static PivotInfo ParsePivotTableXml(byte[] bytes, Dictionary<int, (string? Table, string? Sheet, string? Ref, List<string> Fields, List<List<object?>> Shared)> caches, Dictionary<int, string> formats)
    {
        using var stream = new MemoryStream(bytes, writable: false);
        XDocument document = XDocument.Load(stream);
        XElement root = document.Root!;
        XNamespace ns = root.Name.Namespace;
        int cacheId = int.TryParse(root.Attribute("cacheId")?.Value, out int parsed) ? parsed : -1;
        caches.TryGetValue(cacheId, out var cache);
        List<int> Indexes(string container, string child, string attr)
        {
            var result = new List<int>();
            foreach (XElement e in root.Element(ns + container)?.Elements(ns + child) ?? [])
            {
                if (int.TryParse(e.Attribute(attr)?.Value, out int v))
                    result.Add(v);
            }
            return result;
        }
        var values = new List<PivotValueInfo>();
        foreach (XElement dataField in root.Element(ns + "dataFields")?.Elements(ns + "dataField") ?? [])
        {
            string? fld = dataField.Attribute("fld")?.Value ?? dataField.Attribute("fldGroup")?.Value;
            int fieldIndex = int.TryParse(fld, out int fv) ? fv : -1;
            int numFmtId = int.TryParse(dataField.Attribute("numFmtId")?.Value, out int nf) ? nf : 0;
            values.Add(new PivotValueInfo(
                fieldIndex,
                dataField.Attribute("subtotal")?.Value ?? "sum",
                dataField.Attribute("name")?.Value,
                numFmtId != 0 && formats.TryGetValue(numFmtId, out string? code) ? code : null));
        }
        return new PivotInfo
        {
            Name = root.Attribute("name")?.Value ?? string.Empty,
            OriginalName = root.Attribute("name")?.Value ?? string.Empty,
            CacheId = cacheId,
            LocationRef = root.Element(ns + "location")?.Attribute("ref")?.Value,
            SourceTableName = cache.Table,
            SourceSheetName = cache.Sheet,
            SourceRef = cache.Ref,
            FieldNames = cache.Fields ?? [],
            RowFieldIndexes = Indexes("rowFields", "field", "x"),
            ColumnFieldIndexes = Indexes("colFields", "field", "x"),
            PageFieldIndexes = Indexes("pageFields", "pageField", "field"),
            Values = values,
            SurgicalLayout = BuildXlsxSurgicalLayout(root, ns, cache.Shared),
        };
    }

    private static PivotSurgicalLayout? BuildXlsxSurgicalLayout(
        XElement root, XNamespace ns, List<List<object?>> sharedByField)
    {
        XElement? location = root.Element(ns + "location");
        string? locationRef = location?.Attribute("ref")?.Value;
        if (locationRef is null)
            return null;
        var bounds = A1Reference.ParseRangeBounds(locationRef);
        int firstDataRowRel = int.TryParse(location?.Attribute("firstDataRow")?.Value, out int fdr) ? fdr : 1;
        int firstDataColRel = int.TryParse(location?.Attribute("firstDataCol")?.Value, out int fdc) ? fdc : 1;
        List<(int Repeat, bool Grand, int[] Indexes)> Lines(string container)
        {
            var result = new List<(int, bool, int[])>();
            foreach (XElement line in root.Element(ns + container)?.Elements(ns + "i") ?? [])
            {
                int repeat = int.TryParse(line.Attribute("r")?.Value, out int r) ? r : 0;
                bool grand = line.Attribute("t")?.Value == "grand";
                int[] indexes = line.Elements(ns + "x")
                    .Select(x => int.TryParse(x.Attribute("v")?.Value, out int v) ? v : 0)
                    .ToArray();
                result.Add((repeat, grand, indexes));
            }
            return result;
        }
        var rowLines = Lines("rowItems");
        if (rowLines.Count == 0)
            return null;
        return new PivotSurgicalLayout
        {
            RowLines = rowLines,
            ColLines = Lines("colItems"),
            FirstDataRow = bounds.FirstRow + firstDataRowRel,
            FirstDataCol = bounds.FirstColumn + firstDataColRel,
            SharedItemsByField = sharedByField,
        };
    }

    private static (string Value, int Next) ReadWideString(byte[] data, int offset, int end)
    {
        if (offset + 4 > end)
            return (string.Empty, end);
        uint count = BitConverter.ToUInt32(data, offset);
        offset += 4;
        int available = Math.Max(0, (end - offset) / 2);
        int take = (int)Math.Min(count, (uint)available);
        return (Encoding.Unicode.GetString(data, offset, take * 2), offset + take * 2);
    }

    private static Dictionary<string, List<PivotInfo>> ParsePivotsXlsb(ZipArchive archive)
    {
        var bySheet = new Dictionary<string, List<PivotInfo>>(StringComparer.OrdinalIgnoreCase);
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.bin");
        if (workbookBytes is null)
            return bySheet;
        Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.bin.rels");

        // Sheet relId -> sheet name from BrtBundleSh (0x9C) records.
        var sheetNameByPart = new Dictionary<string, string>(StringComparer.Ordinal);
        var cachePartByCacheId = new Dictionary<int, string>();
        var workbookRecords = XlsbFormulaContext.ReadRecords(workbookBytes);
        for (int i = 0; i < workbookRecords.Count; i++)
        {
            var record = workbookRecords[i];
            if (record.Id == 0x9C && record.DataEnd - record.DataStart >= 12)
            {
                int cursor = record.DataStart + 8;
                (string relId, int afterRel) = ReadWideString(workbookBytes, cursor, record.DataEnd);
                (string name, _) = ReadWideString(workbookBytes, cursor + 4 + relId.Length * 2, record.DataEnd);
                _ = afterRel;
                if (relId.Length > 0 && wbRels.TryGetValue(relId, out string? target))
                    sheetNameByPart[NormalizePivotTarget("xl", target)] = name;
            }
            else if (record.Id == 0x182 && record.DataEnd - record.DataStart >= 8)
            {
                int cacheId = (int)BitConverter.ToUInt32(workbookBytes, record.DataStart);
                (string relId, _) = ReadWideString(workbookBytes, record.DataStart + 4, record.DataEnd);
                if (wbRels.TryGetValue(relId, out string? target))
                    cachePartByCacheId[cacheId] = NormalizePivotTarget("xl", target);
            }
        }

        // Cache definitions: source (0xBB: table form [01 00 00]+wide name, or
        // range form [00 00 02]+wide sheet name+Rfx) + field names (0xB7 wide at offset 20)
        // + shared items per field (records between 0xBD stats header and 0xBE).
        var caches = new Dictionary<int, (string? Table, string? Sheet, string? Ref, List<string> Fields, List<List<object?>> Shared)>();
        foreach (var (cacheId, cachePath) in cachePartByCacheId)
        {
            string? table = null;
            string? sourceSheet = null;
            string? sourceRef = null;
            var fields = new List<string>();
            var sharedByField = new List<List<object?>>();
            if (ReadEntryBytes(archive, cachePath) is { } cacheBytes)
            {
                List<object?>? currentItems = null;
                foreach (var record in XlsbFormulaContext.ReadRecords(cacheBytes))
                {
                    if (record.Id == 0xBB && record.DataEnd - record.DataStart > 3)
                    {
                        (string wideValue, int afterWide) = ReadWideString(cacheBytes, record.DataStart + 3, record.DataEnd);
                        if (cacheBytes[record.DataStart] == 0 && record.DataEnd - afterWide >= 16)
                        {
                            uint firstRow = BitConverter.ToUInt32(cacheBytes, afterWide);
                            uint lastRow = BitConverter.ToUInt32(cacheBytes, afterWide + 4);
                            uint firstCol = BitConverter.ToUInt32(cacheBytes, afterWide + 8);
                            uint lastCol = BitConverter.ToUInt32(cacheBytes, afterWide + 12);
                            sourceSheet = wideValue;
                            sourceRef = $"{UpdaterXmlUtils.ColumnToLetters((int)firstCol)}{firstRow + 1}:"
                                + $"{UpdaterXmlUtils.ColumnToLetters((int)lastCol)}{lastRow + 1}";
                        }
                        else
                        {
                            table = wideValue;
                        }
                    }
                    else if (record.Id == 0xB7 && record.DataEnd - record.DataStart > 20)
                    {
                        fields.Add(ReadWideString(cacheBytes, record.DataStart + 20, record.DataEnd).Value);
                        currentItems = [];
                        sharedByField.Add(currentItems);
                    }
                    else if (record.Id == 0xBE)
                    {
                        currentItems = null;
                    }
                    else if (currentItems is not null && record.Id is 0x14 or 0x15 or 0x16 or 0x17 or 0x18 or 0x19)
                    {
                        currentItems.Add(record.Id switch
                        {
                            0x14 => null,
                            0x15 => record.DataEnd - record.DataStart >= 8
                                ? BitConverter.ToDouble(cacheBytes, record.DataStart)
                                : null,
                            0x16 => record.DataEnd > record.DataStart && cacheBytes[record.DataStart] == 1,
                            0x17 => "\u0001error",
                            0x19 => ParseXlsbDatePayload(cacheBytes, record.DataStart, record.DataEnd),
                            _ => ReadWideString(cacheBytes, record.DataStart, record.DataEnd).Value,
                        });
                    }
                }
            }
            caches[cacheId] = (table, sourceSheet, sourceRef, fields, sharedByField);
        }

        var formats = new Dictionary<int, string>();
        if (ReadEntryBytes(archive, "xl/styles.bin") is { } stylesBytes2)
        {
            foreach (var record in XlsbFormulaContext.ReadRecords(stylesBytes2))
            {
                if (record.Id == 0x2C && record.DataEnd - record.DataStart >= 2)
                {
                    int ifmt = BitConverter.ToUInt16(stylesBytes2, record.DataStart);
                    formats[ifmt] = ReadWideString(stylesBytes2, record.DataStart + 2, record.DataEnd).Value;
                }
            }
        }

        string[] functions = ["sum", "count", "average", "max", "min"];
        foreach (string sheetPart in sheetNameByPart.Keys.ToList())
        {
            if (!sheetNameByPart.TryGetValue(sheetPart, out string? sheetName))
                continue;
            string directory = sheetPart[..sheetPart.LastIndexOf('/')];
            string fileName = sheetPart[(sheetPart.LastIndexOf('/') + 1)..];
            Dictionary<string, string> sheetRels = ReadRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            var pivots = new List<PivotInfo>();
            foreach (string relTarget in sheetRels.Values)
            {
                if (!relTarget.Contains("pivotTables/", StringComparison.Ordinal))
                    continue;
                string pivotPath = NormalizePivotTarget(directory, relTarget);
                if (ReadEntryBytes(archive, pivotPath) is not { } pivotBytes)
                    continue;
                string name = string.Empty;
                int cacheId = -1;
                string? locationRef = null;
                string? caption = null;
                var rowFields = new List<int>();
                var colFields = new List<int>();
                var pageFields = new List<int>();
                var values = new List<PivotValueInfo>();
                int fieldIndex = 0;
                foreach (var record in XlsbFormulaContext.ReadRecords(pivotBytes))
                {
                    int payloadLength = record.DataEnd - record.DataStart;
                    switch (record.Id)
                    {
                        case 0x118 when payloadLength >= 32:
                            cacheId = (int)BitConverter.ToUInt32(pivotBytes, record.DataStart + 28);
                            (name, int afterName) = ReadWideString(pivotBytes, record.DataStart + 32, record.DataEnd);
                            (caption, _) = ReadWideString(pivotBytes, afterName, record.DataEnd);
                            break;
                        case 0x13A when payloadLength >= 16:
                            uint firstRow = BitConverter.ToUInt32(pivotBytes, record.DataStart);
                            uint lastRow = BitConverter.ToUInt32(pivotBytes, record.DataStart + 4);
                            uint firstCol = BitConverter.ToUInt32(pivotBytes, record.DataStart + 8);
                            uint lastCol = BitConverter.ToUInt32(pivotBytes, record.DataStart + 12);
                            locationRef = $"{UpdaterXmlUtils.ColumnToLetters((int)firstCol)}{firstRow + 1}:"
                                + $"{UpdaterXmlUtils.ColumnToLetters((int)lastCol)}{lastRow + 1}";
                            break;
                        case 0x11D when payloadLength >= 1:
                            byte axis = pivotBytes[record.DataStart];
                            if ((axis & 0x01) != 0) rowFields.Add(fieldIndex);
                            if ((axis & 0x02) != 0) colFields.Add(fieldIndex);
                            if ((axis & 0x04) != 0) pageFields.Add(fieldIndex);
                            fieldIndex++;
                            break;
                        case 0x121 when payloadLength >= 4:
                            int pageField = (int)BitConverter.ToUInt32(pivotBytes, record.DataStart);
                            if (!pageFields.Contains(pageField))
                                pageFields.Add(pageField);
                            break;
                        case 0x135 when payloadLength >= 4:
                            // BrtRowFields: ordered row field indexes (axis bits alone lose the order).
                            uint rowFieldCount = BitConverter.ToUInt32(pivotBytes, record.DataStart);
                            rowFields.Clear();
                            for (uint k = 0; k < rowFieldCount && record.DataStart + 4 + (int)k * 4 + 4 <= record.DataEnd; k++)
                                rowFields.Add(BitConverter.ToInt32(pivotBytes, record.DataStart + 4 + (int)k * 4));
                            break;
                        case 0x137 when payloadLength >= 4:
                            // BrtColFields: ordered column field indexes (-2 = values pseudo-field).
                            uint colFieldCount = BitConverter.ToUInt32(pivotBytes, record.DataStart);
                            colFields.Clear();
                            for (uint k = 0; k < colFieldCount && record.DataStart + 4 + (int)k * 4 + 4 <= record.DataEnd; k++)
                            {
                                int f = BitConverter.ToInt32(pivotBytes, record.DataStart + 4 + (int)k * 4);
                                if (f >= 0)
                                    colFields.Add(f);
                            }
                            break;
                        case 0x125 when payloadLength >= 25:
                            int valueField = (int)BitConverter.ToUInt32(pivotBytes, record.DataStart);
                            uint subtotal = BitConverter.ToUInt32(pivotBytes, record.DataStart + 4);
                            string fn = subtotal < (uint)functions.Length ? functions[(int)subtotal] : "sum";
                            (string valueCaption, _) = ReadWideString(pivotBytes, record.DataStart + 25, record.DataEnd);
                            uint valueNumFmt = BitConverter.ToUInt32(pivotBytes, record.DataStart + 20);
                            values.Add(new PivotValueInfo(valueField, fn, valueCaption.Length > 0 ? valueCaption : null,
                                valueNumFmt != 0 && formats.TryGetValue((int)valueNumFmt, out string? fmtCode) ? fmtCode : null));
                            break;
                    }
                }
                _ = caption;
                caches.TryGetValue(cacheId, out var cacheInfo);
                pivots.Add(new PivotInfo
                {
                    Name = name,
                    OriginalName = name,
                    CacheId = cacheId,
                    LocationRef = locationRef,
                    SourceTableName = cacheInfo.Table,
                    SourceSheetName = cacheInfo.Sheet,
                    SourceRef = cacheInfo.Ref,
                    FieldNames = cacheInfo.Fields ?? [],
                    RowFieldIndexes = rowFields,
                    ColumnFieldIndexes = colFields,
                    PageFieldIndexes = pageFields,
                    Values = values,
                    SurgicalLayout = ParseXlsbSurgicalLayout(pivotBytes, cacheInfo.Shared ?? []),
                });
            }
            if (pivots.Count > 0)
                bySheet[sheetName] = pivots;
        }
        return bySheet;
    }

    private static object? ParseXlsbDatePayload(byte[] data, int start, int end)
    {
        if (end - start < 8)
            return null;
        int year = BitConverter.ToUInt16(data, start);
        int month = BitConverter.ToUInt16(data, start + 2);
        try
        {
            return new DateTime(year, month, data[start + 4], data[start + 5], data[start + 6], data[start + 7]);
        }
        catch (ArgumentOutOfRangeException)
        {
            return null;
        }
    }

    private static PivotSurgicalLayout? ParseXlsbSurgicalLayout(byte[] pivotBytes, List<List<object?>> sharedByField)
    {
        var records = XlsbFormulaContext.ReadRecords(pivotBytes);
        int firstDataRow = -1;
        int firstDataCol = -1;
        var rowLines = new List<(int, bool, int[])>();
        var colLines = new List<(int, bool, int[])>();
        int i = 0;
        while (i < records.Count)
        {
            var record = records[i];
            if (record.Id == 0x13A && record.DataEnd - record.DataStart >= 28)
            {
                firstDataRow = (int)BitConverter.ToUInt32(pivotBytes, record.DataStart + 20);
                firstDataCol = (int)BitConverter.ToUInt32(pivotBytes, record.DataStart + 24);
                i++;
                continue;
            }
            if (record.Id == 0x12B)
            {
                i++;
                while (i < records.Count && records[i].Id != 0x12C)
                {
                    if (records[i].Id == 0x129 && records[i].DataEnd - records[i].DataStart >= 12)
                    {
                        int repeat = BitConverter.ToUInt16(pivotBytes, records[i].DataStart);
                        ushort kind = BitConverter.ToUInt16(pivotBytes, records[i].DataStart + 2);
                        uint count = BitConverter.ToUInt32(pivotBytes, records[i].DataStart + 4);
                        var indexes = Array.Empty<int>();
                        if (i + 1 < records.Count && records[i + 1].Id == 0x184)
                        {
                            var idxRecord = records[i + 1];
                            indexes = new int[Math.Min(count, (uint)((idxRecord.DataEnd - idxRecord.DataStart) / 4))];
                            for (int k = 0; k < indexes.Length; k++)
                                indexes[k] = BitConverter.ToInt32(pivotBytes, idxRecord.DataStart + k * 4);
                        }
                        rowLines.Add((repeat, kind == 0x0D, indexes));
                    }
                    i++;
                }
                continue;
            }
            if (record.Id == 0x12D)
            {
                i++;
                while (i < records.Count && records[i].Id != 0x12E)
                {
                    if (records[i].Id == 0x129 && records[i].DataEnd - records[i].DataStart >= 12)
                    {
                        int repeat = BitConverter.ToUInt16(pivotBytes, records[i].DataStart);
                        ushort kind = BitConverter.ToUInt16(pivotBytes, records[i].DataStart + 2);
                        uint count = BitConverter.ToUInt32(pivotBytes, records[i].DataStart + 4);
                        var indexes = Array.Empty<int>();
                        if (i + 1 < records.Count && records[i + 1].Id == 0x184)
                        {
                            var idxRecord = records[i + 1];
                            indexes = new int[Math.Min(count, (uint)((idxRecord.DataEnd - idxRecord.DataStart) / 4))];
                            for (int k = 0; k < indexes.Length; k++)
                                indexes[k] = BitConverter.ToInt32(pivotBytes, idxRecord.DataStart + k * 4);
                        }
                        colLines.Add((repeat, kind == 0x0D, indexes));
                    }
                    i++;
                }
                continue;
            }
            i++;
        }
        if (rowLines.Count == 0 || firstDataRow < 0)
            return null;
        return new PivotSurgicalLayout
        {
            RowLines = rowLines,
            ColLines = colLines,
            FirstDataRow = firstDataRow,
            FirstDataCol = firstDataCol,
            SharedItemsByField = sharedByField,
        };
    }

    private static HashSet<string> DetectChartsheetNames(string fullPath, bool isXlsb)
    {
        var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var archive = ZipFile.OpenRead(fullPath);
            if (isXlsb)
            {
                byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.bin");
                if (workbookBytes is null)
                    return result;
                Dictionary<string, string> relTypes = ReadTypedRelationships(archive, "xl/_rels/workbook.bin.rels")
                    .ToDictionary(r => r.Id, r => r.Type, StringComparer.Ordinal);
                foreach (var record in XlsbFormulaContext.ReadRecords(workbookBytes))
                {
                    if (record.Id != 0x9C || record.DataEnd - record.DataStart < 12)
                        continue;
                    int cursor = record.DataStart + 8;
                    (string relId, int afterRel) = ReadWideString(workbookBytes, cursor, record.DataEnd);
                    (string name, _) = ReadWideString(workbookBytes, afterRel, record.DataEnd);
                    if (relTypes.TryGetValue(relId, out string? type)
                        && type.EndsWith("/chartsheet", StringComparison.Ordinal))
                    {
                        result.Add(name);
                    }
                }
            }
            else
            {
                byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.xml");
                if (workbookBytes is null)
                    return result;
                XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                Dictionary<string, string> relTypes = ReadTypedRelationships(archive, "xl/_rels/workbook.xml.rels")
                    .ToDictionary(r => r.Id, r => r.Type, StringComparer.Ordinal);
                using var wbStream = new MemoryStream(workbookBytes, writable: false);
                XDocument workbook = XDocument.Load(wbStream);
                XNamespace ns = workbook.Root!.Name.Namespace;
                foreach (XElement sheetElement in workbook.Root.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
                {
                    string? rid = sheetElement.Attribute(relNs + "id")?.Value;
                    if (rid is not null && relTypes.TryGetValue(rid, out string? type)
                        && type.EndsWith("/chartsheet", StringComparison.Ordinal))
                    {
                        result.Add(sheetElement.Attribute("name")?.Value ?? string.Empty);
                    }
                }
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or System.Xml.XmlException)
        {
            // Detection is best-effort; the per-sheet catch in Load is the fallback.
        }
        return result;
    }

    private void ParseLoadedCharts(string fullPath, bool isXlsb)
    {
        try
        {
            using var archive = ZipFile.OpenRead(fullPath);
            (Dictionary<string, List<ChartInfo>> bySheet, List<string> chartsheetNames) =
                ParseChartsCommon(archive, isXlsb);
            foreach (Worksheet sheet in _sheets)
            {
                if (bySheet.TryGetValue(sheet.Name, out var charts))
                {
                    foreach (ChartInfo chart in charts)
                        chart.AcceptEdits();
                    sheet.SetCharts(charts);
                }
            }
            foreach (string chartsheetName in chartsheetNames)
            {
                _chartsheets.Add(new Chartsheet(chartsheetName)
                {
                    LoadedChart = bySheet.TryGetValue(chartsheetName, out var charts) ? charts.FirstOrDefault() : null,
                    Saved = true,
                });
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or System.Xml.XmlException or KeyNotFoundException)
        {
            // Chart exposure is best-effort, like the other object parsers.
        }
    }

    private static (Dictionary<string, List<ChartInfo>> BySheet, List<string> ChartsheetNames) ParseChartsCommon(ZipArchive archive, bool isXlsb)
    {
        var bySheet = new Dictionary<string, List<ChartInfo>>(StringComparer.OrdinalIgnoreCase);
        var chartsheetNames = new List<string>();
        var sheetNameByPart = new Dictionary<string, string>(StringComparer.Ordinal);
        if (isXlsb)
        {
            byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.bin");
            if (workbookBytes is null)
                return (bySheet, chartsheetNames);
            Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.bin.rels");
            Dictionary<string, string> wbRelTypes = ReadTypedRelationships(archive, "xl/_rels/workbook.bin.rels")
                .ToDictionary(r => r.Id, r => r.Type, StringComparer.Ordinal);
            foreach (var record in XlsbFormulaContext.ReadRecords(workbookBytes))
            {
                if (record.Id != 0x9C || record.DataEnd - record.DataStart < 12)
                    continue;
                int cursor = record.DataStart + 8;
                (string relId, int afterRel) = ReadWideString(workbookBytes, cursor, record.DataEnd);
                (string name, _) = ReadWideString(workbookBytes, afterRel, record.DataEnd);
                if (relId.Length > 0 && wbRels.TryGetValue(relId, out string? target))
                {
                    sheetNameByPart[NormalizePivotTarget("xl", target)] = name;
                    if (wbRelTypes.TryGetValue(relId, out string? relType)
                        && relType.EndsWith("/chartsheet", StringComparison.Ordinal))
                    {
                        chartsheetNames.Add(name);
                    }
                }
            }
        }
        else
        {
            byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.xml");
            if (workbookBytes is null)
                return (bySheet, chartsheetNames);
            XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            using var wbStream = new MemoryStream(workbookBytes, writable: false);
            XDocument workbook = XDocument.Load(wbStream);
            XNamespace ns = workbook.Root!.Name.Namespace;
            Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.xml.rels");
            Dictionary<string, string> wbRelTypes = ReadTypedRelationships(archive, "xl/_rels/workbook.xml.rels")
                .ToDictionary(r => r.Id, r => r.Type, StringComparer.Ordinal);
            foreach (XElement sheetElement in workbook.Root.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
            {
                string sheetName = sheetElement.Attribute("name")?.Value ?? string.Empty;
                string? rid = sheetElement.Attribute(relNs + "id")?.Value;
                if (rid is not null && wbRels.TryGetValue(rid, out string? target))
                {
                    sheetNameByPart[NormalizePivotTarget("xl", target)] = sheetName;
                    if (wbRelTypes.TryGetValue(rid, out string? relType)
                        && relType.EndsWith("/chartsheet", StringComparison.Ordinal))
                    {
                        chartsheetNames.Add(sheetName);
                    }
                }
            }
        }

        foreach ((string sheetPart, string sheetName) in sheetNameByPart)
        {
            string directory = sheetPart[..sheetPart.LastIndexOf('/')];
            string fileName = sheetPart[(sheetPart.LastIndexOf('/') + 1)..];
            var sheetRels = ReadTypedRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            string? drawingPart = null;
            foreach (var (_, target, type) in sheetRels)
            {
                if (type.EndsWith("/drawing", StringComparison.Ordinal))
                    drawingPart = NormalizePivotTarget(directory, target);
            }
            if (drawingPart is null || ReadEntryBytes(archive, drawingPart) is not { } drawingBytes)
                continue;
            string drawingDirectory = drawingPart[..drawingPart.LastIndexOf('/')];
            string drawingFile = drawingPart[(drawingPart.LastIndexOf('/') + 1)..];
            Dictionary<string, string> drawingRels = ReadRelationships(archive, $"{drawingDirectory}/_rels/{drawingFile}.rels");
            using var drawingStream = new MemoryStream(drawingBytes, writable: false);
            XDocument drawing = XDocument.Load(drawingStream);
            var charts = new List<ChartInfo>();
            foreach (XElement anchorElement in drawing.Root!.Descendants()
                .Where(e => e.Name.LocalName is "oneCellAnchor" or "twoCellAnchor" or "absoluteAnchor"))
            {
                string? name = anchorElement.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("name")?.Value;
                XElement? chartElement = anchorElement.Descendants().FirstOrDefault(e => e.Name.LocalName == "chart");
                if (name is null || chartElement is null)
                    continue;
                string? relId = chartElement.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
                if (relId is null || !drawingRels.TryGetValue(relId, out string? chartTarget))
                    continue;
                string chartPart = NormalizePivotTarget(drawingDirectory, chartTarget);
                if (ReadEntryBytes(archive, chartPart) is not { } chartBytes)
                    continue;
                string? anchor = null;
                XElement? from = anchorElement.Descendants().FirstOrDefault(e => e.Name.LocalName == "from");
                if (from is not null
                    && int.TryParse(from.Descendants().FirstOrDefault(e => e.Name.LocalName == "col")?.Value, out int col)
                    && int.TryParse(from.Descendants().FirstOrDefault(e => e.Name.LocalName == "row")?.Value, out int row))
                {
                    anchor = $"{UpdaterXmlUtils.ColumnToLetters(col)}{row + 1}";
                }
                charts.Add(ParseChartXml(chartBytes, name, anchor));
            }
            if (charts.Count > 0)
                bySheet[sheetName] = charts;
        }
        return (bySheet, chartsheetNames);
    }

    private static ChartInfo ParseChartXml(byte[] bytes, string name, string? anchor)
    {
        using var stream = new MemoryStream(bytes, writable: false);
        XDocument document = XDocument.Load(stream);
        XElement? chart = document.Descendants().FirstOrDefault(e => e.Name.LocalName == "chart");
        XElement? plotArea = chart?.Descendants().FirstOrDefault(e => e.Name.LocalName == "plotArea");
        XElement? plot = plotArea?.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal));
        string chartType = plot?.Name.LocalName switch
        {
            "barChart" => plot.Descendants().FirstOrDefault(e => e.Name.LocalName == "barDir")?.Attribute("val")?.Value == "bar"
                ? "barh"
                : "bar",
            "lineChart" => "line",
            "areaChart" => "area",
            "pieChart" => "pie",
            "doughnutChart" => "doughnut",
            "scatterChart" => "scatter",
            "radarChart" => "radar",
            var other => other ?? "unknown",
        };
        string? title = null;
        XElement? titleElement = chart?.Elements().FirstOrDefault(e => e.Name.LocalName == "title");
        if (titleElement is not null)
        {
            string text = string.Concat(titleElement.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value));
            title = text.Length > 0 ? text : null;
        }
        var series = new List<ChartSeriesInfo>();
        if (plotArea is not null)
        {
            foreach (XElement ser in plotArea.Descendants().Where(e => e.Name.LocalName == "ser"))
            {
                string? RefOf(string tag)
                    => ser.Elements().FirstOrDefault(e => e.Name.LocalName == tag)
                        ?.Descendants().FirstOrDefault(e => e.Name.LocalName == "f")?.Value;
                XElement? tx = ser.Elements().FirstOrDefault(e => e.Name.LocalName == "tx");
                series.Add(new ChartSeriesInfo
                {
                    TitleFormula = tx?.Descendants().FirstOrDefault(e => e.Name.LocalName == "strRef") is not null
                        ? RefOf("tx")
                        : null,
                    TitleText = tx?.Elements().FirstOrDefault(e => e.Name.LocalName == "v")?.Value,
                    ValuesFormula = RefOf("val") ?? RefOf("yVal"),
                    CategoriesFormula = RefOf("cat"),
                    XValuesFormula = RefOf("xVal"),
                });
            }
        }
        return new ChartInfo
        {
            Name = name,
            Anchor = anchor,
            ChartType = chartType,
            Title = title,
            Series = series,
        };
    }

    private void ParseLoadedHyperlinks(string fullPath, bool isXlsb)
    {
        try
        {
            using var archive = ZipFile.OpenRead(fullPath);
            Dictionary<string, List<HyperlinkInfo>> bySheet = isXlsb
                ? ParseHyperlinksXlsb(archive)
                : ParseHyperlinksXlsx(archive);
            foreach (Worksheet sheet in _sheets)
            {
                if (bySheet.TryGetValue(sheet.Name, out var links))
                    sheet.SetHyperlinks(links);
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or System.Xml.XmlException or KeyNotFoundException)
        {
            // Hyperlink exposure is best-effort, like the other object parsers.
        }
    }

    private Dictionary<string, List<HyperlinkInfo>> ParseHyperlinksXlsx(ZipArchive archive)
    {
        var bySheet = new Dictionary<string, List<HyperlinkInfo>>(StringComparer.OrdinalIgnoreCase);
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.xml");
        if (workbookBytes is null)
            return bySheet;
        XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var wbStream = new MemoryStream(workbookBytes, writable: false);
        XDocument workbook = XDocument.Load(wbStream);
        XNamespace ns = workbook.Root!.Name.Namespace;
        Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.xml.rels");
        foreach (XElement sheetElement in workbook.Root.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
        {
            string sheetName = sheetElement.Attribute("name")?.Value ?? string.Empty;
            string? rid = sheetElement.Attribute(relNs + "id")?.Value;
            if (rid is null || !wbRels.TryGetValue(rid, out string? sheetTarget))
                continue;
            string sheetPath = NormalizePivotTarget("xl", sheetTarget);
            if (ReadEntryBytes(archive, sheetPath) is not { } sheetBytes)
                continue;
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            string fileName = sheetPath[(sheetPath.LastIndexOf('/') + 1)..];
            Dictionary<string, string> sheetRels = ReadRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            using var sheetStream = new MemoryStream(sheetBytes, writable: false);
            XDocument sheetDoc = XDocument.Load(sheetStream);
            XNamespace sns = sheetDoc.Root!.Name.Namespace;
            var links = new List<HyperlinkInfo>();
            foreach (XElement link in sheetDoc.Root.Descendants(sns + "hyperlink"))
            {
                string reference = link.Attribute("ref")?.Value ?? string.Empty;
                string? location = link.Attribute("location")?.Value;
                string? relId = null;
                foreach (XAttribute attr in link.Attributes())
                {
                    if (attr.Name.LocalName == "id")
                        relId = attr.Value;
                }
                string target = location is not null
                    ? "#" + location
                    : relId is not null && sheetRels.TryGetValue(relId, out string? external) ? external : string.Empty;
                if (reference.Length == 0 || target.Length == 0)
                    continue;
                links.Add(new HyperlinkInfo
                {
                    Ref = reference,
                    Target = target,
                    Tooltip = link.Attribute("tooltip")?.Value,
                    Display = link.Attribute("display")?.Value,
                });
            }
            if (links.Count > 0)
                bySheet[sheetName] = links;
        }
        return bySheet;
    }

    private Dictionary<string, List<HyperlinkInfo>> ParseHyperlinksXlsb(ZipArchive archive)
    {
        var bySheet = new Dictionary<string, List<HyperlinkInfo>>(StringComparer.OrdinalIgnoreCase);
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.bin");
        if (workbookBytes is null)
            return bySheet;
        Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.bin.rels");
        var sheetNameByPart = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var record in XlsbFormulaContext.ReadRecords(workbookBytes))
        {
            if (record.Id != 0x9C || record.DataEnd - record.DataStart < 12)
                continue;
            int cursor = record.DataStart + 8;
            (string relId, int afterRel) = ReadWideString(workbookBytes, cursor, record.DataEnd);
            (string name, _) = ReadWideString(workbookBytes, afterRel, record.DataEnd);
            if (relId.Length > 0 && wbRels.TryGetValue(relId, out string? target))
                sheetNameByPart[NormalizePivotTarget("xl", target)] = name;
        }
        foreach ((string sheetPart, string sheetName) in sheetNameByPart)
        {
            if (ReadEntryBytes(archive, sheetPart) is not { } sheetBytes)
                continue;
            string directory = sheetPart[..sheetPart.LastIndexOf('/')];
            string fileName = sheetPart[(sheetPart.LastIndexOf('/') + 1)..];
            Dictionary<string, string> sheetRels = ReadRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            var links = new List<HyperlinkInfo>();
            foreach (var record in XlsbFormulaContext.ReadRecords(sheetBytes))
            {
                if (record.Id != 0x1EE || record.DataEnd - record.DataStart < 16)
                    continue;
                int row = BitConverter.ToInt32(sheetBytes, record.DataStart + 4);
                int column = BitConverter.ToInt32(sheetBytes, record.DataStart + 12);
                int cursor = record.DataStart + 16;
                (string relId, cursor) = ReadWideString(sheetBytes, cursor, record.DataEnd);
                (string location, cursor) = ReadWideString(sheetBytes, cursor, record.DataEnd);
                (string tooltip, cursor) = ReadWideString(sheetBytes, cursor, record.DataEnd);
                (string display, _) = ReadWideString(sheetBytes, cursor, record.DataEnd);
                string target = location.Length > 0
                    ? "#" + location
                    : relId.Length > 0 && sheetRels.TryGetValue(relId, out string? external) ? external : string.Empty;
                if (target.Length == 0)
                    continue;
                links.Add(new HyperlinkInfo
                {
                    Ref = $"{UpdaterXmlUtils.ColumnToLetters(column)}{row + 1}",
                    Target = target,
                    Tooltip = tooltip.Length > 0 ? tooltip : null,
                    Display = display.Length > 0 ? display : null,
                });
            }
            if (links.Count > 0)
                bySheet[sheetName] = links;
        }
        return bySheet;
    }

    private void ParseLoadedSlicers(string fullPath, bool isXlsb)
    {
        try
        {
            using var archive = ZipFile.OpenRead(fullPath);
            var (slicersBySheet, timelinesBySheet) = isXlsb
                ? ParseSlicersXlsb(archive)
                : ParseSlicersXlsx(archive);
            foreach (Worksheet sheet in _sheets)
            {
                if (slicersBySheet.TryGetValue(sheet.Name, out var slicers))
                {
                    foreach (SlicerInfo slicer in slicers)
                        slicer.AcceptEdits();
                    sheet.SetSlicers(slicers);
                }
                if (timelinesBySheet.TryGetValue(sheet.Name, out var timelines))
                {
                    foreach (TimelineInfo timeline in timelines)
                        timeline.AcceptEdits();
                    sheet.SetTimelines(timelines);
                }
            }
        }
        catch (Exception ex) when (ex is InvalidDataException or IOException or System.Xml.XmlException or KeyNotFoundException)
        {
            // Slicer/timeline exposure is best-effort, like pivot exposure.
        }
    }

    private static List<(string Id, string Target, string Type)> ReadTypedRelationships(ZipArchive archive, string relsPath)
    {
        var result = new List<(string, string, string)>();
        byte[]? bytes = ReadEntryBytes(archive, relsPath);
        if (bytes is null)
            return result;
        using var stream = new MemoryStream(bytes, writable: false);
        XDocument document = XDocument.Load(stream);
        XNamespace ns = document.Root!.Name.Namespace;
        foreach (XElement rel in document.Root.Elements(ns + "Relationship"))
        {
            result.Add((
                rel.Attribute("Id")?.Value ?? string.Empty,
                rel.Attribute("Target")?.Value ?? string.Empty,
                rel.Attribute("Type")?.Value ?? string.Empty));
        }
        return result;
    }

    private static Dictionary<string, (string? Anchor, int? Width, int? Height)> DrawingAnchors(
        ZipArchive archive, string directory, string fileName)
    {
        var result = new Dictionary<string, (string?, int?, int?)>(StringComparer.Ordinal);
        var rels = ReadTypedRelationships(archive, $"{directory}/_rels/{fileName}.rels");
        foreach (var (_, target, type) in rels)
        {
            if (!type.EndsWith("/drawing", StringComparison.Ordinal))
                continue;
            string drawingPath = NormalizePivotTarget(directory, target);
            if (ReadEntryBytes(archive, drawingPath) is not { } drawingBytes)
                continue;
            using var stream = new MemoryStream(drawingBytes, writable: false);
            XDocument drawing = XDocument.Load(stream);
            foreach (XElement anchorElement in drawing.Root!.Descendants().Where(e => e.Name.LocalName == "oneCellAnchor"))
            {
                string? name = anchorElement.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("name")?.Value;
                if (name is null)
                    continue;
                string? colText = anchorElement.Descendants().FirstOrDefault(e => e.Name.LocalName == "col")?.Value;
                string? rowText = anchorElement.Descendants().FirstOrDefault(e => e.Name.LocalName == "row")?.Value;
                XElement? ext = anchorElement.Descendants().FirstOrDefault(e => e.Name.LocalName == "ext" && e.Attribute("cx") is not null);
                int? width = long.TryParse(ext?.Attribute("cx")?.Value, out long cx) ? (int)(cx / 9525) : null;
                int? height = long.TryParse(ext?.Attribute("cy")?.Value, out long cy) ? (int)(cy / 9525) : null;
                string? anchor = int.TryParse(colText, out int col) && int.TryParse(rowText, out int row)
                    ? $"{UpdaterXmlUtils.ColumnToLetters(col)}{row + 1}"
                    : null;
                result[name] = (anchor, width, height);
            }
        }
        return result;
    }

    private static (Dictionary<string, List<SlicerInfo>> Slicers, Dictionary<string, List<TimelineInfo>> Timelines)
        ParseSlicersXlsx(ZipArchive archive)
    {
        var slicersBySheet = new Dictionary<string, List<SlicerInfo>>(StringComparer.OrdinalIgnoreCase);
        var timelinesBySheet = new Dictionary<string, List<TimelineInfo>>(StringComparer.OrdinalIgnoreCase);
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.xml");
        if (workbookBytes is null)
            return (slicersBySheet, timelinesBySheet);
        XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var wbStream = new MemoryStream(workbookBytes, writable: false);
        XDocument workbook = XDocument.Load(wbStream);
        XNamespace ns = workbook.Root!.Name.Namespace;
        Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.xml.rels");
        var wbTypedRels = ReadTypedRelationships(archive, "xl/_rels/workbook.xml.rels");

        var tableNameById = new Dictionary<int, string>();
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            if (!entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal)
                || !entry.FullName.EndsWith(".xml", StringComparison.Ordinal))
            {
                continue;
            }
            using var stream = entry.Open();
            XDocument tableDoc = XDocument.Load(stream);
            XElement root = tableDoc.Root!;
            if (int.TryParse(root.Attribute("id")?.Value, out int tableId))
                tableNameById[tableId] = root.Attribute("displayName")?.Value ?? root.Attribute("name")?.Value ?? string.Empty;
        }

        var slicerCaches = new Dictionary<string, (string? Field, string? Pivot, string? Table, List<int>? Selected)>(StringComparer.Ordinal);
        foreach (var (_, target, type) in wbTypedRels)
        {
            if (!type.EndsWith("/slicerCache", StringComparison.Ordinal))
                continue;
            string cachePath = NormalizePivotTarget("xl", target);
            if (ReadEntryBytes(archive, cachePath) is not { } cacheBytes)
                continue;
            using var cacheStream = new MemoryStream(cacheBytes, writable: false);
            XDocument cacheDoc = XDocument.Load(cacheStream);
            XElement root = cacheDoc.Root!;
            string cacheName = root.Attribute("name")?.Value ?? string.Empty;
            string? field = root.Attribute("sourceName")?.Value;
            string? pivotName = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "pivotTable")?.Attribute("name")?.Value;
            XElement? tableCache = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "tableSlicerCache");
            string? tableName = null;
            if (tableCache is not null && int.TryParse(tableCache.Attribute("tableId")?.Value, out int tableId))
                tableNameById.TryGetValue(tableId, out tableName);
            List<int>? selected = null;
            XElement? tabular = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "tabular");
            if (tabular is not null)
            {
                selected = [];
                foreach (XElement item in tabular.Descendants().Where(e => e.Name.LocalName == "i"))
                {
                    if (item.Attribute("s")?.Value == "1" && int.TryParse(item.Attribute("x")?.Value, out int x))
                        selected.Add(x);
                }
            }
            slicerCaches[cacheName] = (field, pivotName, tableName, selected);
        }

        var timelineCaches = new Dictionary<string, (string? Field, string? Pivot, DateTime? Start, DateTime? End)>(StringComparer.Ordinal);
        foreach (var (_, target, type) in wbTypedRels)
        {
            if (!type.EndsWith("/timelineCache", StringComparison.Ordinal))
                continue;
            string cachePath = NormalizePivotTarget("xl", target);
            if (ReadEntryBytes(archive, cachePath) is not { } cacheBytes)
                continue;
            using var cacheStream = new MemoryStream(cacheBytes, writable: false);
            XDocument cacheDoc = XDocument.Load(cacheStream);
            XElement root = cacheDoc.Root!;
            string cacheName = root.Attribute("name")?.Value ?? string.Empty;
            string? pivotName = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "pivotTable")?.Attribute("name")?.Value;
            XElement? bounds = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "bounds");
            DateTime? ParseDate(string? text) => DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime dt) ? dt : null;
            timelineCaches[cacheName] = (
                root.Attribute("sourceName")?.Value,
                pivotName,
                ParseDate(bounds?.Attribute("startDate")?.Value),
                ParseDate(bounds?.Attribute("endDate")?.Value));
        }

        foreach (XElement sheetElement in workbook.Root.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
        {
            string sheetName = sheetElement.Attribute("name")?.Value ?? string.Empty;
            string? rid = sheetElement.Attribute(relNs + "id")?.Value;
            if (rid is null || !wbRels.TryGetValue(rid, out string? sheetTarget))
                continue;
            string sheetPath = NormalizePivotTarget("xl", sheetTarget);
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            string fileName = sheetPath[(sheetPath.LastIndexOf('/') + 1)..];
            var anchors = DrawingAnchors(archive, directory, fileName);
            var sheetTypedRels = ReadTypedRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            var slicers = new List<SlicerInfo>();
            var timelines = new List<TimelineInfo>();
            foreach (var (_, target, type) in sheetTypedRels)
            {
                if (type.EndsWith("/slicer", StringComparison.Ordinal))
                {
                    string partPath = NormalizePivotTarget(directory, target);
                    if (ReadEntryBytes(archive, partPath) is not { } partBytes)
                        continue;
                    using var partStream = new MemoryStream(partBytes, writable: false);
                    XDocument partDoc = XDocument.Load(partStream);
                    foreach (XElement slicer in partDoc.Root!.Descendants().Where(e => e.Name.LocalName == "slicer"))
                    {
                        string name = slicer.Attribute("name")?.Value ?? string.Empty;
                        string cacheName = slicer.Attribute("cache")?.Value ?? string.Empty;
                        slicerCaches.TryGetValue(cacheName, out var cacheInfo);
                        anchors.TryGetValue(name, out var anchor);
                        slicers.Add(new SlicerInfo
                        {
                            Name = name,
                            CacheName = cacheName,
                            Caption = slicer.Attribute("caption")?.Value,
                            Columns = int.TryParse(slicer.Attribute("columnCount")?.Value, out int cols) ? cols : 1,
                            IsPivotSlicer = cacheInfo.Pivot is not null,
                            FieldName = cacheInfo.Field,
                            PivotName = cacheInfo.Pivot,
                            TableName = cacheInfo.Table,
                            Anchor = anchor.Anchor,
                            Width = anchor.Width,
                            Height = anchor.Height,
                            SelectedIndexes = cacheInfo.Selected,
                        });
                    }
                }
                else if (type.EndsWith("/timeline", StringComparison.Ordinal))
                {
                    string partPath = NormalizePivotTarget(directory, target);
                    if (ReadEntryBytes(archive, partPath) is not { } partBytes)
                        continue;
                    using var partStream = new MemoryStream(partBytes, writable: false);
                    XDocument partDoc = XDocument.Load(partStream);
                    foreach (XElement timeline in partDoc.Root!.Descendants().Where(e => e.Name.LocalName == "timeline"))
                    {
                        string name = timeline.Attribute("name")?.Value ?? string.Empty;
                        string cacheName = timeline.Attribute("cache")?.Value ?? string.Empty;
                        timelineCaches.TryGetValue(cacheName, out var cacheInfo);
                        anchors.TryGetValue(name, out var anchor);
                        timelines.Add(new TimelineInfo
                        {
                            Name = name,
                            CacheName = cacheName,
                            Caption = timeline.Attribute("caption")?.Value,
                            FieldName = cacheInfo.Field,
                            PivotName = cacheInfo.Pivot,
                            Start = cacheInfo.Start,
                            End = cacheInfo.End,
                            Anchor = anchor.Anchor,
                            Width = anchor.Width,
                            Height = anchor.Height,
                        });
                    }
                }
            }
            if (slicers.Count > 0)
                slicersBySheet[sheetName] = slicers;
            if (timelines.Count > 0)
                timelinesBySheet[sheetName] = timelines;
        }
        return (slicersBySheet, timelinesBySheet);
    }

    private static (Dictionary<string, List<SlicerInfo>> Slicers, Dictionary<string, List<TimelineInfo>> Timelines)
        ParseSlicersXlsb(ZipArchive archive)
    {
        var slicersBySheet = new Dictionary<string, List<SlicerInfo>>(StringComparer.OrdinalIgnoreCase);
        var timelinesBySheet = new Dictionary<string, List<TimelineInfo>>(StringComparer.OrdinalIgnoreCase);
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.bin");
        if (workbookBytes is null)
            return (slicersBySheet, timelinesBySheet);
        var wbTypedRels = ReadTypedRelationships(archive, "xl/_rels/workbook.bin.rels");

        var sheetNameByPart = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var record in XlsbFormulaContext.ReadRecords(workbookBytes))
        {
            if (record.Id != 0x9C || record.DataEnd - record.DataStart < 12)
                continue;
            int cursor = record.DataStart + 8;
            (string relId, int afterRel) = ReadWideString(workbookBytes, cursor, record.DataEnd);
            (string name, _) = ReadWideString(workbookBytes, afterRel, record.DataEnd);
            Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.bin.rels");
            if (relId.Length > 0 && wbRels.TryGetValue(relId, out string? target))
                sheetNameByPart[NormalizePivotTarget("xl", target)] = name;
        }

        var tableNameById = new Dictionary<int, string>();
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            if (!entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal)
                || !entry.FullName.EndsWith(".bin", StringComparison.Ordinal))
            {
                continue;
            }
            byte[]? bytes = ReadEntryBytes(archive, entry.FullName);
            if (bytes is null)
                continue;
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id != 0x157 || record.DataEnd - record.DataStart < 64)
                    continue;
                int tableId = (int)BitConverter.ToUInt32(bytes, record.DataStart + 20);
                uint nameCount = BitConverter.ToUInt32(bytes, record.DataStart + 64);
                string tableName = nameCount == 0xFFFFFFFFu
                    ? string.Empty
                    : ReadWideString(bytes, record.DataStart + 64, record.DataEnd).Value;
                if (tableName.Length > 0)
                    tableNameById[tableId] = tableName;
                break;
            }
        }

        var slicerCaches = new Dictionary<string, (string? Field, string? Pivot, string? Table, List<int>? Selected)>(StringComparer.Ordinal);
        foreach (var (_, target, type) in wbTypedRels)
        {
            if (!type.EndsWith("/slicerCache", StringComparison.Ordinal))
                continue;
            string cachePath = NormalizePivotTarget("xl", target);
            if (ReadEntryBytes(archive, cachePath) is not { } cacheBytes)
                continue;
            string cacheName = string.Empty;
            string? field = null;
            string? pivotName = null;
            string? tableName = null;
            List<int>? selected = null;
            foreach (var record in XlsbFormulaContext.ReadRecords(cacheBytes))
            {
                if (record.Id == 0x435 && record.DataEnd - record.DataStart >= 4)
                {
                    (cacheName, int afterName) = ReadWideString(cacheBytes, record.DataStart, record.DataEnd);
                    field = ReadWideString(cacheBytes, afterName, record.DataEnd).Value;
                }
                else if (record.Id == 0x81D && record.DataEnd - record.DataStart >= 12)
                {
                    int tableId = (int)BitConverter.ToUInt32(cacheBytes, record.DataStart + 8);
                    tableNameById.TryGetValue(tableId, out tableName);
                }
                else if (record.Id == 0x43D && record.DataEnd - record.DataStart >= 12)
                {
                    pivotName = ReadWideString(cacheBytes, record.DataStart + 8, record.DataEnd).Value;
                }
                else if (record.Id == 0x44E && record.DataEnd - record.DataStart >= 4)
                {
                    uint itemCount = BitConverter.ToUInt32(cacheBytes, record.DataStart);
                    selected = [];
                    for (uint i = 0; i < itemCount; i++)
                    {
                        int offset = record.DataStart + 4 + (int)i * 5;
                        if (offset + 5 > record.DataEnd)
                            break;
                        int itemIndex = (int)BitConverter.ToUInt32(cacheBytes, offset);
                        if (cacheBytes[offset + 4] == 1)
                            selected.Add(itemIndex);
                    }
                }
            }
            if (cacheName.Length > 0)
                slicerCaches[cacheName] = (field, pivotName, tableName, selected);
        }

        var timelineCaches = new Dictionary<string, (string? Field, string? Pivot, DateTime? Start, DateTime? End)>(StringComparer.Ordinal);
        foreach (var (_, target, type) in wbTypedRels)
        {
            if (!type.EndsWith("/timelineCache", StringComparison.Ordinal))
                continue;
            string cachePath = NormalizePivotTarget("xl", target);
            if (ReadEntryBytes(archive, cachePath) is not { } cacheBytes)
                continue;
            using var cacheStream = new MemoryStream(cacheBytes, writable: false);
            XDocument cacheDoc = XDocument.Load(cacheStream);
            XElement root = cacheDoc.Root!;
            string cacheName = root.Attribute("name")?.Value ?? string.Empty;
            string? pivotName = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "pivotTable")?.Attribute("name")?.Value;
            XElement? bounds = root.Descendants().FirstOrDefault(e => e.Name.LocalName == "bounds");
            DateTime? ParseDate2(string? text) => DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime dt) ? dt : null;
            timelineCaches[cacheName] = (
                root.Attribute("sourceName")?.Value,
                pivotName,
                ParseDate2(bounds?.Attribute("startDate")?.Value),
                ParseDate2(bounds?.Attribute("endDate")?.Value));
        }

        foreach (string sheetPart in sheetNameByPart.Keys.ToList())
        {
            string sheetName = sheetNameByPart[sheetPart];
            string directory = sheetPart[..sheetPart.LastIndexOf('/')];
            string fileName = sheetPart[(sheetPart.LastIndexOf('/') + 1)..];
            var anchors = DrawingAnchors(archive, directory, fileName);
            var sheetTypedRels = ReadTypedRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            var slicers = new List<SlicerInfo>();
            var timelines = new List<TimelineInfo>();
            foreach (var (_, target, type) in sheetTypedRels)
            {
                if (type.EndsWith("/slicer", StringComparison.Ordinal))
                {
                    string partPath = NormalizePivotTarget(directory, target);
                    if (ReadEntryBytes(archive, partPath) is not { } partBytes)
                        continue;
                    foreach (var record in XlsbFormulaContext.ReadRecords(partBytes))
                    {
                        if (record.Id != 0x43B || record.DataEnd - record.DataStart < 21)
                            continue;
                        int columns = (int)BitConverter.ToUInt32(partBytes, record.DataStart + 5);
                        (string name, int afterName) = ReadWideString(partBytes, record.DataStart + 17, record.DataEnd);
                        (string cacheName, int afterCache) = ReadWideString(partBytes, afterName, record.DataEnd);
                        string caption = ReadWideString(partBytes, afterCache, record.DataEnd).Value;
                        slicerCaches.TryGetValue(cacheName, out var cacheInfo);
                        anchors.TryGetValue(name, out var anchor);
                        slicers.Add(new SlicerInfo
                        {
                            Name = name,
                            CacheName = cacheName,
                            Caption = caption.Length > 0 ? caption : null,
                            Columns = columns,
                            IsPivotSlicer = cacheInfo.Pivot is not null,
                            FieldName = cacheInfo.Field,
                            PivotName = cacheInfo.Pivot,
                            TableName = cacheInfo.Table,
                            Anchor = anchor.Anchor,
                            Width = anchor.Width,
                            Height = anchor.Height,
                            SelectedIndexes = cacheInfo.Selected,
                        });
                    }
                }
                else if (type.EndsWith("/timeline", StringComparison.Ordinal))
                {
                    string partPath = NormalizePivotTarget(directory, target);
                    if (ReadEntryBytes(archive, partPath) is not { } partBytes)
                        continue;
                    using var partStream = new MemoryStream(partBytes, writable: false);
                    XDocument partDoc = XDocument.Load(partStream);
                    foreach (XElement timeline in partDoc.Root!.Descendants().Where(e => e.Name.LocalName == "timeline"))
                    {
                        string name = timeline.Attribute("name")?.Value ?? string.Empty;
                        string cacheName = timeline.Attribute("cache")?.Value ?? string.Empty;
                        timelineCaches.TryGetValue(cacheName, out var cacheInfo);
                        anchors.TryGetValue(name, out var anchor);
                        timelines.Add(new TimelineInfo
                        {
                            Name = name,
                            CacheName = cacheName,
                            Caption = timeline.Attribute("caption")?.Value,
                            FieldName = cacheInfo.Field,
                            PivotName = cacheInfo.Pivot,
                            Start = cacheInfo.Start,
                            End = cacheInfo.End,
                            Anchor = anchor.Anchor,
                            Width = anchor.Width,
                            Height = anchor.Height,
                        });
                    }
                }
            }
            if (slicers.Count > 0)
                slicersBySheet[sheetName] = slicers;
            if (timelines.Count > 0)
                timelinesBySheet[sheetName] = timelines;
        }
        return (slicersBySheet, timelinesBySheet);
    }

    private static int GetInt(XElement element, string attribute)
        => int.TryParse(element.Attribute(attribute)?.Value, out int value) ? value : 0;

    private static bool Flag(XElement? element)
        => element is not null && element.Attribute("val")?.Value is not ("0" or "false");

    private static Color? ParseColor(XElement? element)
    {
        if (element is null)
            return null;
        if (element.Attribute("rgb")?.Value is { } rgb)
            return new Color(rgb: rgb);
        if (int.TryParse(element.Attribute("indexed")?.Value, out int indexed))
            return new Color(indexed: indexed);
        if (int.TryParse(element.Attribute("theme")?.Value, out int theme))
        {
            double? tint = double.TryParse(element.Attribute("tint")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)
                ? parsed
                : null;
            return new Color(theme: theme, tint: tint);
        }
        return null;
    }

    private static Font? ParseFont(XElement element, XNamespace ns)
    {
        try
        {
            string? name = element.Element(ns + "name")?.Attribute("val")?.Value;
            double? size = double.TryParse(element.Element(ns + "sz")?.Attribute("val")?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double sz)
                ? sz
                : null;
            string? underline = element.Element(ns + "u") is { } u
                ? u.Attribute("val")?.Value ?? "single"
                : null;
            return new Font(
                name: name,
                size: size,
                bold: element.Element(ns + "b") is { } b ? Flag(b) : null,
                italic: element.Element(ns + "i") is { } i ? Flag(i) : null,
                strike: element.Element(ns + "strike") is { } s ? Flag(s) : null,
                underline: underline,
                vertAlign: element.Element(ns + "vertAlign")?.Attribute("val")?.Value,
                color: ParseColor(element.Element(ns + "color")));
        }
        catch (Exception ex) when (ex is ArgumentException or FormatException)
        {
            return null;
        }
    }

    private static IFill? ParseFill(XElement element, XNamespace ns)
    {
        try
        {
            XElement? pattern = element.Element(ns + "patternFill");
            if (pattern is null)
                return null;
            return new PatternFill(
                pattern.Attribute("patternType")?.Value,
                ParseColor(pattern.Element(ns + "fgColor")),
                ParseColor(pattern.Element(ns + "bgColor")));
        }
        catch (Exception ex) when (ex is ArgumentException or FormatException)
        {
            return null;
        }
    }

    private static Alignment? ParseAlignment(XElement? element, XNamespace ns)
    {
        if (element is null)
            return null;
        bool? BoolAttr(string name) => element.Attribute(name)?.Value is { } v ? v is "1" or "true" : null;
        int? IntAttr(string name) => int.TryParse(element.Attribute(name)?.Value, out int v) ? v : null;
        var alignment = new Alignment(
            horizontal: element.Attribute("horizontal")?.Value,
            vertical: element.Attribute("vertical")?.Value,
            wrapText: BoolAttr("wrapText"),
            shrinkToFit: BoolAttr("shrinkToFit"),
            indent: IntAttr("indent"),
            textRotation: IntAttr("textRotation"));
        return alignment.IsEmpty ? null : alignment;
    }

    private static Protection? ParseProtection(XElement? element)
    {
        if (element is null)
            return null;
        bool? BoolAttr(string name) => element.Attribute(name)?.Value is { } v ? v is "1" or "true" : null;
        var protection = new Protection(BoolAttr("locked"), BoolAttr("hidden"));
        return protection.IsEmpty ? null : protection;
    }

    /// <summary>Worksheets in workbook order.</summary>
    public IReadOnlyList<Worksheet> Sheets
    {
        get
        {
            ThrowIfDisposed();
            return _sheets;
        }
    }

    /// <summary>Worksheet by name (case-insensitive fallback); throws <see cref="KeyNotFoundException"/> when absent.</summary>
    public Worksheet this[string name]
    {
        get
        {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(name);
            Worksheet? exact = _sheets.FirstOrDefault(sheet =>
                string.Equals(sheet.Name, name, StringComparison.Ordinal));
            if (exact is not null)
                return exact;
            Worksheet? insensitive = _sheets.FirstOrDefault(sheet =>
                string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));
            return insensitive ?? throw new KeyNotFoundException($"Worksheet not found: {name}");
        }
    }

    /// <summary>Worksheet by zero-based index.</summary>
    public Worksheet this[int index]
    {
        get
        {
            ThrowIfDisposed();
            return _sheets[index];
        }
    }

    /// <summary>
    /// Adds a worksheet with the given name (optionally at a zero-based
    /// position) and returns it. The sheet is created in the file on save.
    /// </summary>
    public Worksheet AddSheet(string name, int? index = null)
    {
        ThrowIfDisposed();
        ValidateSheetName(name);
        if (_sheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"A worksheet named '{name}' already exists.", nameof(name));
        var sheet = new Worksheet(name);
        int position = index is null ? _sheets.Count : Math.Clamp(index.Value, 0, _sheets.Count);
        _sheets.Insert(position, sheet);
        return sheet;
    }

    /// <summary>Removes a worksheet from the model (and from the file on save).</summary>
    public void RemoveSheet(string name)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        Worksheet sheet = this[name];
        if (_sheets.Count == 1)
            throw new InvalidOperationException("A workbook must keep at least one worksheet.");
        _sheets.Remove(sheet);
    }

    /// <summary>Removes a worksheet from the model (and from the file on save).</summary>
    public void RemoveSheet(Worksheet sheet)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheet);
        if (_sheets.Count == 1)
            throw new InvalidOperationException("A workbook must keep at least one worksheet.");
        if (!_sheets.Remove(sheet))
            throw new ArgumentException("The worksheet does not belong to this workbook.", nameof(sheet));
    }

    /// <summary>
    /// Renames a worksheet; formulas and defined names referencing the old
    /// name are rewritten by the updater on save.
    /// </summary>
    public void RenameSheet(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        ValidateSheetName(newName);
        Worksheet sheet = this[oldName];
        if (_sheets.Any(other => !ReferenceEquals(other, sheet)
            && string.Equals(other.Name, newName, StringComparison.OrdinalIgnoreCase)))
        {
            throw new ArgumentException($"A worksheet named '{newName}' already exists.", nameof(newName));
        }
        sheet.Rename(newName);
    }

    /// <summary>Moves a worksheet to a zero-based position (applied on save).</summary>
    public void MoveSheet(Worksheet sheet, int newIndex)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheet);
        int oldIndex = _sheets.IndexOf(sheet);
        if (oldIndex < 0)
            throw new ArgumentException("The worksheet does not belong to this workbook.", nameof(sheet));
        int position = Math.Clamp(newIndex, 0, _sheets.Count - 1);
        _sheets.RemoveAt(oldIndex);
        _sheets.Insert(position, sheet);
    }

    /// <summary>
    /// Saves staged sheet operations (add/remove/rename/reorder) and changed
    /// cells through the format updater (everything else in the package is
    /// preserved). Without a path, the source file is overwritten through
    /// the updater's atomic publish. A workbook from <see cref="Create"/>
    /// requires a path and is written through the streaming writers; saving
    /// a loaded workbook to the other format (.xlsx/.xlsm vs .xlsb) also
    /// rewrites it through the writers (values, named styles and style
    /// assignments carried over; formulas, file cell styles and package
    /// objects are not) and rebinds the model to the new file.
    /// </summary>
    public void Save(string? path = null)
    {
        ThrowIfDisposed();
        if (_isNew)
        {
            SaveNew(path);
            return;
        }
        if (_sourcePath is null)
        {
            throw new NotSupportedException(
                "A workbook loaded from a remote (http/https) URI is read-only and cannot be saved.");
        }
        if (path is not null && IsCrossFormatDestination(path))
        {
            // Cross-format saves rewrite the workbook through the streaming
            // writers: sheet values, named style definitions and per-cell
            // style assignments are carried over, but formulas (cached values
            // are written), per-cell file styles and package objects are not.
            SaveNew(path);
            return;
        }
        var stylesByName = new Dictionary<string, NamedStyle>(StringComparer.OrdinalIgnoreCase);
        foreach (NamedStyle style in _namedStyles)
            stylesByName[style.Name] = style;
        foreach (Worksheet sheet in _sheets)
        {
            foreach (string styleName in sheet.StyleAssignments.Values)
            {
                if (!string.Equals(styleName, "Normal", StringComparison.OrdinalIgnoreCase)
                    && !stylesByName.ContainsKey(styleName))
                {
                    throw new ArgumentException(
                        $"Worksheet '{sheet.Name}' uses named style '{styleName}' which is not registered on this workbook; call AddNamedStyle first.");
                }
            }
        }
        Dictionary<string, CellStyle>? StylesFor(Worksheet sheet)
        {
            Dictionary<string, CellStyle>? result = null;
            foreach (var (reference, styleName) in sheet.StyleAssignments)
            {
                if (string.Equals(styleName, "Normal", StringComparison.OrdinalIgnoreCase))
                    continue;
                result ??= new Dictionary<string, CellStyle>(StringComparer.Ordinal);
                result[reference] = stylesByName[styleName].ToCellStyle();
            }
            return result;
        }
        List<NamedStyle> pendingNamedStyles = _namedStyles
            .Where(style => !_persistedNamedStyles.Contains(style.Name))
            .ToList();
        List<Chartsheet> pendingChartsheets = _chartsheets
            .Where(sheet => sheet.Chart is not null && !sheet.Saved)
            .ToList();
        void ApplyChartEdits(Worksheet sheet,
            Action<string, string?> setTitle,
            Action<string, int, string, string> setFormula,
            Action<string, int, string> setSeriesTitle,
            Action<string> removeChart)
        {
            foreach (string chartName in sheet.RemovedCharts)
                removeChart(chartName);
            foreach (ChartInfo chart in sheet.Charts)
            {
                if (!string.Equals(chart.Title, chart.OriginalTitle, StringComparison.Ordinal))
                    setTitle(chart.Name, chart.Title);
                if (chart.Series.Count != chart.OriginalSeries.Count)
                    throw new UnsupportedFeatureException($"adding or removing series of chart '{chart.Name}' is not supported yet");
                for (int i = 0; i < chart.Series.Count; i++)
                {
                    ChartSeriesInfo current = chart.Series[i];
                    ChartSeriesInfo original = chart.OriginalSeries[i];
                    if (!string.Equals(current.TitleFormula, original.TitleFormula, StringComparison.Ordinal) && current.TitleFormula is not null)
                        setFormula(chart.Name, i, "title", current.TitleFormula);
                    if (!string.Equals(current.ValuesFormula, original.ValuesFormula, StringComparison.Ordinal) && current.ValuesFormula is not null)
                        setFormula(chart.Name, i, "values", current.ValuesFormula);
                    if (!string.Equals(current.CategoriesFormula, original.CategoriesFormula, StringComparison.Ordinal) && current.CategoriesFormula is not null)
                        setFormula(chart.Name, i, "categories", current.CategoriesFormula);
                    if (!string.Equals(current.XValuesFormula, original.XValuesFormula, StringComparison.Ordinal) && current.XValuesFormula is not null)
                        setFormula(chart.Name, i, "xvalues", current.XValuesFormula);
                    if (!string.Equals(current.TitleText, original.TitleText, StringComparison.Ordinal) && current.TitleText is not null)
                        setSeriesTitle(chart.Name, i, current.TitleText);
                }
            }
        }
        using IDisposable updater = _isXlsb
            ? new XlsbUpdater(_sourcePath)
            : (IDisposable)new XlsxUpdater(_sourcePath);
        if (updater is XlsxUpdater xlsxUpdater)
        {
            foreach (NamedStyle style in pendingNamedStyles)
                xlsxUpdater.AddNamedStyle(style);
            foreach (Chartsheet chartsheet in pendingChartsheets)
            {
                xlsxUpdater.AddChartsheet(chartsheet.Name, BuildChartsheetXml(chartsheet, xlsb: false));
            }
            foreach (Worksheet sheet in _sheets)
            {
                foreach ((string oldName, string newName) in sheet.RenamedSlicers)
                    xlsxUpdater.RenameSlicer(oldName, newName);
                foreach (string slicerName in sheet.RemovedSlicers)
                    xlsxUpdater.RemoveSlicer(slicerName);
                foreach ((string oldName, string newName) in sheet.RenamedTimelines)
                    xlsxUpdater.RenameTimeline(oldName, newName);
                foreach (string timelineName in sheet.RemovedTimelines)
                    xlsxUpdater.RemoveTimeline(timelineName);
                foreach (SlicerInfo slicer in sheet.Slicers)
                {
                    if (!string.Equals(slicer.Caption, slicer.OriginalCaption, StringComparison.Ordinal))
                        xlsxUpdater.SetSlicerCaption(slicer.Name, slicer.Caption ?? string.Empty);
                    if (slicer.SelectedIndexes is not null
                        && !slicer.SelectedIndexes.SequenceEqual(slicer.OriginalSelectedIndexes ?? []))
                    {
                        if (!slicer.IsPivotSlicer)
                            throw new UnsupportedFeatureException($"editing the selection of table slicer '{slicer.Name}' is not supported yet");
                        xlsxUpdater.SetPivotSlicerSelection(slicer.Name, slicer.SelectedIndexes);
                    }
                }
                foreach (TimelineInfo timeline in sheet.Timelines)
                {
                    if (!string.Equals(timeline.Caption, timeline.OriginalCaption, StringComparison.Ordinal))
                        xlsxUpdater.SetTimelineCaption(timeline.Name, timeline.Caption ?? string.Empty);
                    if (timeline.Start != timeline.OriginalStart || timeline.End != timeline.OriginalEnd)
                        xlsxUpdater.SetTimelineBounds(timeline.Name, timeline.Start, timeline.End);
                }
                ApplyChartEdits(sheet,
                    (chartName, title) => xlsxUpdater.SetChartTitle(chartName, title),
                    (chartName, index, kind, formula) => xlsxUpdater.SetChartSeriesFormula(chartName, index, kind, formula),
                    (chartName, index, text) => xlsxUpdater.SetChartSeriesTitle(chartName, index, text),
                    chartName => xlsxUpdater.RemoveChart(chartName));
                foreach ((string oldName, string newName) in sheet.RenamedPivots)
                    xlsxUpdater.RenamePivotTable(oldName, newName);
                foreach (string pivotName in sheet.RemovedPivots)
                    xlsxUpdater.RemovePivotTable(pivotName);
                foreach (PivotInfo pivot in sheet.Pivots.Where(p => p.DefinitionChanged))
                {
                    if (IsSurgicalCandidate(pivot))
                    {
                        var resolvedValues = pivot.Values
                            .Select(v => v with { Caption = PivotValueCaption(pivot, v) }).ToList();
                        xlsxUpdater.PatchPivotValues(pivot.Name, resolvedValues, ComputeSurgicalCells(pivot));
                    }
                    else
                    {
                        xlsxUpdater.RerenderPivot(BuildPivotRender(sheet, pivot));
                    }
                }
            }
            ApplySheetStructure(
                name => xlsxUpdater.RemoveSheet(name),
                (from, to) => xlsxUpdater.RenameSheet(from, to),
                (name, index) => xlsxUpdater.AddSheet(name, index),
                () => xlsxUpdater.GetSheetNames(),
                order => xlsxUpdater.ReorderSheets(order));
            foreach (Worksheet sheet in _sheets)
            {
                Dictionary<string, object?> changes = sheet.ChangedCells();
                Dictionary<string, CellStyle>? cellStyles = StylesFor(sheet);
                if (cellStyles is not null)
                    xlsxUpdater.UpdateCellsWithStyles(sheet.Name, changes, cellStyles);
                else if (changes.Count > 0)
                    xlsxUpdater.UpdateCells(sheet.Name, changes);
            }
            xlsxUpdater.Save(path);
        }
        else if (updater is XlsbUpdater xlsbUpdater)
        {
            foreach (NamedStyle style in pendingNamedStyles)
                xlsbUpdater.AddNamedStyle(style);
            foreach (Chartsheet chartsheet in pendingChartsheets)
                xlsbUpdater.AddChartsheet(chartsheet.Name, BuildChartsheetXml(chartsheet, xlsb: true));
            foreach (Worksheet sheet in _sheets)
            {
                foreach ((string oldName, string newName) in sheet.RenamedSlicers)
                    xlsbUpdater.RenameSlicer(oldName, newName);
                foreach (string slicerName in sheet.RemovedSlicers)
                    xlsbUpdater.RemoveSlicer(slicerName);
                foreach ((string oldName, string newName) in sheet.RenamedTimelines)
                    xlsbUpdater.RenameTimeline(oldName, newName);
                foreach (string timelineName in sheet.RemovedTimelines)
                    xlsbUpdater.RemoveTimeline(timelineName);
                foreach (SlicerInfo slicer in sheet.Slicers)
                {
                    if (!string.Equals(slicer.Caption, slicer.OriginalCaption, StringComparison.Ordinal))
                        xlsbUpdater.SetSlicerCaption(slicer.Name, slicer.Caption ?? string.Empty);
                    if (slicer.SelectedIndexes is not null
                        && !slicer.SelectedIndexes.SequenceEqual(slicer.OriginalSelectedIndexes ?? []))
                    {
                        if (!slicer.IsPivotSlicer)
                            throw new UnsupportedFeatureException($"editing the selection of table slicer '{slicer.Name}' is not supported yet");
                        xlsbUpdater.SetPivotSlicerSelection(slicer.Name, slicer.SelectedIndexes);
                    }
                }
                foreach (TimelineInfo timeline in sheet.Timelines)
                {
                    if (!string.Equals(timeline.Caption, timeline.OriginalCaption, StringComparison.Ordinal))
                        xlsbUpdater.SetTimelineCaption(timeline.Name, timeline.Caption ?? string.Empty);
                    if (timeline.Start != timeline.OriginalStart || timeline.End != timeline.OriginalEnd)
                        xlsbUpdater.SetTimelineBounds(timeline.Name, timeline.Start, timeline.End);
                }
                ApplyChartEdits(sheet,
                    (chartName, title) => xlsbUpdater.SetChartTitle(chartName, title),
                    (chartName, index, kind, formula) => xlsbUpdater.SetChartSeriesFormula(chartName, index, kind, formula),
                    (chartName, index, text) => xlsbUpdater.SetChartSeriesTitle(chartName, index, text),
                    chartName => xlsbUpdater.RemoveChart(chartName));
                foreach ((string oldName, string newName) in sheet.RenamedPivots)
                    xlsbUpdater.RenamePivotTable(oldName, newName);
                foreach (string pivotName in sheet.RemovedPivots)
                    xlsbUpdater.RemovePivotTable(pivotName);
                foreach (PivotInfo pivot in sheet.Pivots.Where(p => p.DefinitionChanged))
                {
                    if (IsSurgicalCandidate(pivot))
                    {
                        var resolvedValues = pivot.Values
                            .Select(v => v with { Caption = PivotValueCaption(pivot, v) }).ToList();
                        xlsbUpdater.PatchPivotValues(pivot.Name, resolvedValues, ComputeSurgicalCells(pivot));
                    }
                    else
                    {
                        xlsbUpdater.RerenderPivot(BuildPivotRender(sheet, pivot));
                    }
                }
            }
            ApplySheetStructure(
                name => xlsbUpdater.RemoveSheet(name),
                (from, to) => xlsbUpdater.RenameSheet(from, to),
                (name, index) => xlsbUpdater.AddSheet(name, index),
                () => xlsbUpdater.GetSheetNames(),
                order => xlsbUpdater.ReorderSheets(order));
            foreach (Worksheet sheet in _sheets)
            {
                Dictionary<string, object?> changes = sheet.ChangedCells();
                Dictionary<string, CellStyle>? cellStyles = StylesFor(sheet);
                if (cellStyles is not null)
                    xlsbUpdater.UpdateCellsWithStyles(sheet.Name, changes, cellStyles);
                else if (changes.Count > 0)
                    xlsbUpdater.UpdateCells(sheet.Name, changes);
            }
            xlsbUpdater.Save(path);
        }
        foreach (Worksheet sheet in _sheets)
            sheet.AcceptChanges();
        foreach (NamedStyle style in _namedStyles)
            _persistedNamedStyles.Add(style.Name);
        foreach (Chartsheet chartsheet in pendingChartsheets)
            chartsheet.Saved = true;
        _originalSheetOrder = _sheets.Select(sheet => sheet.Name).ToList();
        if (path is not null)
        {
            // Saving to a path rebinds the model to the new file, so a later
            // Save() keeps editing the saved workbook instead of reverting
            // to the original source.
            _sourcePath = Path.GetFullPath(path);
        }
    }

    private Dictionary<string, (string Sheet, string Ref, bool TotalsRow)>? _sourceTables;

    private Dictionary<string, (string Sheet, string Ref, bool TotalsRow)> SourceTables()
    {
        if (_sourceTables is not null)
            return _sourceTables;
        var result = new Dictionary<string, (string, string, bool)>(StringComparer.OrdinalIgnoreCase);
        if (_sourcePath is not null)
        {
            using var archive = ZipFile.OpenRead(_sourcePath);
            if (_isXlsb)
                ParseSourceTablesXlsb(archive, result);
            else
                ParseSourceTablesXlsx(archive, result);
        }
        _sourceTables = result;
        return result;
    }

    private void ParseSourceTablesXlsx(ZipArchive archive, Dictionary<string, (string Sheet, string Ref, bool TotalsRow)> result)
    {
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.xml");
        if (workbookBytes is null)
            return;
        XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var wbStream = new MemoryStream(workbookBytes, writable: false);
        XDocument workbook = XDocument.Load(wbStream);
        XNamespace ns = workbook.Root!.Name.Namespace;
        Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.xml.rels");
        var tableInfoByPart = new Dictionary<string, (string Name, string Ref, bool Totals)>(StringComparer.Ordinal);
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            if (!entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal)
                || !entry.FullName.EndsWith(".xml", StringComparison.Ordinal))
            {
                continue;
            }
            using var stream = entry.Open();
            XDocument tableDoc = XDocument.Load(stream);
            XElement root = tableDoc.Root!;
            string name = root.Attribute("displayName")?.Value ?? root.Attribute("name")?.Value ?? string.Empty;
            string reference = root.Attribute("ref")?.Value ?? string.Empty;
            bool totals = int.TryParse(root.Attribute("totalsRowCount")?.Value, out int tc) && tc > 0;
            if (name.Length > 0 && reference.Length > 0)
                tableInfoByPart[entry.FullName] = (name, reference, totals);
        }
        foreach (XElement sheetElement in workbook.Root.Element(ns + "sheets")?.Elements(ns + "sheet") ?? [])
        {
            string sheetName = sheetElement.Attribute("name")?.Value ?? string.Empty;
            string? rid = sheetElement.Attribute(relNs + "id")?.Value;
            if (rid is null || !wbRels.TryGetValue(rid, out string? sheetTarget))
                continue;
            string sheetPath = NormalizePivotTarget("xl", sheetTarget);
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            string fileName = sheetPath[(sheetPath.LastIndexOf('/') + 1)..];
            Dictionary<string, string> sheetRels = ReadRelationships(archive, $"{directory}/_rels/{fileName}.rels");
            foreach (string relTarget in sheetRels.Values)
            {
                if (!relTarget.Contains("tables/", StringComparison.Ordinal))
                    continue;
                string tablePath = NormalizePivotTarget(directory, relTarget);
                if (tableInfoByPart.TryGetValue(tablePath, out var info))
                    result[info.Name] = (sheetName, info.Ref, info.Totals);
            }
        }
    }

    private void ParseSourceTablesXlsb(ZipArchive archive, Dictionary<string, (string Sheet, string Ref, bool TotalsRow)> result)
    {
        byte[]? workbookBytes = ReadEntryBytes(archive, "xl/workbook.bin");
        if (workbookBytes is null)
            return;
        Dictionary<string, string> wbRels = ReadRelationships(archive, "xl/_rels/workbook.bin.rels");
        var sheetNameByPart = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var record in XlsbFormulaContext.ReadRecords(workbookBytes))
        {
            if (record.Id != 0x9C || record.DataEnd - record.DataStart < 12)
                continue;
            int cursor = record.DataStart + 8;
            (string relId, int afterRel) = ReadWideString(workbookBytes, cursor, record.DataEnd);
            (string name, _) = ReadWideString(workbookBytes, afterRel, record.DataEnd);
            if (relId.Length > 0 && wbRels.TryGetValue(relId, out string? target))
                sheetNameByPart[NormalizePivotTarget("xl", target)] = name;
        }

        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            if (!entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal)
                || !entry.FullName.EndsWith(".bin", StringComparison.Ordinal))
            {
                continue;
            }
            byte[]? bytes = ReadEntryBytes(archive, entry.FullName);
            if (bytes is null)
                continue;
            string? tableName = null;
            string? reference = null;
            bool totals = false;
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id != 0x157 || record.DataEnd - record.DataStart < 64)
                    continue;
                int dataStart = record.DataStart;
                uint firstRow = BitConverter.ToUInt32(bytes, dataStart);
                uint lastRow = BitConverter.ToUInt32(bytes, dataStart + 4);
                uint firstCol = BitConverter.ToUInt32(bytes, dataStart + 8);
                uint lastCol = BitConverter.ToUInt32(bytes, dataStart + 12);
                totals = BitConverter.ToUInt32(bytes, dataStart + 28) != 0;
                reference = $"{UpdaterXmlUtils.ColumnToLetters((int)firstCol)}{firstRow + 1}:{UpdaterXmlUtils.ColumnToLetters((int)lastCol)}{lastRow + 1}";
                int nameOffset = dataStart + 64;
                uint nameCount = BitConverter.ToUInt32(bytes, nameOffset);
                if (nameCount != 0xFFFFFFFFu)
                    tableName = ReadWideString(bytes, nameOffset, record.DataEnd).Value;
                break;
            }
            if (tableName is null || reference is null)
                continue;
            string directory = entry.FullName[..entry.FullName.LastIndexOf('/')];
            string fileName = entry.FullName[(entry.FullName.LastIndexOf('/') + 1)..];
            _ = directory;
            foreach (string sheetPart in sheetNameByPart.Keys)
            {
                string sheetDirectory = sheetPart[..sheetPart.LastIndexOf('/')];
                string sheetFile = sheetPart[(sheetPart.LastIndexOf('/') + 1)..];
                Dictionary<string, string> sheetRels = ReadRelationships(archive, $"{sheetDirectory}/_rels/{sheetFile}.rels");
                foreach (string relTarget in sheetRels.Values)
                {
                    if (string.Equals(NormalizePivotTarget(sheetDirectory, relTarget), entry.FullName, StringComparison.Ordinal))
                        result[tableName] = (sheetNameByPart[sheetPart], reference, totals);
                }
            }
            _ = fileName;
        }
    }

    private PivotRender BuildPivotRender(Worksheet hostSheet, PivotInfo pivot)
    {
        if (pivot.ColumnFieldIndexes.Count > 1 && pivot.Values.Count > 1)
        {
            throw new UnsupportedFeatureException(
                $"editing pivot '{pivot.Name}' with {pivot.ColumnFieldIndexes.Count} column fields and {pivot.Values.Count} values is not supported yet (value-only edits on an unchanged layout still patch surgically)");
        }
        if (pivot.FieldNames.Count == 0)
            throw new UnsupportedFeatureException($"editing pivot '{pivot.Name}' is not supported: its cache field names are unavailable");
        foreach (int index in pivot.RowFieldIndexes.Concat(pivot.ColumnFieldIndexes).Concat(pivot.PageFieldIndexes)
            .Concat(pivot.Values.Select(v => v.FieldIndex)))
        {
            if (index < 0 || index >= pivot.FieldNames.Count)
                throw new ArgumentException($"pivot '{pivot.Name}' field index {index} is out of range");
        }
        (Worksheet sourceSheet, ExcelTable excelTable, string sourceNameForPivot, bool rangeSourced)
            = ResolvePivotSource(pivot);
        var locationBounds = A1Reference.ParseRangeBounds(pivot.LocationRef
            ?? throw new UnsupportedFeatureException($"editing pivot '{pivot.Name}' is not supported: its location is unavailable"));
        string anchor = $"{UpdaterXmlUtils.ColumnToLetters(locationBounds.FirstColumn)}{locationBounds.FirstRow + 1}";
        var pivotObject = new PivotTable(
            sourceNameForPivot,
            rows: pivot.RowFieldIndexes.Select(i => pivot.FieldNames[i]).ToArray(),
            values: pivot.Values.Select(v => new PivotValue(
                pivot.FieldNames[v.FieldIndex], v.Function, v.Caption, v.NumberFormat)).ToArray(),
            location: anchor,
            columns: pivot.ColumnFieldIndexes.Count == 0
                ? null
                : pivot.ColumnFieldIndexes.Select(i => pivot.FieldNames[i]).ToArray(),
            filters: pivot.PageFieldIndexes.Count == 0 ? null : pivot.PageFieldIndexes.Select(i => pivot.FieldNames[i]).ToArray(),
            sheet: hostSheet.Name,
            name: pivot.Name);
        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (Worksheet sheet in _sheets)
        {
            foreach (PivotInfo other in sheet.Pivots)
            {
                if (!ReferenceEquals(other, pivot))
                    usedNames.Add(other.Name);
            }
        }
        List<PivotPlan> plans = PivotParts.NormalizePlans([pivotObject], [excelTable], usedNames, sourceSheet.Name);
        var feeder = new PivotFeeder(plans[0], trackAllFields: _isXlsb);
        TableBounds bounds = excelTable.Bounds;
        for (int r = bounds.FirstRow; r <= bounds.LastRow; r++)
        {
            int row = r;
            feeder.Feed(row, c => sourceSheet.ValueAt(row, c));
        }
        PivotRender render = feeder.Result();
        render.CacheId = pivot.CacheId;
        if (rangeSourced)
        {
            render.SourceRefOverride = pivot.SourceRef;
            render.SourceSheetNameOverride = pivot.SourceSheetName;
        }
        return render;
    }

    private (Worksheet SourceSheet, ExcelTable Table, string SourceName, bool RangeSourced) ResolvePivotSource(PivotInfo pivot)
    {
        if (pivot.SourceTableName is null && pivot.SourceRef is not null && pivot.SourceSheetName is not null)
        {
            Worksheet rangeSheet = this[pivot.SourceSheetName];
            return (rangeSheet, new ExcelTable("PivotSource", pivot.SourceRef, totalsRow: false), "PivotSource", true);
        }
        if (pivot.SourceTableName is not null
            && SourceTables().TryGetValue(pivot.SourceTableName, out var sourceInfo))
        {
            Worksheet tableSheet = this[sourceInfo.Sheet];
            return (tableSheet,
                new ExcelTable(pivot.SourceTableName, sourceInfo.Ref, totalsRow: sourceInfo.TotalsRow),
                pivot.SourceTableName, false);
        }
        throw new UnsupportedFeatureException(
            $"editing pivot '{pivot.Name}' is not supported: its source table or range was not found in the workbook");
    }

    private static string PivotValueCaption(PivotInfo pivot, PivotValueInfo value)
        => value.Caption ?? value.Function switch
        {
            "count" => $"Count of {pivot.FieldNames[value.FieldIndex]}",
            "average" => $"Average of {pivot.FieldNames[value.FieldIndex]}",
            "min" => $"Min of {pivot.FieldNames[value.FieldIndex]}",
            "max" => $"Max of {pivot.FieldNames[value.FieldIndex]}",
            _ => $"Sum of {pivot.FieldNames[value.FieldIndex]}",
        };

    private static bool IsSurgicalCandidate(PivotInfo pivot)
        => pivot.SurgicalLayout is not null
            && (pivot.RowFieldIndexes.Count > 1 || pivot.ColumnFieldIndexes.Count > 1)
            && pivot.RowFieldIndexes.SequenceEqual(pivot.OriginalRowFieldIndexes)
            && pivot.ColumnFieldIndexes.SequenceEqual(pivot.OriginalColumnFieldIndexes)
            && pivot.PageFieldIndexes.SequenceEqual(pivot.OriginalPageFieldIndexes)
            && pivot.PageFieldIndexes.Count == 0
            && pivot.Values.Count == pivot.OriginalValues.Count;

    private Dictionary<string, object?> ComputeSurgicalCells(PivotInfo pivot)
    {
        PivotSurgicalLayout layout = pivot.SurgicalLayout!;
        (Worksheet sourceSheet, ExcelTable table, _, _) = ResolvePivotSource(pivot);
        TableBounds bounds = table.Bounds;
        int lastRow = table.TotalsRow ? bounds.LastRow - 1 : bounds.LastRow;

        var indexByField = new Dictionary<int, Dictionary<object, int>>();
        foreach (int field in pivot.RowFieldIndexes.Concat(pivot.ColumnFieldIndexes).Distinct())
        {
            var map = new Dictionary<object, int>();
            List<object?> shared = field < layout.SharedItemsByField.Count ? layout.SharedItemsByField[field] : [];
            for (int i = 0; i < shared.Count; i++)
            {
                if (shared[i] is string text && text.StartsWith("\u0001error", StringComparison.Ordinal))
                    throw new UnsupportedFeatureException($"editing pivot '{pivot.Name}' is not supported: field '{pivot.FieldNames[field]}' has error items in its cache");
                object key = PivotParts.KeyOf(shared[i]);
                map.TryAdd(key, i);
            }
            indexByField[field] = map;
        }

        List<int?[]> Resolve(List<(int Repeat, bool Grand, int[] Indexes)> lines, IReadOnlyList<int> fields)
        {
            var result = new List<int?[]>();
            var prev = new int?[fields.Count];
            foreach (var line in lines)
            {
                var current = new int?[fields.Count];
                if (!line.Grand)
                {
                    for (int f = 0; f < fields.Count; f++)
                    {
                        current[f] = f < line.Repeat
                            ? prev[f]
                            : f - line.Repeat < line.Indexes.Length ? line.Indexes[f - line.Repeat] : null;
                    }
                }
                result.Add(current);
                prev = current;
            }
            return result;
        }

        List<int?[]> rowTuples = Resolve(layout.RowLines, pivot.RowFieldIndexes);
        List<int?[]> colTuples = layout.ColLines.Count > 0
            ? Resolve(layout.ColLines, pivot.ColumnFieldIndexes)
            : [[]];
        var metrics = new PivotMetric[rowTuples.Count, colTuples.Count, pivot.Values.Count];
        for (int r = 0; r < rowTuples.Count; r++)
        {
            for (int c = 0; c < colTuples.Count; c++)
            {
                for (int v = 0; v < pivot.Values.Count; v++)
                    metrics[r, c, v] = new PivotMetric();
            }
        }

        int SourceIndex(int absoluteRow, int field)
        {
            object? raw = PivotParts.PivotCellValue(sourceSheet.ValueAt(absoluteRow, bounds.FirstColumn + field));
            object key = PivotParts.KeyOf(raw);
            return indexByField[field].TryGetValue(key, out int ix) ? ix : -1;
        }

        for (int r = bounds.FirstRow + 1; r <= lastRow; r++)
        {
            int[] rowIdx = pivot.RowFieldIndexes.Select(f => SourceIndex(r, f)).ToArray();
            int[] colIdx = pivot.ColumnFieldIndexes.Select(f => SourceIndex(r, f)).ToArray();
            for (int li = 0; li < rowTuples.Count; li++)
            {
                if (!Matches(rowTuples[li], rowIdx))
                    continue;
                for (int lj = 0; lj < colTuples.Count; lj++)
                {
                    if (!Matches(colTuples[lj], colIdx))
                        continue;
                    for (int v = 0; v < pivot.Values.Count; v++)
                    {
                        object? raw = PivotParts.PivotCellValue(
                            sourceSheet.ValueAt(r, bounds.FirstColumn + pivot.Values[v].FieldIndex));
                        metrics[li, lj, v].Add(raw);
                    }
                }
            }
        }

        static bool Matches(int?[] tuple, int[] sourceIndexes)
        {
            for (int i = 0; i < tuple.Length; i++)
            {
                if (tuple[i] is { } expected && expected != sourceIndexes[i])
                    return false;
            }
            return true;
        }

        var cells = new Dictionary<string, object?>(StringComparer.Ordinal);
        for (int li = 0; li < rowTuples.Count; li++)
        {
            for (int lj = 0; lj < colTuples.Count; lj++)
            {
                for (int v = 0; v < pivot.Values.Count; v++)
                {
                    int col = layout.FirstDataCol + lj * pivot.Values.Count + v;
                    int row = layout.FirstDataRow + li;
                    cells[$"{UpdaterXmlUtils.ColumnToLetters(col)}{row + 1}"] = metrics[li, lj, v].Result(pivot.Values[v].Function);
                }
            }
        }
        return cells;
    }

    private string ResolveChartsheetSourceName(Chartsheet chartsheet)
    {
        string source = chartsheet.SourceSheetName ?? _sheets[0].Name;
        if (_sheets.All(sheet => !string.Equals(sheet.Name, source, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"chartsheet '{chartsheet.Name}' source worksheet '{source}' was not found");
        return source;
    }

    private string BuildChartsheetXml(Chartsheet chartsheet, bool xlsb)
    {
        string source = ResolveChartsheetSourceName(chartsheet);
        ChartCellStore? cells = null;
        if (xlsb)
        {
            Worksheet sourceSheet = this[source];
            cells = new ChartCellStore(ChartParts.ChartCellSpans([chartsheet.Chart!]));
            for (int r = 0; r < sourceSheet.MaxRow; r++)
            {
                int row = r;
                cells.Capture(row, 0, sourceSheet.MaxColumn, rel => sourceSheet.ValueAt(row, rel));
            }
        }
        return ChartParts.BuildChartXml(chartsheet.Chart!, source, cells, xlsb);
    }

    private bool IsCrossFormatDestination(string path)
    {
        string extension = Path.GetExtension(path);
        bool destinationIsXlsb = string.Equals(extension, ".xlsb", StringComparison.OrdinalIgnoreCase);
        bool destinationIsXlsxLike = string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)
            || string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase);
        return (destinationIsXlsb && !_isXlsb) || (destinationIsXlsxLike && _isXlsb);
    }

    private void SaveNew(string? path)
    {
        if (path is null)
        {
            throw new InvalidOperationException(
                "A workbook created with Workbook.Create() has no source file; call Save(path) with a destination (.xlsx, .xlsm or .xlsb).");
        }
        if (_sheets.Count == 0)
            throw new InvalidOperationException("A workbook must contain at least one worksheet before it can be saved.");
        string fullPath = Path.GetFullPath(path);
        string extension = Path.GetExtension(fullPath);
        bool isXlsb = string.Equals(extension, ".xlsb", StringComparison.OrdinalIgnoreCase);
        bool isXlsxLike = string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)
            || string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase);
        if (!isXlsb && !isXlsxLike)
        {
            throw new ArgumentException(
                $"Unsupported workbook extension '{extension}'; expected '.xlsx', '.xlsm' or '.xlsb'.", nameof(path));
        }
        List<Chartsheet> pendingChartsheets = _chartsheets
            .Where(sheet => sheet.Chart is not null && !sheet.Saved)
            .ToList();
        var stylesByName = new Dictionary<string, NamedStyle>(StringComparer.OrdinalIgnoreCase);
        foreach (NamedStyle style in _namedStyles)
            stylesByName[style.Name] = style;
        foreach (Worksheet sheet in _sheets)
        {
            foreach (string styleName in sheet.StyleAssignments.Values)
            {
                if (!string.Equals(styleName, "Normal", StringComparison.OrdinalIgnoreCase)
                    && !stylesByName.ContainsKey(styleName))
                {
                    throw new ArgumentException(
                        $"Worksheet '{sheet.Name}' uses named style '{styleName}' which is not registered on this workbook; call AddNamedStyle first.");
                }
            }
        }
        using (ExcelWriter writer = isXlsb ? new XlsbWriter(fullPath) : new XlsxWriter(fullPath))
        {
            foreach (NamedStyle style in _namedStyles)
                writer.AddNamedStyle(style);
            foreach (Worksheet sheet in _sheets)
            {
                writer.AddSheet(sheet.Name);
                writer.WriteSheet(sheet.GetValuesWithStyles(stylesByName), headers: false);
            }
        }
        if (pendingChartsheets.Count > 0)
        {
            if (isXlsb)
            {
                using var updater = new XlsbUpdater(fullPath);
                foreach (Chartsheet chartsheet in pendingChartsheets)
                    updater.AddChartsheet(chartsheet.Name, BuildChartsheetXml(chartsheet, xlsb: true));
                updater.Save();
            }
            else
            {
                using var updater = new XlsxUpdater(fullPath);
                foreach (Chartsheet chartsheet in pendingChartsheets)
                    updater.AddChartsheet(chartsheet.Name, BuildChartsheetXml(chartsheet, xlsb: false));
                updater.Save();
            }
            foreach (Chartsheet chartsheet in pendingChartsheets)
                chartsheet.Saved = true;
        }
        foreach (NamedStyle style in _namedStyles)
            _persistedNamedStyles.Add(style.Name);
        _sourcePath = fullPath;
        _isXlsb = isXlsb;
        _isNew = false;
        foreach (Worksheet sheet in _sheets)
            sheet.AcceptChanges();
        _originalSheetOrder = _sheets.Select(sheet => sheet.Name).ToList();
    }

    /// <summary>
    /// Reconciles the updater's sheet list with the model's: removals first,
    /// then renames (two-phase through temporary names so swaps work),
    /// additions at their model positions, and a final reorder when needed.
    /// </summary>
    private void ApplySheetStructure(
        Action<string> removeSheet,
        Action<string, string> renameSheet,
        Func<string, int?, string> addSheet,
        Func<IReadOnlyList<string>> sheetNames,
        Action<IEnumerable<string>> reorderSheets)
    {
        foreach (string originalName in _originalSheetOrder)
        {
            if (!_sheets.Any(sheet => string.Equals(sheet.OriginalName, originalName, StringComparison.Ordinal)))
                removeSheet(originalName);
        }

        var renamed = _sheets.Where(sheet => sheet.OriginalName is not null
            && !string.Equals(sheet.OriginalName, sheet.Name, StringComparison.Ordinal)).ToList();
        if (renamed.Count > 0)
        {
            var taken = new HashSet<string>(
                _originalSheetOrder.Concat(_sheets.Select(sheet => sheet.Name)),
                StringComparer.OrdinalIgnoreCase);
            var temporaries = new List<string>(renamed.Count);
            for (int i = 0; i < renamed.Count; i++)
            {
                string temporary;
                int suffix = i;
                do
                {
                    temporary = $"__wb_tmp_{suffix}";
                    suffix += renamed.Count;
                }
                while (taken.Contains(temporary));
                taken.Add(temporary);
                temporaries.Add(temporary);
            }
            for (int i = 0; i < renamed.Count; i++)
                renameSheet(renamed[i].OriginalName!, temporaries[i]);
            for (int i = 0; i < renamed.Count; i++)
                renameSheet(temporaries[i], renamed[i].Name);
        }

        for (int i = 0; i < _sheets.Count; i++)
        {
            if (_sheets[i].OriginalName is null)
                _ = addSheet(_sheets[i].Name, i);
        }

        string[] wanted = _sheets.Select(sheet => sheet.Name).ToArray();
        if (!sheetNames().SequenceEqual(wanted, StringComparer.Ordinal))
            reorderSheets(wanted);
    }

    internal static void ValidateSheetName(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 31)
            throw new ArgumentException("Worksheet names cannot exceed 31 characters.", nameof(name));
        if (name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0)
            throw new ArgumentException("Worksheet names cannot contain any of the characters [ ] : * ? / \\.", nameof(name));
    }

    public void Dispose()
    {
        _disposed = true;
    }

    private void ThrowIfDisposed() => ObjectDisposedException.ThrowIf(_disposed, this);
}

/// <summary>One data field of a loaded pivot table.</summary>
public sealed record PivotValueInfo(int FieldIndex, string Function, string? Caption, string? NumberFormat = null);

/// <summary>
/// Loaded pivot layout used for surgical value-only re-rendering: the
/// row/column item lines (repeat count, grand flag, shared-cache indexes;
/// missing trailing fields aggregate over all items) and per-field shared
/// cache items, plus the absolute first data row/column.
/// </summary>
internal sealed class PivotSurgicalLayout
{
    internal List<(int Repeat, bool Grand, int[] Indexes)> RowLines { get; set; } = [];
    internal List<(int Repeat, bool Grand, int[] Indexes)> ColLines { get; set; } = [];
    internal int FirstDataRow { get; set; }
    internal int FirstDataCol { get; set; }
    internal List<List<object?>> SharedItemsByField { get; set; } = [];
}

/// <summary>
/// A pivot table definition loaded from the file (hosted on
/// <see cref="Worksheet.Pivots"/>): name, cache, location, source and the
/// field layout. Field indexes refer to <see cref="FieldNames"/> (the pivot
/// cache's fields, in order).
/// </summary>
public sealed class PivotInfo
{
    public string Name { get; internal set; } = string.Empty;

    internal string? OriginalName { get; set; }
    public required int CacheId { get; init; }
    public string? LocationRef { get; init; }
    public string? SourceTableName { get; init; }
    public string? SourceSheetName { get; init; }
    public string? SourceRef { get; init; }
    public IReadOnlyList<string> FieldNames { get; init; } = [];

    /// <summary>Row field indexes into <see cref="FieldNames"/> (editable; one field supported on re-render).</summary>
    public IReadOnlyList<int> RowFieldIndexes { get; set; } = [];

    /// <summary>Column field indexes into <see cref="FieldNames"/> (editable; at most one field supported on re-render).</summary>
    public IReadOnlyList<int> ColumnFieldIndexes { get; set; } = [];

    /// <summary>Page/filter field indexes into <see cref="FieldNames"/> (editable).</summary>
    public IReadOnlyList<int> PageFieldIndexes { get; set; } = [];

    /// <summary>Data fields (editable).</summary>
    public IReadOnlyList<PivotValueInfo> Values { get; set; } = [];

    internal List<int> OriginalRowFieldIndexes { get; set; } = [];
    internal List<int> OriginalColumnFieldIndexes { get; set; } = [];
    internal List<int> OriginalPageFieldIndexes { get; set; } = [];
    internal List<PivotValueInfo> OriginalValues { get; set; } = [];

    internal bool DefinitionChanged =>
        !RowFieldIndexes.SequenceEqual(OriginalRowFieldIndexes)
        || !ColumnFieldIndexes.SequenceEqual(OriginalColumnFieldIndexes)
        || !PageFieldIndexes.SequenceEqual(OriginalPageFieldIndexes)
        || !Values.SequenceEqual(OriginalValues);

    internal PivotSurgicalLayout? SurgicalLayout { get; set; }

    internal void AcceptDefinition()
    {
        OriginalName = Name;
        OriginalRowFieldIndexes = RowFieldIndexes.ToList();
        OriginalColumnFieldIndexes = ColumnFieldIndexes.ToList();
        OriginalPageFieldIndexes = PageFieldIndexes.ToList();
        OriginalValues = Values.ToList();
    }
}

/// <summary>A slicer definition loaded from the file (hosted on <see cref="Worksheet.Slicers"/>).</summary>
public sealed class SlicerInfo
{
    public string Name { get; internal set; } = string.Empty;

    internal string? OriginalName { get; set; }
    public required string CacheName { get; init; }
    /// <summary>Slicer caption (editable; written on save when changed).</summary>
    public string? Caption { get; set; }
    public int Columns { get; init; } = 1;
    public bool IsPivotSlicer { get; init; }
    public string? FieldName { get; init; }
    public string? PivotName { get; init; }
    public string? TableName { get; init; }
    public string? Anchor { get; init; }
    public int? Width { get; init; }
    public int? Height { get; init; }

    /// <summary>
    /// Selected shared-cache item indexes (editable for pivot slicers on save;
    /// null when the selection is not stored that way, as for table slicers).
    /// </summary>
    public IReadOnlyList<int>? SelectedIndexes { get; set; }

    internal string? OriginalCaption { get; set; }
    internal List<int>? OriginalSelectedIndexes { get; set; }

    internal void AcceptEdits()
    {
        OriginalName = Name;
        OriginalCaption = Caption;
        OriginalSelectedIndexes = SelectedIndexes?.ToList();
    }
}

/// <summary>A timeline definition loaded from the file (hosted on <see cref="Worksheet.Timelines"/>).</summary>
public sealed class TimelineInfo
{
    public string Name { get; internal set; } = string.Empty;

    internal string? OriginalName { get; set; }
    public required string CacheName { get; init; }
    /// <summary>Timeline caption (editable; written on save when changed).</summary>
    public string? Caption { get; set; }
    public string? FieldName { get; init; }
    public string? PivotName { get; init; }

    /// <summary>Filter start bound (editable; written on save when changed).</summary>
    public DateTime? Start { get; set; }

    /// <summary>Filter end bound (editable; written on save when changed).</summary>
    public DateTime? End { get; set; }
    public string? Anchor { get; init; }
    public int? Width { get; init; }
    public int? Height { get; init; }

    internal string? OriginalCaption { get; set; }
    internal DateTime? OriginalStart { get; set; }
    internal DateTime? OriginalEnd { get; set; }

    internal void AcceptEdits()
    {
        OriginalName = Name;
        OriginalCaption = Caption;
        OriginalStart = Start;
        OriginalEnd = End;
    }
}

/// <summary>A hyperlink loaded from the file (hosted on <see cref="Worksheet.Hyperlinks"/>).</summary>
public sealed class HyperlinkInfo
{
    /// <summary>Cell reference carrying the link, e.g. <c>"B2"</c>.</summary>
    public required string Ref { get; init; }

    /// <summary>Link target: an external URL or an internal <c>#Sheet!Cell</c> location.</summary>
    public required string Target { get; init; }

    public string? Tooltip { get; init; }
    public string? Display { get; init; }
}

/// <summary>One series of a loaded chart (formulas/title editable; written on save when changed).</summary>
public sealed class ChartSeriesInfo
{
    public string? TitleFormula { get; set; }
    public string? TitleText { get; set; }
    public string? ValuesFormula { get; set; }
    public string? CategoriesFormula { get; set; }
    public string? XValuesFormula { get; set; }

    internal ChartSeriesInfo Copy() => new()
    {
        TitleFormula = TitleFormula,
        TitleText = TitleText,
        ValuesFormula = ValuesFormula,
        CategoriesFormula = CategoriesFormula,
        XValuesFormula = XValuesFormula,
    };
}

/// <summary>A chart loaded from the file (hosted on <see cref="Worksheet.Charts"/>).</summary>
public sealed class ChartInfo
{
    public required string Name { get; init; }
    public string? Anchor { get; init; }

    /// <summary>Chart type: bar, barh, line, area, pie, doughnut, scatter or radar.</summary>
    public required string ChartType { get; init; }

    /// <summary>Chart title text (editable; written on save when changed, null clears).</summary>
    public string? Title { get; set; }

    /// <summary>Series (editable formulas/title; adding or removing series is not supported yet).</summary>
    public IReadOnlyList<ChartSeriesInfo> Series { get; set; } = [];

    internal string? OriginalName { get; set; }
    internal string? OriginalTitle { get; set; }
    internal List<ChartSeriesInfo> OriginalSeries { get; set; } = [];

    internal void AcceptEdits()
    {
        OriginalName = Name;
        OriginalTitle = Title;
        OriginalSeries = Series.Select(s => s.Copy()).ToList();
    }
}

/// <summary>
/// A chartsheet: a sheet holding one chart over a worksheet's data. For
/// loaded workbooks <see cref="LoadedChart"/> carries the parsed chart; for
/// chartsheets added with <see cref="Workbook.AddChartsheet"/> <see cref="Chart"/>
/// holds the creation chart until it is written on save (XLSX only).
/// </summary>
public sealed class Chartsheet
{
    internal Chartsheet(string name) => Name = name;

    public string Name { get; }

    /// <summary>The creation chart for a pending chartsheet added in this session.</summary>
    public Chart? Chart { get; set; }

    /// <summary>The parsed chart for a chartsheet loaded from the file.</summary>
    public ChartInfo? LoadedChart { get; internal set; }

    /// <summary>Source worksheet name for the chart's data (null: first worksheet).</summary>
    public string? SourceSheetName { get; init; }

    internal bool Saved { get; set; }
}

/// <summary>
/// One worksheet of a loaded <see cref="Workbook"/>: cell values keyed by
/// absolute zero-based row/column, edited through A1 references such as
/// <c>sheet["B2"]</c>. Values are the reader's native scalars (numbers,
/// strings, booleans, dates) or whatever a <see cref="Formula"/> the user
/// assigns; assigning null clears the cell on save.
/// </summary>
public sealed class Worksheet
{
    private readonly Dictionary<(int Row, int Column), object?> _cells;
    private readonly Dictionary<(int Row, int Column), object?> _original;
    private readonly Dictionary<string, string> _styleAssignments = new(StringComparer.Ordinal);

    internal Worksheet(string name, Dictionary<(int Row, int Column), object?> cells)
    {
        Name = name;
        OriginalName = name;
        _cells = new Dictionary<(int, int), object?>(cells);
        _original = new Dictionary<(int, int), object?>(cells);
    }

    internal Worksheet(string name)
    {
        Name = name;
        _cells = [];
        _original = [];
    }

    public string Name { get; internal set; }

    private List<PivotInfo> _pivots = [];

    /// <summary>Pivot tables hosted on this worksheet (loaded workbooks only; empty otherwise).</summary>
    public IReadOnlyList<PivotInfo> Pivots => _pivots;

    internal void SetPivots(List<PivotInfo> pivots) => _pivots = pivots;

    private List<SlicerInfo> _slicers = [];
    private List<TimelineInfo> _timelines = [];

    /// <summary>Slicers hosted on this worksheet (loaded workbooks only; empty otherwise).</summary>
    public IReadOnlyList<SlicerInfo> Slicers => _slicers;

    /// <summary>Timelines hosted on this worksheet (loaded workbooks only; empty otherwise).</summary>
    public IReadOnlyList<TimelineInfo> Timelines => _timelines;

    internal void SetSlicers(List<SlicerInfo> slicers) => _slicers = slicers;

    internal void SetTimelines(List<TimelineInfo> timelines) => _timelines = timelines;

    private List<HyperlinkInfo> _hyperlinks = [];

    /// <summary>Hyperlinks on this worksheet (loaded workbooks only; empty otherwise).</summary>
    public IReadOnlyList<HyperlinkInfo> Hyperlinks => _hyperlinks;

    internal void SetHyperlinks(List<HyperlinkInfo> hyperlinks) => _hyperlinks = hyperlinks;

    private List<ChartInfo> _charts = [];

    /// <summary>Charts hosted on this worksheet (loaded workbooks only; empty otherwise).</summary>
    public IReadOnlyList<ChartInfo> Charts => _charts;

    internal void SetCharts(List<ChartInfo> charts) => _charts = charts;

    private readonly List<string> _removedCharts = [];

    internal IReadOnlyList<string> RemovedCharts => _removedCharts;

    /// <summary>Removes a chart from this worksheet on save (part, drawing frame and relationships).</summary>
    public void RemoveChart(string chartName)
    {
        ArgumentNullException.ThrowIfNull(chartName);
        ChartInfo? chart = _charts.FirstOrDefault(c => string.Equals(c.Name, chartName, StringComparison.Ordinal));
        if (chart is null)
            throw new KeyNotFoundException($"Chart '{chartName}' was not found on worksheet '{Name}'.");
        _charts.Remove(chart);
        _removedCharts.Add(chart.OriginalName ?? chart.Name);
    }

    private readonly List<(string OldName, string NewName)> _renamedSlicers = [];
    private readonly List<string> _removedSlicers = [];
    private readonly List<(string OldName, string NewName)> _renamedTimelines = [];
    private readonly List<string> _removedTimelines = [];

    internal IReadOnlyList<(string OldName, string NewName)> RenamedSlicers => _renamedSlicers;
    internal IReadOnlyList<string> RemovedSlicers => _removedSlicers;
    internal IReadOnlyList<(string OldName, string NewName)> RenamedTimelines => _renamedTimelines;
    internal IReadOnlyList<string> RemovedTimelines => _removedTimelines;

    /// <summary>Renames a slicer on this worksheet (staged until save).</summary>
    public void RenameSlicer(string oldName, string newName)
    {
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);
        SlicerInfo? slicer = _slicers.FirstOrDefault(s => string.Equals(s.Name, oldName, StringComparison.Ordinal));
        if (slicer is null)
            throw new KeyNotFoundException($"Slicer '{oldName}' was not found on worksheet '{Name}'.");
        if (_slicers.Any(s => !ReferenceEquals(s, slicer) && string.Equals(s.Name, newName, StringComparison.Ordinal))
            || _timelines.Any(t => string.Equals(t.Name, newName, StringComparison.Ordinal)))
        {
            throw new ArgumentException($"A slicer or timeline named '{newName}' already exists on worksheet '{Name}'.", nameof(newName));
        }
        RenameStaged(slicer.OriginalName ?? slicer.Name, newName, _renamedSlicers);
        slicer.Name = newName;
    }

    /// <summary>Removes a slicer from this worksheet on save (parts, cache, drawing frame and cache defined name).</summary>
    public void RemoveSlicer(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        SlicerInfo? slicer = _slicers.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.Ordinal));
        if (slicer is null)
            throw new KeyNotFoundException($"Slicer '{name}' was not found on worksheet '{Name}'.");
        _slicers.Remove(slicer);
        _removedSlicers.Add(slicer.OriginalName ?? slicer.Name);
        _renamedSlicers.RemoveAll(r => string.Equals(r.OldName, slicer.OriginalName ?? slicer.Name, StringComparison.Ordinal));
    }

    /// <summary>Renames a timeline on this worksheet (staged until save).</summary>
    public void RenameTimeline(string oldName, string newName)
    {
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);
        TimelineInfo? timeline = _timelines.FirstOrDefault(t => string.Equals(t.Name, oldName, StringComparison.Ordinal));
        if (timeline is null)
            throw new KeyNotFoundException($"Timeline '{oldName}' was not found on worksheet '{Name}'.");
        if (_timelines.Any(t => !ReferenceEquals(t, timeline) && string.Equals(t.Name, newName, StringComparison.Ordinal))
            || _slicers.Any(s => string.Equals(s.Name, newName, StringComparison.Ordinal)))
        {
            throw new ArgumentException($"A slicer or timeline named '{newName}' already exists on worksheet '{Name}'.", nameof(newName));
        }
        RenameStaged(timeline.OriginalName ?? timeline.Name, newName, _renamedTimelines);
        timeline.Name = newName;
    }

    /// <summary>Removes a timeline from this worksheet on save (parts, cache, drawing frame and cache defined name).</summary>
    public void RemoveTimeline(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        TimelineInfo? timeline = _timelines.FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.Ordinal));
        if (timeline is null)
            throw new KeyNotFoundException($"Timeline '{name}' was not found on worksheet '{Name}'.");
        _timelines.Remove(timeline);
        _removedTimelines.Add(timeline.OriginalName ?? timeline.Name);
        _renamedTimelines.RemoveAll(r => string.Equals(r.OldName, timeline.OriginalName ?? timeline.Name, StringComparison.Ordinal));
    }

    private static void RenameStaged(string fileName, string newName, List<(string OldName, string NewName)> staged)
    {
        int existing = staged.FindIndex(r => string.Equals(r.OldName, fileName, StringComparison.Ordinal));
        if (existing >= 0)
        {
            if (string.Equals(fileName, newName, StringComparison.Ordinal))
                staged.RemoveAt(existing);
            else
                staged[existing] = (fileName, newName);
        }
        else if (!string.Equals(fileName, newName, StringComparison.Ordinal))
        {
            staged.Add((fileName, newName));
        }
    }

    private readonly List<string> _removedPivots = [];
    private readonly List<(string OldName, string NewName)> _renamedPivots = [];

    internal IReadOnlyList<string> RemovedPivots => _removedPivots;

    internal IReadOnlyList<(string OldName, string NewName)> RenamedPivots => _renamedPivots;

    /// <summary>
    /// Renames a pivot table hosted on this worksheet (staged until save;
    /// slicer/timeline cache references follow). Renaming the same pivot
    /// twice before saving renames it once from its file name.
    /// </summary>
    public void RenamePivot(string oldName, string newName)
    {
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);
        PivotInfo? pivot = _pivots.FirstOrDefault(p => string.Equals(p.Name, oldName, StringComparison.Ordinal));
        if (pivot is null)
            throw new KeyNotFoundException($"Pivot table '{oldName}' was not found on worksheet '{Name}'.");
        if (_pivots.Any(p => !ReferenceEquals(p, pivot) && string.Equals(p.Name, newName, StringComparison.Ordinal)))
            throw new ArgumentException($"A pivot table named '{newName}' already exists on worksheet '{Name}'.", nameof(newName));
        string fileName = pivot.OriginalName ?? pivot.Name;
        pivot.Name = newName;
        int existing = _renamedPivots.FindIndex(r => string.Equals(r.OldName, fileName, StringComparison.Ordinal));
        if (existing >= 0)
        {
            if (string.Equals(fileName, newName, StringComparison.Ordinal))
                _renamedPivots.RemoveAt(existing);
            else
                _renamedPivots[existing] = (fileName, newName);
        }
        else if (!string.Equals(fileName, newName, StringComparison.Ordinal))
        {
            _renamedPivots.Add((fileName, newName));
        }
    }

    /// <summary>
    /// Removes a pivot table hosted on this worksheet: on save its parts,
    /// relationships and workbook cache entry are removed and the rendered
    /// range is cleared. Pivots referenced by slicers are refused by the
    /// updaters. Removing the same pivot twice throws.
    /// </summary>
    public void RemovePivot(string pivotName)
    {
        ArgumentNullException.ThrowIfNull(pivotName);
        PivotInfo? pivot = _pivots.FirstOrDefault(p => string.Equals(p.Name, pivotName, StringComparison.Ordinal));
        if (pivot is null)
            throw new KeyNotFoundException($"Pivot table '{pivotName}' was not found on worksheet '{Name}'.");
        _pivots.Remove(pivot);
        _removedPivots.Add(pivot.Name);
    }

    /// <summary>Name under which the sheet exists in the source file; null for a sheet added to the model.</summary>
    internal string? OriginalName { get; private set; }

    internal void Rename(string newName) => Name = newName;

    /// <summary>The cell at an A1 reference such as <c>"B2"</c>; null when empty. Setting null clears the cell.</summary>
    public object? this[string reference]
    {
        get => GetCell(reference);
        set => SetCell(reference, value);
    }

    /// <summary>Value at an A1 reference, or null when the cell is empty.</summary>
    public object? GetCell(string reference)
    {
        (int row, int column) = ParseCell(reference);
        return _cells.TryGetValue((row, column), out object? value) ? value : null;
    }

    internal object? ValueAt(int row, int column)
        => _cells.TryGetValue((row, column), out object? value) ? value : null;

    /// <summary>Sets the cell at an A1 reference; null clears it.</summary>
    public void SetCell(string reference, object? value)
    {
        (int row, int column) = ParseCell(reference);
        if (value is null or DBNull)
            _cells.Remove((row, column));
        else
            _cells[(row, column)] = value;
    }

    /// <summary>
    /// Assigns a named style (registered with <c>Workbook.AddNamedStyle</c>) to
    /// the cell at an A1 reference; null clears the assignment. On save the
    /// style's formatting is registered in the styles part and applied to the
    /// cell (created workbooks via the writers, loaded ones via the updaters).
    /// </summary>
    public void SetCellStyleName(string reference, string? styleName)
    {
        (int row, int column) = ParseCell(reference);
        string key = UpdaterXmlUtils.ColumnToLetters(column) + (row + 1).ToString(CultureInfo.InvariantCulture);
        if (string.IsNullOrWhiteSpace(styleName))
            _styleAssignments.Remove(key);
        else
            _styleAssignments[key] = styleName;
    }

    /// <summary>The named style assigned to the cell at an A1 reference, or null.</summary>
    public string? GetCellStyleName(string reference)
    {
        (int row, int column) = ParseCell(reference);
        string key = UpdaterXmlUtils.ColumnToLetters(column) + (row + 1).ToString(CultureInfo.InvariantCulture);
        return _styleAssignments.TryGetValue(key, out string? styleName) ? styleName : null;
    }

    internal IReadOnlyDictionary<string, string> StyleAssignments => _styleAssignments;

    internal object?[][] GetValuesWithStyles(IReadOnlyDictionary<string, NamedStyle> stylesByName)
    {
        object?[][] values = GetValues();
        if (_styleAssignments.Count == 0)
            return values;
        if (values.Length == 0)
        {
            int maxRow = 0;
            int maxColumn = 0;
            foreach (string key in _styleAssignments.Keys)
            {
                var bounds = A1Reference.ParseRangeBounds(key);
                maxRow = Math.Max(maxRow, bounds.FirstRow + 1);
                maxColumn = Math.Max(maxColumn, bounds.FirstColumn + 1);
            }
            values = new object?[maxRow][];
            for (int r = 0; r < maxRow; r++)
                values[r] = new object?[maxColumn];
        }
        foreach (var (reference, styleName) in _styleAssignments)
        {
            if (string.Equals(styleName, "Normal", StringComparison.OrdinalIgnoreCase))
                continue;
            var bounds = A1Reference.ParseRangeBounds(reference);
            if (bounds.FirstRow >= values.Length || bounds.FirstColumn >= values[bounds.FirstRow].Length)
            {
                int newRows = Math.Max(values.Length, bounds.FirstRow + 1);
                int newColumns = Math.Max(bounds.FirstColumn + 1, values.Length > 0 ? values[0].Length : 0);
                Array.Resize(ref values, newRows);
                for (int r = 0; r < values.Length; r++)
                {
                    if (values[r] is null || values[r].Length < newColumns)
                    {
                        var row = new object?[newColumns];
                        values[r]?.CopyTo(row, 0);
                        values[r] = row;
                    }
                }
            }
            values[bounds.FirstRow][bounds.FirstColumn] =
                new StyledCell(values[bounds.FirstRow][bounds.FirstColumn], stylesByName[styleName].ToCellStyle());
        }
        return values;
    }

    /// <summary>One-based row index of the last row holding a value (1 for an empty sheet).</summary>
    public int MaxRow => _cells.Count == 0 ? 1 : _cells.Keys.Max(key => key.Row) + 1;

    /// <summary>One-based column index of the last column holding a value (1 for an empty sheet).</summary>
    public int MaxColumn => _cells.Count == 0 ? 1 : _cells.Keys.Max(key => key.Column) + 1;

    /// <summary>
    /// The sheet's values as a jagged array from A1 to the last used
    /// row/column, null-padded (empty for an empty sheet).
    /// </summary>
    public object?[][] GetValues()
    {
        if (_cells.Count == 0)
            return [];
        int maxRow = MaxRow;
        int maxColumn = MaxColumn;
        var rows = new object?[maxRow][];
        for (int r = 0; r < maxRow; r++)
        {
            var row = new object?[maxColumn];
            for (int c = 0; c < maxColumn; c++)
                row[c] = _cells.TryGetValue((r, c), out object? value) ? value : null;
            rows[r] = row;
        }
        return rows;
    }

    /// <summary>
    /// Appends a row after the last used row and returns its 1-based row
    /// number. Null values leave the cell empty; a <see cref="StyledCell"/>
    /// contributes its value (assign styles with <see cref="SetCellStyleName"/>).
    /// </summary>
    public int AppendRow(IEnumerable<object?> values)
    {
        ArgumentNullException.ThrowIfNull(values);
        int row = _cells.Count == 0 ? 0 : MaxRow;
        int column = 0;
        foreach (object? value in values)
        {
            object? unwrapped = value is StyledCell styled ? styled.Value : value;
            if (unwrapped is not null and not DBNull)
                _cells[(row, column)] = unwrapped;
            column++;
        }
        return row + 1;
    }

    internal Dictionary<string, object?> ChangedCells()
    {
        var changes = new Dictionary<string, object?>(StringComparer.Ordinal);
        var keys = new HashSet<(int, int)>(_original.Keys);
        keys.UnionWith(_cells.Keys);
        foreach ((int row, int column) in keys)
        {
            object? before = _original.TryGetValue((row, column), out object? original) ? original : null;
            object? now = _cells.TryGetValue((row, column), out object? current) ? current : null;
            if (ValuesEqual(before, now))
                continue;
            string reference = UpdaterXmlUtils.ColumnToLetters(column)
                + (row + 1).ToString(CultureInfo.InvariantCulture);
            changes[reference] = now;
        }
        return changes;
    }

    internal void AcceptChanges()
    {
        _original.Clear();
        foreach (var (key, value) in _cells)
            _original[key] = value;
        OriginalName = Name;
        _removedPivots.Clear();
        _renamedPivots.Clear();
        foreach (PivotInfo pivot in _pivots)
            pivot.AcceptDefinition();
        _renamedSlicers.Clear();
        _removedSlicers.Clear();
        _renamedTimelines.Clear();
        _removedTimelines.Clear();
        foreach (SlicerInfo slicer in _slicers)
            slicer.AcceptEdits();
        foreach (TimelineInfo timeline in _timelines)
            timeline.AcceptEdits();
        _removedCharts.Clear();
        foreach (ChartInfo chart in _charts)
            chart.AcceptEdits();
    }

    private static bool ValuesEqual(object? left, object? right)
    {
        if (left is null or DBNull || right is null or DBNull)
            return left is null or DBNull && right is null or DBNull;
        if (left is bool || right is bool)
            return left is bool lb && right is bool rb && lb == rb;
        if (left.GetType() == right.GetType())
            return left.Equals(right);
        if ((left is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal)
            && (right is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal))
        {
            return Convert.ToDouble(left, CultureInfo.InvariantCulture)
                .Equals(Convert.ToDouble(right, CultureInfo.InvariantCulture));
        }
        return false;
    }

    private static (int Row, int Column) ParseCell(string reference)
    {
        ArgumentNullException.ThrowIfNull(reference);
        var bounds = A1Reference.ParseRangeBounds(reference);
        if (bounds.FirstRow != bounds.LastRow || bounds.FirstColumn != bounds.LastColumn)
            throw new ArgumentException($"expected a single cell reference, got '{reference}'", nameof(reference));
        return (bounds.FirstRow, bounds.FirstColumn);
    }
}
