using System.Buffers.Binary;
using System.Data;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace SpreadSheetTasks;

/// <summary>
/// Replaces the cell data of an existing XLSB worksheet while preserving the
/// workbook package, worksheet metadata, styles and other sheets.
/// </summary>
public sealed class XlsbUpdater : IDisposable
{
    // Avoid staging overhead for small readers; measurements show the balance changes around 16K rows.
    private const int ReaderInMemoryRowLimit = 16_384;

    private readonly record struct SharedStringsCheckpoint(
        Biff12UpdaterUtils.SharedStringsState? State,
        int ValueCount,
        uint TotalCount,
        uint UniqueCount,
        int EndSstOffset,
        int CommittedValueCount,
        bool Dirty);

    private static readonly HashSet<uint> CellRecordIds =
    [0x0001, 0x0002, 0x0003, 0x0004, 0x0005, 0x0006, 0x0007, 0x0008, 0x0009, 0x000A, 0x000B];

    private const int RkIntegerLowerLimit = -(1 << 29);
    private const int RkIntegerUpperLimit = (1 << 29) - 1;

    private readonly UpdaterPackage _package;
    private readonly string _sourcePath;
    private readonly Dictionary<string, string> _sheetNameToPath = new(StringComparer.Ordinal);
    private readonly List<string> _sheetNames = [];
    private readonly List<string> _pivotCachePaths = [];
    private readonly Dictionary<string, string> _relationshipTargets = new(StringComparer.Ordinal);
    private readonly HashSet<string> _chartsheetNames = new(StringComparer.Ordinal);
    private string? _sharedStringsPath;
    private string? _stylesPath;
    private Biff12UpdaterUtils.SharedStringsState? _sharedStrings;
    private bool _uses1904DateSystem;
    private bool _disposed;
    private XlsbFormulaContext? _replaceContext;
    private string _replaceSheetName = string.Empty;
    private readonly List<(int FirstRow, int FirstColumn, int LastRow, int LastColumn)> _arrayRanges = [];
    private readonly HashSet<int> _followerColumnsThisRow = [];
    private bool _wroteFormula;

    /// <summary>Opens an existing XLSB file for in-memory updates.</summary>
    public XlsbUpdater(string inputPath)
    {
        ArgumentNullException.ThrowIfNull(inputPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(inputPath);

        _sourcePath = Path.GetFullPath(inputPath);
        UpdaterPackage.EnsureExtension(_sourcePath, ".xlsb", nameof(XlsbUpdater));
        _package = UpdaterPackage.Load(_sourcePath);
        if (_package.Contains("xl/workbook.xml"))
        {
            _package.Dispose();
            throw new InvalidDataException("The supplied file is XLSX. Use XlsxUpdater for .xlsx files.");
        }
        if (!_package.Contains("xl/workbook.bin"))
        {
            _package.Dispose();
            throw new InvalidDataException("The supplied file is not a valid XLSB workbook (xl/workbook.bin is missing).");
        }

        try
        {
            LoadWorkbookStructure();
        }
        catch
        {
            _package.Dispose();
            throw;
        }
    }

    /// <summary>Returns worksheet names in workbook order.</summary>
    public IReadOnlyList<string> GetSheetNames()
    {
        ThrowIfDisposed();
        return _sheetNames.ToArray();
    }

    private sealed class BundleEntry
    {
        internal BundleEntry(int? oldIndex, uint state, uint tabId, string rid, string name)
        {
            OldIndex = oldIndex;
            State = state;
            TabId = tabId;
            Rid = rid;
            Name = name;
        }

        internal int? OldIndex { get; }
        internal uint State { get; set; }
        internal uint TabId { get; }
        internal string Rid { get; }
        internal string Name { get; set; }

        internal byte[] Payload()
        {
            using var output = new MemoryStream();
            Span<byte> word = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(word, State);
            output.Write(word);
            BinaryPrimitives.WriteUInt32LittleEndian(word, TabId);
            output.Write(word);
            byte[] ridWide = XlsbFormulaContext.WideString(Rid);
            output.Write(ridWide, 0, ridWide.Length);
            byte[] nameWide = XlsbFormulaContext.WideString(Name);
            output.Write(nameWide, 0, nameWide.Length);
            return output.ToArray();
        }
    }

    private static List<BundleEntry> ReadBundles(byte[] workbook)
    {
        var entries = new List<BundleEntry>();
        foreach (var record in XlsbFormulaContext.ReadRecords(workbook))
        {
            if (record.Id != 0x9C)
                continue;
            if (record.DataEnd - record.DataStart < 8)
                throw new InvalidDataException("XLSB sheet bundle record is cut short.");
            uint state = BinaryPrimitives.ReadUInt32LittleEndian(workbook.AsSpan(record.DataStart, 4));
            uint tabId = BinaryPrimitives.ReadUInt32LittleEndian(workbook.AsSpan(record.DataStart + 4, 4));
            string rid = XlsbFormulaContext.ReadWideString(workbook, record.DataStart + 8, out int next);
            string name = XlsbFormulaContext.ReadWideString(workbook, next, out _);
            entries.Add(new BundleEntry(entries.Count, state, tabId, rid ?? string.Empty, name ?? string.Empty));
        }
        return entries;
    }

    private static uint SheetStateCode(string state) => state switch
    {
        "visible" => 0,
        "hidden" => 1,
        "veryHidden" => 2,
        _ => throw new ArgumentException($"invalid sheet state '{state}'", nameof(state)),
    };

    private static string SheetStateName(uint code) => code switch
    {
        1 => "hidden",
        2 => "veryHidden",
        _ => "visible",
    };

    /// <summary>Sheet visibility (<c>visible</c>, <c>hidden</c> or <c>veryHidden</c>) by name.</summary>
    public IReadOnlyDictionary<string, string> GetSheetStates()
    {
        ThrowIfDisposed();
        var states = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (BundleEntry entry in ReadBundles(_package.GetPart("xl/workbook.bin")))
            states[entry.Name] = SheetStateName(entry.State);
        return states;
    }

    /// <summary>The index of the sheet Excel shows when the workbook opens.</summary>
    public int GetActiveSheet()
    {
        ThrowIfDisposed();
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        foreach (var record in XlsbFormulaContext.ReadRecords(workbook))
        {
            if (record.Id == 0x9E && record.DataEnd - record.DataStart >= 28)
                return (int)BinaryPrimitives.ReadUInt32LittleEndian(workbook.AsSpan(record.DataStart + 24, 4));
        }
        return 0;
    }

    /// <summary>Makes the sheet at zero-based <paramref name="index"/> the active one.</summary>
    public void SetActiveSheet(int index)
    {
        ThrowIfDisposed();
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        List<BundleEntry> entries = ReadBundles(workbook);
        if (index < 0 || index >= entries.Count)
            throw new ArgumentOutOfRangeException(nameof(index), "active sheet index out of range");
        // firstSheet clamps to the active sheet (and keeps its old value when smaller).
        byte[] updated = PatchBookViews(workbook, pair =>
            (Math.Min(pair.First, (uint)index), (uint)index));
        if (!updated.AsSpan().SequenceEqual(workbook))
            _package.SetPart("xl/workbook.bin", updated);
    }

    /// <summary>Sets a sheet to <c>visible</c>, <c>hidden</c> or <c>veryHidden</c>.</summary>
    public void SetSheetState(string name, string state)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        XlsxUpdater.CheckSheetState(state);
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        List<BundleEntry> entries = ReadBundles(workbook);
        BundleEntry? entry = entries.FirstOrDefault(candidate =>
            string.Equals(candidate.Name, name, StringComparison.Ordinal));
        if (entry is null)
            throw new KeyNotFoundException($"Worksheet not found: {name}");
        uint code = SheetStateCode(state);
        if (entry.State == code)
            return;
        entry.State = code;
        _package.SetPart("xl/workbook.bin", RewriteSheetList(workbook, entries));
    }

    // Excel's chartsheet part template (153 bytes): BrtBeginSheet, wsProp,
    // view, margins, BrtDrawing (rId1), AC header block (uid patched per sheet), BrtEndSheet.
    private static readonly byte[] ChartsheetTemplateBin = Convert.FromHexString(
        "8101008b050ea1370040000000000000000000008b01008d010a0300a9000000000000008e01008c01009d050a00000000000000000000dc0330666666666666e63f666666666666e63f000000000000e83f000000000000e83f333333333333d33f333333333333d33fa6040c0400000072004900640031002506010000100080801810343e2717bf3c4b4cab86ad03846da0cb2600820100");
    private static readonly byte[] ChartsheetTemplateUid = Convert.FromHexString("343e2717bf3c4b4cab86ad03846da0cb");

    /// <summary>
    /// Adds a chartsheet holding one chart (given as chart-part XML): chartsheet,
    /// drawing and chart parts, relationships, content types and the workbook
    /// sheet bundle entry. Returns the chartsheet part path.
    /// </summary>
    public string AddChartsheet(string name, string chartXml)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(chartXml);
        XlsxUpdater.CheckSheetName(name, _sheetNames);
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        List<BundleEntry> entries = ReadBundles(workbook);
        if (entries.Any(entry => string.Equals(entry.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"A sheet named '{name}' already exists.", nameof(name));

        int NextNumber(string pattern)
        {
            int highest = 0;
            foreach (string part in _package.PartNames)
            {
                Match match = Regex.Match(part, pattern, RegexOptions.CultureInvariant);
                if (match.Success && int.TryParse(match.Groups[1].Value, out int number))
                    highest = Math.Max(highest, number);
            }
            return highest + 1;
        }

        int chartNumber = NextNumber(@"^xl/charts/chart(\d+)\.xml$");
        int drawingNumber = NextNumber(@"^xl/drawings/drawing(\d+)\.xml$");
        int chartsheetNumber = NextNumber(@"^xl/chartsheets/sheet(\d+)\.bin$");
        string chartPart = $"xl/charts/chart{chartNumber}.xml";
        string drawingPart = $"xl/drawings/drawing{drawingNumber}.xml";
        string chartsheetPart = $"xl/chartsheets/sheet{chartsheetNumber}.bin";

        byte[] chartsheetBytes = (byte[])ChartsheetTemplateBin.Clone();
        int uidOffset = chartsheetBytes.AsSpan().IndexOf(ChartsheetTemplateUid);
        if (uidOffset >= 0)
        {
            byte[] hash = System.Security.Cryptography.SHA1.HashData(
                System.Text.Encoding.UTF8.GetBytes($"xlspy:chartsheet:{chartsheetNumber}:{name}"));
            byte[] uid = hash[..16];
            uid[6] = (byte)((uid[6] & 0x0F) | 0x50);
            uid[8] = (byte)((uid[8] & 0x3F) | 0x80);
            uid.CopyTo(chartsheetBytes.AsSpan(uidOffset));
        }

        const string relsPath = "xl/_rels/workbook.bin.rels";
        XDocument rels = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
        XElement relsRoot = rels.Root!;
        XNamespace relsNs = relsRoot.Name.Namespace;
        var usedIds = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement relationship in relsRoot.Elements(relsNs + "Relationship"))
        {
            string? id = relationship.Attribute("Id")?.Value;
            if (id is not null)
                usedIds.Add(id);
        }
        int ridNumber = 1;
        while (usedIds.Contains($"rId{ridNumber}"))
            ridNumber++;
        string rid = $"rId{ridNumber}";
        relsRoot.Add(new XElement(relsNs + "Relationship",
            new XAttribute("Id", rid),
            new XAttribute("Type", CommentPartEditing.OfficeRelationshipsNamespaceUri + "/chartsheet"),
            new XAttribute("Target", CommentPartEditing.RelativeTarget("xl/workbook.bin", chartsheetPart))));

        string drawingRelsPath = CommentPartEditing.RelationshipsPathFor(drawingPart);
        XDocument drawingRels = CommentPartEditing.LoadRelationships(null);
        drawingRels.Root!.Add(new XElement(drawingRels.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rId1"),
            new XAttribute("Type", CommentPartEditing.OfficeRelationshipsNamespaceUri + "/chart"),
            new XAttribute("Target", CommentPartEditing.RelativeTarget(drawingPart, chartPart))));

        string chartsheetRelsPath = CommentPartEditing.RelationshipsPathFor(chartsheetPart);
        XDocument chartsheetRels = CommentPartEditing.LoadRelationships(null);
        chartsheetRels.Root!.Add(new XElement(chartsheetRels.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rId1"),
            new XAttribute("Type", CommentPartEditing.OfficeRelationshipsNamespaceUri + "/drawing"),
            new XAttribute("Target", CommentPartEditing.RelativeTarget(chartsheetPart, drawingPart))));

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        _ = CommentPartEditing.AddContentTypeOverride(types, chartPart,
            "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        _ = CommentPartEditing.AddContentTypeOverride(types, drawingPart,
            "application/vnd.openxmlformats-officedocument.drawing+xml");
        _ = CommentPartEditing.AddContentTypeOverride(types, chartsheetPart,
            "application/vnd.ms-excel.chartsheet");

        uint tabId = (entries.Count == 0 ? 0 : entries.Max(entry => entry.TabId)) + 1;
        entries.Add(new BundleEntry(null, 0, tabId, rid, name));

        var updates = new Dictionary<string, byte[]>
        {
            [chartPart] = Encoding.UTF8.GetBytes(chartXml),
            [drawingPart] = Encoding.UTF8.GetBytes(ChartEditing.ChartsheetDrawingXml),
            [chartsheetPart] = chartsheetBytes,
            [drawingRelsPath] = UpdaterXmlUtils.SaveXDocument(drawingRels),
            [chartsheetRelsPath] = UpdaterXmlUtils.SaveXDocument(chartsheetRels),
            [relsPath] = UpdaterXmlUtils.SaveXDocument(rels),
            ["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types),
            ["xl/workbook.bin"] = RewriteSheetList(workbook, entries),
        };
        ApplyParts(updates, []);
        _relationshipTargets[rid] = chartsheetPart;
        return chartsheetPart;
    }

    /// <summary>Adds an empty worksheet at <paramref name="index"/> (default: last); returns its part path.</summary>
    public string AddSheet(string name, int? index = null, string state = "visible")
    {
        ThrowIfDisposed();
        XlsxUpdater.CheckSheetName(name, _sheetNames);
        XlsxUpdater.CheckSheetState(state);
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        List<BundleEntry> entries = ReadBundles(workbook);
        string path = NextSheetPartBin();

        const string relsPath = "xl/_rels/workbook.bin.rels";
        XDocument rels = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
        XElement relsRoot = rels.Root!;
        XNamespace relsNs = relsRoot.Name.Namespace;
        var usedIds = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement relationship in relsRoot.Elements(relsNs + "Relationship"))
        {
            string? id = relationship.Attribute("Id")?.Value;
            if (id is not null)
                usedIds.Add(id);
        }
        int ridNumber = 1;
        while (usedIds.Contains($"rId{ridNumber}"))
            ridNumber++;
        string rid = $"rId{ridNumber}";
        relsRoot.Add(new XElement(relsNs + "Relationship",
            new XAttribute("Id", rid),
            new XAttribute("Type", CommentPartEditing.OfficeRelationshipsNamespaceUri + "/worksheet"),
            new XAttribute("Target", CommentPartEditing.RelativeTarget("xl/workbook.bin", path))));

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        _ = CommentPartEditing.AddContentTypeOverride(types, path, "application/vnd.ms-excel.worksheet");

        uint tabId = (entries.Count == 0 ? 0 : entries.Max(entry => entry.TabId)) + 1;
        var newEntry = new BundleEntry(null, SheetStateCode(state), tabId, rid, name);
        int position = index is null ? entries.Count : Math.Clamp(index.Value, 0, entries.Count);
        entries.Insert(position, newEntry);

        var updates = new Dictionary<string, byte[]>
        {
            [path] = EmptySheetBin,
            [relsPath] = UpdaterXmlUtils.SaveXDocument(rels),
            ["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types),
            ["xl/workbook.bin"] = RewriteSheetList(workbook, entries),
        };
        ApplyParts(updates, []);
        _relationshipTargets[rid] = path;
        RebuildBinSheetIndex(entries.Select(entry => entry.Name).ToList(), (name, path));
        return path;
    }

    /// <summary>
    /// Removes a sheet and its part/relationships. Formula references to it
    /// become #REF! through the externals remap and names local to it are
    /// tombstoned. Removing a sheet that hosts pivot tables, or that a pivot
    /// cache reads from, is refused.
    /// </summary>
    public void RemoveSheet(string name)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        if (!_sheetNameToPath.TryGetValue(name, out string? path))
            throw new KeyNotFoundException($"Worksheet not found: {name}");
        if (_sheetNames.Count == 1)
            throw new ArgumentException("a workbook must keep at least one sheet");

        string sheetRelsPath = CommentPartEditing.RelationshipsPathFor(path);
        if (_package.TryGetPart(sheetRelsPath) is { } sheetRelsBytes)
        {
            XDocument sheetRels = CommentPartEditing.LoadRelationships(sheetRelsBytes);
            XElement sheetRelsRoot = sheetRels.Root!;
            XNamespace sheetRelsNs = sheetRelsRoot.Name.Namespace;
            bool hostsPivot = sheetRelsRoot.Elements(sheetRelsNs + "Relationship")
                .Any(element => (element.Attribute("Type")?.Value ?? string.Empty)
                    .EndsWith("/pivotTable", StringComparison.Ordinal));
            if (hostsPivot)
            {
                throw new UnsupportedFeatureException(
                    $"sheet '{name}' holds pivot tables; removing it is not supported yet");
            }
        }
        foreach (string cachePart in _pivotCachePaths)
        {
            byte[] cache = _package.GetPart(cachePart);
            foreach (var record in XlsbFormulaContext.ReadRecords(cache))
            {
                if (record.Id != 0xBB || record.DataEnd - record.DataStart < 7)
                    continue;
                uint characterCount = BinaryPrimitives.ReadUInt32LittleEndian(
                    cache.AsSpan(record.DataStart + 3, 4));
                if (characterCount > int.MaxValue
                    || characterCount > (uint)((record.DataEnd - (record.DataStart + 7)) / 2))
                {
                    throw new InvalidDataException("Invalid XLSB pivot cache worksheet source.");
                }
                string sourceSheet = Biff12UpdaterUtils.ReadUtf16(
                    cache, record.DataStart + 7, (int)characterCount);
                if (string.Equals(sourceSheet, name, StringComparison.OrdinalIgnoreCase))
                {
                    throw new UnsupportedFeatureException(
                        $"sheet '{name}' is the source of a pivot cache; removing it is not supported yet");
                }
            }
        }

        byte[] workbook = _package.GetPart("xl/workbook.bin");
        List<BundleEntry> entries = ReadBundles(workbook);
        BundleEntry removedEntry = entries.First(candidate =>
            string.Equals(candidate.Name, name, StringComparison.Ordinal));
        entries.Remove(removedEntry);

        const string relsPath = "xl/_rels/workbook.bin.rels";
        XDocument rels = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
        XElement relsRoot = rels.Root!;
        XNamespace relsNs = relsRoot.Name.Namespace;
        XElement? relationship = relsRoot.Elements(relsNs + "Relationship")
            .FirstOrDefault(element => string.Equals(
                element.Attribute("Id")?.Value, removedEntry.Rid, StringComparison.Ordinal));
        relationship?.Remove();

        var removedParts = new List<string>();
        var skipRels = new HashSet<string>(StringComparer.Ordinal) { sheetRelsPath };
        DropBinSheetPartTree(path, removedParts, skipRels);

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        foreach (string removedPart in removedParts)
            _ = CommentPartEditing.RemoveContentTypeOverride(types, removedPart);

        var updates = new Dictionary<string, byte[]>
        {
            [relsPath] = UpdaterXmlUtils.SaveXDocument(rels),
            ["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types),
            ["xl/workbook.bin"] = RewriteSheetList(workbook, entries),
        };
        InvalidateCalculation(updates, removedParts);
        ApplyParts(updates, removedParts);
        _relationshipTargets.Remove(removedEntry.Rid);
        _chartsheetNames.Remove(name);
        RebuildBinSheetIndex(entries.Select(entry => entry.Name).ToList(), null);
    }

    /// <summary>
    /// Renames a sheet. Formulas address sheets by index, so only the bundle
    /// record changes (plus hyperlink locations and chart formulas that
    /// carry the old name as text).
    /// </summary>
    public void RenameSheet(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        if (!_sheetNameToPath.TryGetValue(oldName, out string? oldPath))
            throw new KeyNotFoundException($"Worksheet not found: {oldName}");
        if (string.Equals(oldName, newName, StringComparison.Ordinal))
            return;
        XlsxUpdater.CheckSheetName(newName,
            _sheetNames.Where(sheet => !string.Equals(sheet, oldName, StringComparison.Ordinal)));
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        List<BundleEntry> entries = ReadBundles(workbook);
        foreach (BundleEntry entry in entries)
        {
            if (string.Equals(entry.Name, oldName, StringComparison.Ordinal))
                entry.Name = newName;
        }

        var updates = new Dictionary<string, byte[]>();
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/charts/chart[^/]*\.xml$", RegexOptions.CultureInvariant))
                continue;
            string xml = Encoding.UTF8.GetString(_package.GetPart(part));
            string updated = XlsxUpdater.RenameChartXml(xml, oldName, newName);
            if (!string.Equals(updated, xml, StringComparison.Ordinal))
                updates[part] = Encoding.UTF8.GetBytes(updated);
        }
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/worksheets/sheet[^/]*\.bin$", RegexOptions.CultureInvariant))
                continue;
            byte[] data = _package.GetPart(part);
            byte[] updated = RenameHyperlinkLocations(data, oldName, newName);
            if (!updated.AsSpan().SequenceEqual(data))
                updates[part] = updated;
        }
        updates["xl/workbook.bin"] = RewriteSheetList(workbook, entries);
        ApplyParts(updates, []);

        _sheetNameToPath.Remove(oldName);
        _sheetNameToPath[newName] = oldPath;
        int nameIndex = _sheetNames.IndexOf(oldName);
        if (nameIndex >= 0)
            _sheetNames[nameIndex] = newName;
        if (_chartsheetNames.Remove(oldName))
            _chartsheetNames.Add(newName);
    }

    /// <summary>Puts the sheets in <paramref name="order"/> (every sheet name, once).</summary>
    public void ReorderSheets(IEnumerable<string> order)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(order);
        List<string> newOrder = order.ToList();
        if (!newOrder.OrderBy(name => name, StringComparer.Ordinal)
                .SequenceEqual(_sheetNames.OrderBy(name => name, StringComparer.Ordinal)))
        {
            throw new ArgumentException("order must list every sheet exactly once");
        }
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        List<BundleEntry> entries = ReadBundles(workbook);
        var byName = new Dictionary<string, BundleEntry>(StringComparer.Ordinal);
        foreach (BundleEntry entry in entries)
            byName[entry.Name] = entry;
        List<BundleEntry> newEntries = newOrder.Select(name => byName[name]).ToList();
        List<int> oldIndexes = newEntries.Select(entry => entry.OldIndex!.Value).ToList();
        if (oldIndexes.SequenceEqual(oldIndexes.OrderBy(value => value)))
            return;
        var updates = new Dictionary<string, byte[]>
        {
            ["xl/workbook.bin"] = RewriteSheetList(workbook, newEntries),
        };
        var removedParts = new List<string>();
        InvalidateCalculation(updates, removedParts);
        ApplyParts(updates, removedParts);
        RebuildBinSheetIndex(newOrder, null);
    }

    private bool BinSheetPartReferenced(string part, HashSet<string> skip)
    {
        foreach (string name in _package.PartNames)
        {
            if (!name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || skip.Contains(name))
                continue;
            XDocument document;
            try
            {
                document = CommentPartEditing.LoadRelationships(_package.GetPart(name));
            }
            catch
            {
                return true;
            }
            string source = name.StartsWith("_rels/", StringComparison.Ordinal)
                ? string.Empty
                : name[..^5].Replace("/_rels/", "/", StringComparison.Ordinal);
            XElement root = document.Root!;
            XNamespace ns = root.Name.Namespace;
            foreach (XElement relationship in root.Elements(ns + "Relationship"))
            {
                if (string.Equals(
                    relationship.Attribute("TargetMode")?.Value, "External", StringComparison.Ordinal))
                {
                    continue;
                }
                string? target = relationship.Attribute("Target")?.Value;
                if (target is not null
                    && string.Equals(
                        XlsbFormulaContext.ResolveSheetTarget(source, target), part, StringComparison.Ordinal))
                {
                    return true;
                }
            }
        }
        return false;
    }

    private void DropBinSheetPartTree(string part, List<string> removed, HashSet<string> skip)
    {
        if (removed.Contains(part) || !_package.Contains(part))
            return;
        removed.Add(part);
        string relsName = XlsbFormulaContext.SheetRelsPath(part);
        skip.Add(relsName);
        var targets = new List<string>();
        if (_package.Contains(relsName))
        {
            XDocument document = CommentPartEditing.LoadRelationships(_package.GetPart(relsName));
            XElement root = document.Root!;
            XNamespace ns = root.Name.Namespace;
            foreach (XElement relationship in root.Elements(ns + "Relationship"))
            {
                if (string.Equals(
                    relationship.Attribute("TargetMode")?.Value, "External", StringComparison.Ordinal))
                {
                    continue;
                }
                string? target = relationship.Attribute("Target")?.Value;
                if (target is not null)
                    targets.Add(XlsbFormulaContext.ResolveSheetTarget(part, target));
            }
            if (!removed.Contains(relsName))
                removed.Add(relsName);
        }
        foreach (string target in targets)
        {
            if (!removed.Contains(target) && !BinSheetPartReferenced(target, skip))
                DropBinSheetPartTree(target, removed, skip);
        }
    }

    private void RebuildBinSheetIndex(List<string> order, (string Name, string Path)? added)
    {
        var newPaths = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (string sheet in order)
        {
            if (added is { } addition && string.Equals(sheet, addition.Name, StringComparison.Ordinal))
                newPaths[sheet] = addition.Path;
            else if (_sheetNameToPath.TryGetValue(sheet, out string? existingPath))
                newPaths[sheet] = existingPath;
        }
        _sheetNameToPath.Clear();
        foreach (var (sheet, path) in newPaths)
            _sheetNameToPath[sheet] = path;
        _sheetNames.Clear();
        _sheetNames.AddRange(order);
    }

    private string NextSheetPartBin()
    {
        int highest = 0;
        foreach (string part in _package.PartNames)
        {
            Match match = Regex.Match(part, @"^xl/worksheets/sheet(\d+)\.bin$", RegexOptions.CultureInvariant);
            if (match.Success && int.TryParse(match.Groups[1].Value, out int number))
                highest = Math.Max(highest, number);
        }
        return $"xl/worksheets/sheet{highest + 1}.bin";
    }

    private byte[] RewriteSheetList(byte[] workbook, List<BundleEntry> entries)
    {
        List<string> oldNames = ReadBundles(workbook).Select(entry => entry.Name).ToList();
        var mapping = new Dictionary<int, int>();
        for (int newIndex = 0; newIndex < entries.Count; newIndex++)
        {
            if (entries[newIndex].OldIndex is int oldIndex)
                mapping[oldIndex] = newIndex;
        }
        bool identity = mapping.Count == oldNames.Count
            && mapping.All(pair => pair.Key == pair.Value);
        byte[] current = workbook;
        if (!identity)
        {
            var newTitles = entries.Select(entry => entry.Name).ToList();
            XlsbFormulaContext context = CreateFormulaContext();
            context.RemapSheetIndexes(mapping, newTitles);
            List<string> savedTitles = _sheetNames.ToList();
            _sheetNames.Clear();
            _sheetNames.AddRange(newTitles);
            try
            {
                current = context.WriteWorkbook(current);
            }
            finally
            {
                _sheetNames.Clear();
                _sheetNames.AddRange(savedTitles);
            }
        }

        using var output = new MemoryStream();
        bool wrote = false;
        foreach (var record in XlsbFormulaContext.ReadRecords(current))
        {
            if (record.Id == 0x9C)
            {
                if (!wrote)
                {
                    foreach (BundleEntry entry in entries)
                    {
                        byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x9C, entry.Payload());
                        output.Write(recordBytes, 0, recordBytes.Length);
                    }
                    wrote = true;
                }
                continue;
            }
            output.Write(current, record.HeaderStart, record.DataEnd - record.HeaderStart);
        }
        current = output.ToArray();

        if (!identity)
        {
            int count = entries.Count;
            current = PatchBookViews(current, pair =>
            {
                uint currentIndex = mapping.TryGetValue((int)pair.Current, out int mappedCurrent)
                    ? (uint)mappedCurrent
                    : (uint)Math.Min((int)pair.Current, count - 1);
                uint firstIndex = mapping.TryGetValue((int)pair.First, out int mappedFirst)
                    ? (uint)mappedFirst
                    : 0;
                if (entries[(int)currentIndex].State != 0)
                {
                    int visible = entries.FindIndex(entry => entry.State == 0);
                    currentIndex = visible >= 0 ? (uint)visible : 0;
                }
                return (Math.Min(firstIndex, currentIndex), currentIndex);
            });
        }
        return current;
    }

    private static byte[] PatchBookViews(
        byte[] workbook, Func<(uint First, uint Current), (uint First, uint Current)> change)
    {
        using var output = new MemoryStream();
        foreach (var record in XlsbFormulaContext.ReadRecords(workbook))
        {
            if (record.Id == 0x9E && record.DataEnd - record.DataStart >= 28)
            {
                byte[] payload = workbook[record.DataStart..record.DataEnd].ToArray();
                uint first = BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(20, 4));
                uint current = BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(24, 4));
                (uint newFirst, uint newCurrent) = change((first, current));
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(20, 4), newFirst);
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(24, 4), newCurrent);
                byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x9E, payload);
                output.Write(recordBytes, 0, recordBytes.Length);
            }
            else
            {
                output.Write(workbook, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
        }
        return output.ToArray();
    }

    private static byte[] RenameHyperlinkLocations(byte[] data, string oldName, string newName)
    {
        using var output = new MemoryStream();
        bool changed = false;
        foreach (var record in XlsbFormulaContext.ReadRecords(data))
        {
            if (record.Id == 0x1EE)
            {
                byte[] payload = data[record.DataStart..record.DataEnd];
                byte[] updated = RenameHlinkPayload(payload, oldName, newName);
                changed |= !updated.AsSpan().SequenceEqual(payload);
                byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x1EE, updated);
                output.Write(recordBytes, 0, recordBytes.Length);
            }
            else
            {
                output.Write(data, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
        }
        return changed ? output.ToArray() : data;
    }

    private static byte[] RenameHlinkPayload(byte[] payload, string oldName, string newName)
    {
        if (payload.Length < 16)
            return payload;
        try
        {
            string relationship = XlsbFormulaContext.ReadWideString(payload, 16, out int first) ?? string.Empty;
            string location = XlsbFormulaContext.ReadWideString(payload, first, out int second) ?? string.Empty;
            string tooltip = XlsbFormulaContext.ReadWideString(payload, second, out int third) ?? string.Empty;
            string display = XlsbFormulaContext.ReadWideString(payload, third, out int end) ?? string.Empty;
            string renamedLocation = XlsxUpdater.RenameSheetReferences(location, oldName, newName);
            string renamedDisplay = relationship.Length == 0 && string.Equals(display, location, StringComparison.Ordinal)
                ? XlsxUpdater.RenameSheetReferences(display, oldName, newName)
                : display;
            if (string.Equals(renamedLocation, location, StringComparison.Ordinal)
                && string.Equals(renamedDisplay, display, StringComparison.Ordinal))
            {
                return payload;
            }
            using var output = new MemoryStream();
            output.Write(payload, 0, 16);
            foreach (string value in new[] { relationship, renamedLocation, tooltip, renamedDisplay })
            {
                byte[] wide = XlsbFormulaContext.WideString(value);
                output.Write(wide, 0, wide.Length);
            }
            output.Write(payload, end, payload.Length - end);
            return output.ToArray();
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException)
        {
            return payload;
        }
    }

    private static readonly byte[] EmptySheetBin = BuildEmptySheetBin();

    private static byte[] BuildEmptySheetBin()
    {
        using var output = new MemoryStream();
        void WriteRecord(uint id, byte[] payload)
        {
            byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(id, payload);
            output.Write(recordBytes, 0, recordBytes.Length);
        }
        static byte[] UInt32s(params uint[] values)
        {
            byte[] bytes = new byte[values.Length * 4];
            for (int i = 0; i < values.Length; i++)
                BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(i * 4, 4), values[i]);
            return bytes;
        }
        WriteRecord(0x81, Array.Empty<byte>());
        WriteRecord(0x93, Convert.FromHexString("c904020040000000000000ffffffffffffffff00000000"));
        WriteRecord(0x94, new byte[16]);
        WriteRecord(0x85, Array.Empty<byte>());
        WriteRecord(0x89, Convert.FromHexString("dc0300000000000000000000000040000000640000000000000000000000"));
        WriteRecord(0x98, UInt32s(3, 0, 0, 0, 1, 0, 0, 0, 0));
        WriteRecord(0x8A, Array.Empty<byte>());
        WriteRecord(0x86, Array.Empty<byte>());
        var selectInfo = new byte[12];
        BinaryPrimitives.WriteInt32LittleEndian(selectInfo.AsSpan(0, 4), -1);
        BinaryPrimitives.WriteUInt16LittleEndian(selectInfo.AsSpan(4, 2), 8);
        BinaryPrimitives.WriteUInt16LittleEndian(selectInfo.AsSpan(6, 2), 300);
        WriteRecord(0x1E5, selectInfo);
        WriteRecord(0x91, Array.Empty<byte>());
        WriteRecord(0x92, Array.Empty<byte>());
        var printOptions = new byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(printOptions, 0x10);
        WriteRecord(0x1DD, printOptions);
        var margins = new byte[48];
        double[] marginValues = [0.7, 0.7, 0.75, 0.75, 0.3, 0.3];
        for (int i = 0; i < marginValues.Length; i++)
            BinaryPrimitives.WriteDoubleLittleEndian(margins.AsSpan(i * 8, 8), marginValues[i]);
        WriteRecord(0x1DC, margins);
        WriteRecord(0x82, Array.Empty<byte>());
        return output.ToArray();
    }

    /// <summary>The workbook's user defined names (built-in filter/print names excluded).</summary>
    public IReadOnlyList<DefinedName> GetDefinedNames()
    {
        ThrowIfDisposed();
        return CreateFormulaContext().DefinedNames();
    }

    /// <summary>
    /// Adds a global or sheet-scoped defined name, replacing one with the same
    /// name (ignoring case) and scope. A scope naming a missing worksheet is
    /// refused immediately, before anything is written.
    /// </summary>
    public void SetDefinedName(DefinedName definition)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(definition);
        SetDefinedNames([definition]);
    }

    /// <summary>Adds many defined names in one workbook rewrite.</summary>
    public void SetDefinedNames(IEnumerable<DefinedName> definitions)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(definitions);
        List<DefinedName> list = definitions.ToList();
        if (list.Any(definition => definition is null))
            throw new ArgumentException("Defined name definitions cannot contain null entries.", nameof(definitions));
        if (list.Count == 0)
            return;
        XlsbFormulaContext context = CreateFormulaContext();
        foreach (DefinedName definition in list)
            context.SetName(context.ResolveDefinition(definition));
        ApplyWorkbookContext(context);
    }

    /// <summary>
    /// Removes a defined name; with <paramref name="scope"/>, only the name local
    /// to that worksheet. Does nothing when no matching name is present.
    /// </summary>
    public void RemoveDefinedName(string name, string? scope = null)
    {
        ThrowIfDisposed();
        RemoveDefinedNames([(name, scope)]);
    }

    /// <summary>Removes many defined names in one workbook rewrite.</summary>
    public void RemoveDefinedNames(IEnumerable<(string Name, string? Scope)> names)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(names);
        List<(string Name, string? Scope)> list = names.ToList();
        if (list.Count == 0)
            return;
        foreach ((string name, string? scope) in list)
        {
            _ = new DefinedName(name, "0", scope);
            if (scope is not null && !_sheetNames.Contains(scope))
                throw new KeyNotFoundException($"Worksheet not found: {scope}");
        }
        XlsbFormulaContext context = CreateFormulaContext();
        bool changed = false;
        foreach ((string name, string? scope) in list)
        {
            if (context.RemoveName(name, scope))
                changed = true;
        }
        if (!changed)
            return;
        ApplyWorkbookContext(context);
    }

    private string ResolveBinSheetPath(string sheetName)
    {
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        if (!_sheetNameToPath.TryGetValue(sheetName, out string? sheetPath))
            throw new KeyNotFoundException($"XlsbUpdater: worksheet '{sheetName}' was not found.");
        return sheetPath;
    }

    private static readonly int[] AfterHyperlinkRecords =
        [0x1DD, 0x1DC, 0x1DE, 0x1DF, 0x188, 0x18A, 0x226, 0x227, 0x294, 0x82];

    /// <summary>Replaces the worksheet's merged ranges; an empty sequence clears them.</summary>
    public void SetMergedCells(string sheetName, IEnumerable<string> ranges)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(ranges);
        var rangeList = ranges.ToList();
        if (rangeList.Any(range => range is null))
            throw new ArgumentException("Merged ranges cannot contain null entries.", nameof(ranges));
        string[] refs = A1Reference.NormalizeMergeRanges(rangeList);
        string sheetPath = ResolveBinSheetPath(sheetName);
        byte[] data = _package.GetPart(sheetPath);
        byte[] block = Array.Empty<byte>();
        if (refs.Length > 0)
        {
            using var output = new MemoryStream();
            byte[] countPayload = new byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(countPayload, (uint)refs.Length);
            TableRules.WriteBrtRecord(output, 0xB1, countPayload);
            foreach (string reference in refs)
            {
                var bounds = A1Reference.ParseRangeBounds(reference);
                byte[] payload = new byte[16];
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(0, 4), (uint)bounds.FirstRow);
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(4, 4), (uint)bounds.LastRow);
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(8, 4), (uint)bounds.FirstColumn);
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(12, 4), (uint)bounds.LastColumn);
                TableRules.WriteBrtRecord(output, 0xB0, payload);
            }
            TableRules.WriteBrtRecord(output, 0xB2, Array.Empty<byte>());
            block = output.ToArray();
        }
        bool hasMerges = XlsbFormulaContext.ReadRecords(data)
            .Any(record => record.Id is 0xB0 or 0xB1 or 0xB2);
        if (block.Length == 0 && !hasMerges)
            return;
        int[] before = [0x1CD, 0x23D, 0x1EE, .. AfterHyperlinkRecords];
        byte[] updated = XlsbFormulaContext.ReplaceRecords(data, [0xB0, 0xB1, 0xB2], block, before);
        _package.SetPart(sheetPath, updated);
    }

    /// <summary>Sets or replaces the worksheet's protection.</summary>
    public void SetSheetProtection(string sheetName, SheetProtection protection)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(protection);
        string sheetPath = ResolveBinSheetPath(sheetName);
        byte[] data = _package.GetPart(sheetPath);
        byte[] record = ProtectionBinary.BuildSheetProtectionRecord(protection);
        byte[] updated = XlsbFormulaContext.ReplaceRecords(
            data,
            [(int)ProtectionBinary.SheetProtectionRecordId, 0x2A6],
            record,
            [0xA1, 0xB1, 0x1CD, 0x1EE, 0x1DC, 0x226, 0x227, 0x294, 0x82]);
        _package.SetPart(sheetPath, updated);
    }

    /// <summary>Sets or replaces the workbook's structure protection.</summary>
    public void SetWorkbookProtection(WorkbookProtection protection)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(protection);
        byte[] data = _package.GetPart("xl/workbook.bin");
        byte[] record = ProtectionBinary.BuildWorkbookProtectionRecord(protection);
        byte[] updated = XlsbFormulaContext.ReplaceRecords(
            data, [(int)ProtectionBinary.WorkbookProtectionRecordId, 0x2A5], record, [0x87, 0x8F]);
        _package.SetPart("xl/workbook.bin", updated);
    }

    /// <summary>Replaces the worksheet's data validation rules; an empty sequence clears them.</summary>
    public void SetDataValidations(string sheetName, IEnumerable<DataValidation> rules)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(rules);
        DataValidation[] ruleArray = rules.ToArray();
        if (ruleArray.Any(rule => rule is null))
            throw new ArgumentException("Data validation rules cannot contain null entries.", nameof(rules));
        string sheetPath = ResolveBinSheetPath(sheetName);
        byte[] data = _package.GetPart(sheetPath);
        int[] targets = [0x23D, 0x40, 0x23E];
        if (ruleArray.Length == 0
            && !XlsbFormulaContext.ReadRecords(data).Any(record => targets.Contains(record.Id)))
        {
            return;
        }
        byte[] originalWorkbook = _package.GetPart("xl/workbook.bin");
        XlsbFormulaContext context = CreateFormulaContext();
        byte[] block = DataValidationBinary.BuildValidationsBin(ruleArray, context);
        int[] before = [0x1EE, .. AfterHyperlinkRecords];
        var updates = new Dictionary<string, byte[]>
        {
            [sheetPath] = XlsbFormulaContext.ReplaceRecords(data, targets, block, before),
            ["xl/workbook.bin"] = context.WriteWorkbook(originalWorkbook),
        };
        ApplyParts(updates, []);
    }

    /// <summary>
    /// Sets selected cells' hyperlinks; <c>null</c> removes one, other links
    /// are kept. Only the link changes: the cell's value and style stay as
    /// they are. A link whose range starts at a given cell is replaced whole.
    /// </summary>
    public void SetHyperlinks(string sheetName, IReadOnlyDictionary<string, Hyperlink?> links)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(links);
        string sheetPath = ResolveBinSheetPath(sheetName);
        var changes = new Dictionary<string, Hyperlink?>(StringComparer.Ordinal);
        foreach (var (reference, link) in links)
        {
            if (link is not null)
            {
                XmlTextRules.CheckXmlText(link.Target, "hyperlink target");
                XmlTextRules.CheckXmlText(link.Text, "hyperlink text");
                if (link.Tooltip is not null)
                    XmlTextRules.CheckXmlText(link.Tooltip, "hyperlink tooltip");
            }
            changes[CommentParts.NormalizeReference(reference)] = link;
        }
        if (changes.Count == 0)
            return;

        byte[] data = _package.GetPart(sheetPath);
        var kept = new List<(int Row, int Column, byte[] Payload)>();
        var dropped = new HashSet<string>(StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.Ordinal);
        bool hadLinks = false;
        foreach (var record in XlsbFormulaContext.ReadRecords(data))
        {
            if (record.Id != 0x1EE)
                continue;
            hadLinks = true;
            int length = record.DataEnd - record.DataStart;
            if (length < 16)
                throw new InvalidFileException("XLSB hyperlink record is cut short");
            int firstRow = (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart, 4));
            int firstColumn = (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 8, 4));
            string relationship = length >= 20
                ? XlsbFormulaContext.ReadWideString(data, record.DataStart + 16, out _) ?? string.Empty
                : string.Empty;
            string reference = UpdaterXmlUtils.ColumnToLetters(firstColumn)
                + (firstRow + 1).ToString(CultureInfo.InvariantCulture);
            if (changes.ContainsKey(reference))
            {
                dropped.Add(relationship);
            }
            else
            {
                used.Add(relationship);
                kept.Add((firstRow, firstColumn, data[record.DataStart..record.DataEnd]));
            }
        }

        var entries = new List<(int Row, int Column, Hyperlink Link)>();
        foreach (var (reference, link) in changes)
        {
            if (link is null)
                continue;
            var bounds = A1Reference.ParseRangeBounds(reference);
            entries.Add((bounds.FirstRow, bounds.FirstColumn, link));
        }
        if (entries.Count == 0 && dropped.Count == 0)
            return;

        string relationshipsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
        bool hasRelationships = _package.Contains(relationshipsPath);
        XDocument relationships = CommentPartEditing.LoadRelationships(_package.TryGetPart(relationshipsPath));
        XElement relationshipsRoot = relationships.Root!;
        XNamespace relationshipsNs = relationshipsRoot.Name.Namespace;
        const string hyperlinkType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
        var byTarget = new Dictionary<string, string>(StringComparer.Ordinal);
        var taken = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement relationship in relationshipsRoot.Elements(relationshipsNs + "Relationship"))
        {
            string? id = relationship.Attribute("Id")?.Value;
            if (id is not null)
                taken.Add(id);
            string? target = relationship.Attribute("Target")?.Value;
            if (target is not null
                && string.Equals(relationship.Attribute("Type")?.Value, hyperlinkType, StringComparison.Ordinal)
                && string.Equals(relationship.Attribute("TargetMode")?.Value, "External", StringComparison.Ordinal)
                && id is not null)
            {
                byTarget[target] = id;
            }
        }

        bool relationshipsChanged = false;
        var block = new List<(int Row, int Column, byte[] Payload)>(kept);
        int number = 1;
        foreach ((int row, int column, Hyperlink link) in entries)
        {
            string? rid = null;
            if (!link.IsInternal)
            {
                if (!byTarget.TryGetValue(link.Target, out rid))
                {
                    do
                    {
                        rid = $"rId{number}";
                        number++;
                    }
                    while (taken.Contains(rid));
                    taken.Add(rid);
                    relationshipsRoot.Add(new XElement(relationshipsNs + "Relationship",
                        new XAttribute("Id", rid),
                        new XAttribute("Type", hyperlinkType),
                        new XAttribute("Target", link.Target),
                        new XAttribute("TargetMode", "External")));
                    byTarget[link.Target] = rid;
                    relationshipsChanged = true;
                }
                used.Add(rid);
            }
            block.Add((row, column, XlsbWriter.BuildHLinkPayload(row, column, link, rid)));
        }
        foreach (XElement relationship in relationshipsRoot.Elements(relationshipsNs + "Relationship").ToList())
        {
            string? id = relationship.Attribute("Id")?.Value;
            if (id is not null && dropped.Contains(id) && !used.Contains(id)
                && string.Equals(relationship.Attribute("Type")?.Value, hyperlinkType, StringComparison.Ordinal))
            {
                relationship.Remove();
                relationshipsChanged = true;
            }
        }
        block.Sort((left, right) => left.Row != right.Row
            ? left.Row.CompareTo(right.Row)
            : left.Column.CompareTo(right.Column));

        using var blockStream = new MemoryStream();
        foreach ((_, _, byte[] payload) in block)
            TableRules.WriteBrtRecord(blockStream, 0x1EE, payload);
        byte[] updated = XlsbFormulaContext.ReplaceRecords(
            data, hadLinks ? [0x1EE] : [], blockStream.ToArray(), AfterHyperlinkRecords);

        var updates = new Dictionary<string, byte[]> { [sheetPath] = updated };
        var removedParts = new List<string>();
        if (relationshipsChanged && !relationshipsRoot.HasElements)
        {
            if (hasRelationships)
                removedParts.Add(relationshipsPath);
        }
        else if (relationshipsChanged)
        {
            updates[relationshipsPath] = UpdaterXmlUtils.SaveXDocument(relationships);
        }
        ApplyParts(updates, removedParts);
    }

    /// <summary>The sheet's classic notes, keyed by cell reference (threaded companions excluded).</summary>
    public IReadOnlyDictionary<string, Comment> GetComments(string sheetName)
    {
        ThrowIfDisposed();
        string sheetPath = ResolveBinSheetPath(sheetName);
        _ = _package.GetPart(sheetPath);
        CommentPartsLayout layout = CommentPartEditing.FindCommentParts(
            part => _package.TryGetPart(part), sheetPath, legacyRelationshipId: null, anyVml: true);
        if (!layout.Parts.TryGetValue("comments", out CommentPartInfo? comments))
            return new Dictionary<string, Comment>();
        byte[] bytes = _package.TryGetPart(comments.Part)
            ?? throw new InvalidDataException("The comments part is missing.");
        return CommentParts.ParseXlsbComments(bytes)
            .Where(entry => !CommentParts.IsThreadedCompanionAuthor(entry.Comment.Author))
            .ToDictionary(entry => entry.Reference, entry => entry.Comment, StringComparer.Ordinal);
    }

    /// <summary>Adds or replaces notes on a sheet, keyed by cell reference; <c>null</c> removes one.</summary>
    public void SetComments(string sheetName, IReadOnlyDictionary<string, Comment?> comments)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(comments);
        string sheetPath = ResolveBinSheetPath(sheetName);
        byte[] data = _package.GetPart(sheetPath);
        var scan = ScanBinSheet(data);
        Dictionary<string, Comment?> changes = CommentParts.NormalizeCommentChanges(comments, scan.Merges);
        if (changes.Count == 0)
            return;

        var legacy = new List<string>();
        foreach (var record in XlsbFormulaContext.ReadRecords(data))
        {
            if (record.Id == 0x227)
                legacy.Add(XlsbFormulaContext.ReadWideString(data, record.DataStart, out _) ?? string.Empty);
        }
        if (legacy.Count > 1)
            throw new InvalidDataException("unsupported legacy drawing relationship");

        CommentPartsLayout layout = CommentPartEditing.FindCommentParts(
            part => _package.TryGetPart(part), sheetPath, legacy.Count > 0 ? legacy[0] : null, anyVml: false);

        HashSet<string> occupied = CommentPartEditing.ThreadedOccupiedReferences(
            part => _package.TryGetPart(part), sheetPath, layout.Relationships);
        if (changes.Any(pair => pair.Value is not null && occupied.Contains(pair.Key)))
            throw new ArgumentException("a classic note cannot replace a threaded comment");

        var currentReferences = new HashSet<string>(StringComparer.Ordinal);
        if (layout.Parts.TryGetValue("comments", out CommentPartInfo? currentInfo))
        {
            byte[] currentBytes = _package.TryGetPart(currentInfo.Part)
                ?? throw new InvalidDataException("The comments part is missing.");
            foreach (SheetComment entry in CommentParts.ParseXlsbComments(currentBytes))
                currentReferences.Add(entry.Reference);
        }
        changes = changes
            .Where(pair => pair.Value is not null || currentReferences.Contains(pair.Key))
            .ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
        if (changes.Count == 0)
            return;

        CommentPartEditing.EnsureCommentPartsNotShared(
            part => _package.TryGetPart(part),
            _sheetNameToPath.Values,
            sheetPath,
            layout,
            "comment/VML parts shared by sheets cannot be edited");
        if (legacy.Count > 0 && !layout.Parts.ContainsKey("vmlDrawing"))
            throw new InvalidDataException("unsupported legacy drawing relationship");

        var edit = new NotePartsEdit(sheetPath, layout, _package.PartNames);
        string commentsPart = edit.Ensure("comments", "xl/comments", "comment", "bin");
        string vmlPart = edit.Ensure("vmlDrawing", "xl/drawings", "commentsDrawing", "vml");

        byte[] noteData = CommentParts.BuildXlsbCommentsBinChanges(
            commentsPart, _package.TryGetPart(commentsPart), changes);
        string drawing = CommentParts.PatchVmlXml(
            _package.TryGetPart(vmlPart) is { } existingVml ? Encoding.UTF8.GetString(existingVml) : null,
            changes);
        int remaining = CommentParts.ParseXlsbComments(noteData).Count;
        bool hasShapes = CommentParts.VmlHasShapes(drawing);

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        bool typesChanged = false;
        var updates = new Dictionary<string, byte[]>
        {
            [commentsPart] = noteData,
            [vmlPart] = Encoding.UTF8.GetBytes(drawing),
        };
        var removedParts = new List<string>();

        if (remaining > 0)
        {
            typesChanged |= CommentPartEditing.AddContentTypeOverride(
                types, commentsPart, CommentPartEditing.XlsbCommentsContentType);
        }
        else
        {
            typesChanged |= edit.Drop(commentsPart, "comments", types, updates, removedParts);
        }

        if (hasShapes)
        {
            if (!CommentPartEditing.HasContentTypeOverride(types, vmlPart)
                && !CommentPartEditing.HasDefaultForExtension(types, "vml"))
            {
                typesChanged |= CommentPartEditing.AddContentTypeOverride(
                    types, vmlPart, CommentPartEditing.VmlContentType);
            }
            if (legacy.Count == 0)
            {
                byte[] legacyRecord = CommentParts.BuildXlsbLegacyDrawingRecord(
                    layout.Parts["vmlDrawing"].RelationshipId);
                data = XlsbFormulaContext.ReplaceRecords(
                    data, [0x227], legacyRecord, [0x228, 0x229, 0x27F, 0x294, 0x82]);
            }
        }
        else
        {
            typesChanged |= edit.Drop(vmlPart, "vmlDrawing", types, updates, removedParts);
            data = XlsbFormulaContext.ReplaceRecords(data, [0x227], Array.Empty<byte>(), [0x82]);
        }

        updates[sheetPath] = data;
        if (layout.Relationships.Root!.HasElements)
        {
            updates[CommentPartEditing.RelationshipsPathFor(sheetPath)] =
                UpdaterXmlUtils.SaveXDocument(layout.Relationships);
        }
        else if (_package.Contains(CommentPartEditing.RelationshipsPathFor(sheetPath)))
        {
            removedParts.Add(CommentPartEditing.RelationshipsPathFor(sheetPath));
        }
        if (typesChanged)
            updates["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types);
        ApplyParts(updates, removedParts);
    }

    /// <summary>The sheet's Excel 365 conversations, keyed by cell reference.</summary>
    public IReadOnlyDictionary<string, ThreadedComment> GetThreadedComments(string sheetName)
    {
        ThrowIfDisposed();
        string sheetPath = ResolveBinSheetPath(sheetName);
        _ = _package.GetPart(sheetPath);
        var threaded = ThreadedCommentParts.FindThreadedPart(part => _package.TryGetPart(part), sheetPath);
        if (threaded is null)
            return new Dictionary<string, ThreadedComment>();
        var peoplePart = ThreadedCommentParts.FindPersonPart(part => _package.TryGetPart(part), "xl/workbook.bin");
        IReadOnlyDictionary<string, ThreadedPerson> people = peoplePart is null
            ? new Dictionary<string, ThreadedPerson>()
            : ThreadedCommentParts.ReadPersons(
                _package.TryGetPart(peoplePart.Value.Part)
                ?? throw new InvalidDataException("The persons part is missing."));
        byte[] bytes = _package.TryGetPart(threaded.Value.Part)
            ?? throw new InvalidDataException("The threaded comments part is missing.");
        return ThreadedCommentParts.ReadThreadedComments(Encoding.UTF8.GetString(bytes), people);
    }

    /// <summary>
    /// Sets selected Excel 365 conversations; <c>null</c> removes a
    /// conversation. The parts are the same XML parts an XLSX workbook
    /// carries; the classic companion notes are the binary comments part of
    /// this format, linked from the sheet by its legacy-drawing record.
    /// </summary>
    public void SetThreadedComments(string sheetName, IReadOnlyDictionary<string, ThreadedComment?> comments)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(comments);
        string sheetPath = ResolveBinSheetPath(sheetName);
        byte[] data = _package.GetPart(sheetPath);
        var scan = ScanBinSheet(data);
        Dictionary<string, ThreadedComment?> changes =
            ThreadedCommentParts.NormalizeThreadedChanges(comments, scan.Merges);
        if (changes.Count == 0)
            return;

        var legacy = new List<string>();
        foreach (var record in XlsbFormulaContext.ReadRecords(data))
        {
            if (record.Id == 0x227)
                legacy.Add(XlsbFormulaContext.ReadWideString(data, record.DataStart, out _) ?? string.Empty);
        }
        if (legacy.Count > 1)
            throw new InvalidDataException("unsupported legacy drawing relationship");
        string? legacyRid = legacy.Count > 0 ? legacy[0] : null;

        CommentPartsLayout layout = CommentPartEditing.FindCommentParts(
            part => _package.TryGetPart(part), sheetPath, legacyRid, anyVml: false);

        Dictionary<string, Comment> existingComments = new(StringComparer.Ordinal);
        if (layout.Parts.TryGetValue("comments", out CommentPartInfo? currentInfo))
        {
            byte[] currentBytes = _package.TryGetPart(currentInfo.Part)
                ?? throw new InvalidDataException("The comments part is missing.");
            foreach (SheetComment entry in CommentParts.ParseXlsbComments(currentBytes))
                existingComments[entry.Reference] = entry.Comment;
        }
        var classicNotes = new HashSet<string>(
            existingComments.Where(pair => !CommentParts.IsThreadedCompanionAuthor(pair.Value.Author))
                .Select(pair => pair.Key),
            StringComparer.Ordinal);
        string? replaced = changes.FirstOrDefault(pair =>
            pair.Value is not null && classicNotes.Contains(pair.Key)).Key;
        if (replaced is not null)
            throw new ArgumentException($"a threaded comment cannot replace the classic note on {replaced}");

        var threaded = ThreadedCommentParts.FindThreadedPart(part => _package.TryGetPart(part), sheetPath);
        var peoplePart = ThreadedCommentParts.FindPersonPart(part => _package.TryGetPart(part), "xl/workbook.bin");
        IReadOnlyDictionary<string, ThreadedPerson> people = peoplePart is null
            ? new Dictionary<string, ThreadedPerson>()
            : ThreadedCommentParts.ReadPersons(
                _package.TryGetPart(peoplePart.Value.Part)
                ?? throw new InvalidDataException("The persons part is missing."));
        Dictionary<string, ThreadedComment> currentThreads = threaded is null
            ? []
            : ThreadedCommentParts.ReadThreadedComments(
                Encoding.UTF8.GetString(
                    _package.TryGetPart(threaded.Value.Part)
                    ?? throw new InvalidDataException("The threaded comments part is missing.")),
                people);
        var updatedThreads = new Dictionary<string, ThreadedComment>(currentThreads, StringComparer.Ordinal);
        foreach ((string reference, ThreadedComment? thread) in changes)
        {
            if (thread is null)
                updatedThreads.Remove(reference);
            else
                updatedThreads[reference] = thread;
        }

        string? updatedData = null;
        if (updatedThreads.Count > 0)
        {
            (updatedData, _) = ThreadedCommentParts.PatchThreadedCommentsXml(
                threaded is null
                    ? null
                    : Encoding.UTF8.GetString(
                        _package.TryGetPart(threaded.Value.Part)
                        ?? throw new InvalidDataException("The threaded comments part is missing.")),
                updatedThreads,
                changes.Keys.ToList(),
                people,
                sheetPath);
        }

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        bool typesChanged = false;
        var updates = new Dictionary<string, byte[]>();
        var removedParts = new List<string>();

        Dictionary<string, Comment?> companionChanges =
            ThreadedCommentParts.CompanionChanges(changes, existingComments);
        if (companionChanges.Count > 0)
        {
            if (legacyRid is not null && !layout.Parts.ContainsKey("vmlDrawing"))
                throw new InvalidDataException("unsupported legacy drawing relationship");
            CommentPartEditing.EnsureCommentPartsNotShared(
                part => _package.TryGetPart(part),
                _sheetNameToPath.Values,
                sheetPath,
                layout,
                "comment/VML parts shared by sheets cannot be edited");
            var edit = new NotePartsEdit(sheetPath, layout, _package.PartNames);
            string commentsPart = edit.Ensure("comments", "xl/comments", "comment", "bin");
            string vmlPart = edit.Ensure("vmlDrawing", "xl/drawings", "commentsDrawing", "vml");
            byte[] noteData = CommentParts.BuildXlsbCommentsBinChanges(
                commentsPart, _package.TryGetPart(commentsPart), companionChanges);
            string drawing = CommentParts.PatchVmlXml(
                _package.TryGetPart(vmlPart) is { } existingVml ? Encoding.UTF8.GetString(existingVml) : null,
                companionChanges);
            int remaining = CommentParts.ParseXlsbComments(noteData).Count;
            bool hasShapes = CommentParts.VmlHasShapes(drawing);
            if (remaining > 0)
            {
                updates[commentsPart] = noteData;
                typesChanged |= CommentPartEditing.AddContentTypeOverride(
                    types, commentsPart, CommentPartEditing.XlsbCommentsContentType);
            }
            else
            {
                typesChanged |= edit.Drop(commentsPart, "comments", types, updates, removedParts);
            }
            if (hasShapes)
            {
                updates[vmlPart] = Encoding.UTF8.GetBytes(drawing);
                if (!CommentPartEditing.HasContentTypeOverride(types, vmlPart)
                    && !CommentPartEditing.HasDefaultForExtension(types, "vml"))
                {
                    typesChanged |= CommentPartEditing.AddContentTypeOverride(
                        types, vmlPart, CommentPartEditing.VmlContentType);
                }
                if (legacyRid is null)
                {
                    byte[] legacyRecord = CommentParts.BuildXlsbLegacyDrawingRecord(
                        layout.Parts["vmlDrawing"].RelationshipId);
                    data = XlsbFormulaContext.ReplaceRecords(
                        data, [0x227], legacyRecord, [0x228, 0x229, 0x27F, 0x294, 0x82]);
                }
            }
            else
            {
                typesChanged |= edit.Drop(vmlPart, "vmlDrawing", types, updates, removedParts);
                data = XlsbFormulaContext.ReplaceRecords(data, [0x227], Array.Empty<byte>(), [0x82]);
            }
        }

        ThreadedCommentParts.WriteThreadedPart(
            sheetPath, _package.PartNames, layout.Relationships, threaded,
            updatedThreads.Count > 0, updatedData, types, updates, removedParts, ref typesChanged);
        ThreadedCommentParts.WritePeoplePart(
            part => _package.TryGetPart(part),
            _sheetNameToPath.Values.ToList(),
            sheetPath,
            _package.PartNames,
            people,
            peoplePart,
            updatedThreads,
            types,
            updates,
            removedParts,
            "xl/_rels/workbook.bin.rels",
            ref typesChanged);

        updates[sheetPath] = data;
        string relationshipsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
        if (layout.Relationships.Root!.HasElements)
        {
            updates[relationshipsPath] = UpdaterXmlUtils.SaveXDocument(layout.Relationships);
        }
        else if (_package.Contains(relationshipsPath))
        {
            removedParts.Add(relationshipsPath);
        }
        if (typesChanged)
            updates["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types);
        ApplyParts(updates, removedParts);
    }

    /// <summary>
    /// Sets sparse cell values on a worksheet, preserving untouched rows and
    /// styles. <paramref name="styles"/> maps addresses to cell XF indexes; an
    /// address only in <paramref name="styles"/> keeps its value (or becomes a
    /// styled blank). A null value clears the cell. Edits into merged ranges
    /// (other than their top-left cell) and into array/shared/data-table
    /// formula groups are refused, as in xlspy.
    /// </summary>
    public void UpdateCells(string sheetName, IReadOnlyDictionary<string, object?> cells,
        IReadOnlyDictionary<string, int>? styles = null)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentNullException.ThrowIfNull(cells);

        if (!_sheetNameToPath.TryGetValue(sheetName, out string? sheetPath))
            throw new KeyNotFoundException($"XlsbUpdater: worksheet '{sheetName}' was not found.");

        var (coords, values, targets) = UpdaterRows.NormalizeCellEdits(
            cells, styles, "duplicate cell address {ref}");
        if (targets.Count == 0)
            return;

        byte[] data = _package.GetPart(sheetPath);
        var scan = ScanBinSheet(data);

        foreach (var (reference, value) in values)
        {
            if (value is null)
                continue;
            var (col, row) = coords[reference];
            foreach (var merge in scan.Merges)
            {
                if (merge.FirstColumn <= col && col <= merge.LastColumn
                    && merge.FirstRow <= row && row <= merge.LastRow
                    && (col != merge.FirstColumn || row != merge.FirstRow))
                {
                    throw new ArgumentException("merged cells must use their top-left cell");
                }
            }
        }
        foreach (var (reference, _) in values)
        {
            var (col, row) = coords[reference];
            foreach (var group in scan.Groups)
            {
                if (group.FirstColumn <= col && col <= group.LastColumn
                    && group.FirstRow <= row && row <= group.LastRow)
                {
                    throw new ArgumentException("editing members of array/shared/data-table formulas is unsupported");
                }
            }
        }

        bool hasFormulas = values.Values.Any(value => value is Formula or DataTableFormula);
        byte[]? originalWorkbook = hasFormulas ? _package.GetPart("xl/workbook.bin") : null;
        XlsbFormulaContext? context = hasFormulas ? CreateFormulaContext() : null;

        // Encode everything before staging any change, including all formulas.
        foreach (var (reference, value) in values)
        {
            var (col, row) = coords[reference];
            _ = EncodeUpdateCell(value, col, 0, context, sheetName, row);
        }

        var (patched, removedSharedRefs) = RebuildBinRows(data, scan, targets, coords, context, sheetName);
        patched = PatchBinDimension(patched, scan, coords);

        var updates = new Dictionary<string, byte[]> { [sheetPath] = patched };
        var removed = new List<string>();
        if (context is not null)
            updates["xl/workbook.bin"] = context.WriteWorkbook(originalWorkbook!);

        string? patchedSstPath = null;
        if (removedSharedRefs > 0)
        {
            string candidatePath = _sharedStringsPath ?? "xl/sharedStrings.bin";
            if (_package.Contains(candidatePath))
            {
                updates[candidatePath] = PatchSstCount(_package.GetPart(candidatePath), removedSharedRefs);
                patchedSstPath = candidatePath;
            }
        }

        InvalidateCalculation(updates, removed);
        DropBinBinaryIndex(updates, removed, sheetPath);
        ApplyParts(updates, removed);

        if (removedSharedRefs > 0 && _sharedStrings is not null)
        {
            _sharedStrings.TotalCount = (uint)Math.Max(0, (long)_sharedStrings.TotalCount - removedSharedRefs);
            if (patchedSstPath is not null && updates.TryGetValue(patchedSstPath, out byte[]? patchedSst))
                _sharedStrings.Buffer = patchedSst;
        }
    }

    private sealed record BinSheetScan(
        int BeginStart,
        int BeginEnd,
        int EndStart,
        List<(int Start, int Row)> Rows,
        List<(int FirstRow, int LastRow, int FirstColumn, int LastColumn)> Merges,
        List<(int FirstRow, int LastRow, int FirstColumn, int LastColumn)> Groups,
        (int HeaderStart, int DataEnd, (int FirstRow, int LastRow, int FirstColumn, int LastColumn) Range)? Dimension,
        (int FirstColumn, int FirstRow, int LastColumn, int LastRow)? CellBounds);

    private static BinSheetScan ScanBinSheet(byte[] data)
    {
        int? beginStart = null;
        int beginEnd = 0;
        int? endStart = null;
        var rows = new List<(int, int)>();
        var merges = new List<(int, int, int, int)>();
        var groups = new List<(int, int, int, int)>();
        (int, int, (int, int, int, int))? dimension = null;
        (int, int, int, int)? bounds = null;
        int? currentRow = null;
        int previousColumn = -1;

        (int, int, int, int) ReadRange(int offset)
            => ((int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset, 4)),
                (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset + 4, 4)),
                (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset + 8, 4)),
                (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset + 12, 4)));

        foreach (var record in XlsbFormulaContext.ReadRecords(data))
        {
            int kind = record.Id;
            int length = record.DataEnd - record.DataStart;
            if (kind > 0x12)
            {
                if (kind == 0x91 && beginStart is null)
                {
                    beginStart = record.HeaderStart;
                    beginEnd = record.DataEnd;
                }
                else if (kind == 0x92 && endStart is null)
                {
                    endStart = record.HeaderStart;
                }
                else if (kind == 0x94 && dimension is null)
                {
                    if (length != 16)
                        throw new InvalidFileException("XLSB dimension record has the wrong size");
                    dimension = (record.HeaderStart, record.DataEnd, ReadRange(record.DataStart));
                }
                else if (kind == 0xB0 || (kind >= 0x1AA && kind <= 0x1AC))
                {
                    if (length < 16)
                        throw new InvalidFileException($"XLSB record 0x{kind:X} is cut short");
                    (kind == 0xB0 ? merges : groups).Add(ReadRange(record.DataStart));
                }
                continue;
            }
            if (beginStart is null || endStart is not null)
                continue;
            if (kind == 0)
            {
                if (length < 4)
                    throw new InvalidFileException("XLSB row record is cut short");
                currentRow = (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart, 4));
                previousColumn = -1;
                rows.Add((record.HeaderStart, currentRow.Value));
            }
            else if (currentRow is not null)
            {
                int column;
                if (kind >= 0xC)
                {
                    column = previousColumn + 1;
                }
                else
                {
                    if (length < 4)
                        throw new InvalidFileException("XLSB cell record is cut short");
                    column = (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart, 4));
                }
                previousColumn = column;
                if (column < 16384)
                {
                    bounds = bounds is null
                        ? (column, currentRow.Value, column, currentRow.Value)
                        : (Math.Min(bounds.Value.Item1, column), Math.Min(bounds.Value.Item2, currentRow.Value),
                           Math.Max(bounds.Value.Item3, column), Math.Max(bounds.Value.Item4, currentRow.Value));
                }
            }
        }
        if (beginStart is null || endStart is null)
            throw new InvalidFileException("XLSB worksheet has no complete sheet data");
        return new BinSheetScan(beginStart.Value, beginEnd, endStart.Value, rows, merges, groups, dimension, bounds);
    }

    private static byte[] PatchSstCount(byte[] sst, int removedSharedRefs)
    {
        using var output = new MemoryStream();
        Span<byte> bytes = stackalloc byte[4];
        foreach (var record in XlsbFormulaContext.ReadRecords(sst))
        {
            if (record.Id == 0x9F)
            {
                int length = record.DataEnd - record.DataStart;
                if (length < 8)
                    throw new InvalidDataException("The XLSB shared strings begin record is cut short.");
                uint count = BinaryPrimitives.ReadUInt32LittleEndian(sst.AsSpan(record.DataStart, 4));
                uint unique = BinaryPrimitives.ReadUInt32LittleEndian(sst.AsSpan(record.DataStart + 4, 4));
                using var payload = new MemoryStream();
                BinaryPrimitives.WriteUInt32LittleEndian(bytes, (uint)Math.Max(0, (long)count - removedSharedRefs));
                payload.Write(bytes);
                BinaryPrimitives.WriteUInt32LittleEndian(bytes, unique);
                payload.Write(bytes);
                TableRules.WriteBrtRecord(output, 0x9F, payload.ToArray());
            }
            else
            {
                output.Write(sst, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
        }
        return output.ToArray();
    }

    private void DropBinBinaryIndex(Dictionary<string, byte[]> updates, List<string> removed, string sheetPath)
    {
        string relsPath = XlsbFormulaContext.SheetRelsPath(sheetPath);
        byte[]? relsBytes = updates.TryGetValue(relsPath, out byte[]? pending)
            ? pending
            : _package.TryGetPart(relsPath);
        if (relsBytes is null)
            return;
        XDocument rels;
        using (var relsStream = new MemoryStream(relsBytes))
            rels = XDocument.Load(relsStream);
        XElement root = rels.Root!;
        XNamespace ns = root.Name.Namespace;
        bool indexRemoved = false;
        string? partPath = null;
        foreach (XElement element in root.Elements(ns + "Relationship").ToList())
        {
            string type = element.Attribute("Type")?.Value ?? string.Empty;
            if (!type.EndsWith("/xlBinaryIndex", StringComparison.Ordinal))
                continue;
            string? target = element.Attribute("Target")?.Value;
            if (target is not null)
                partPath = XlsbFormulaContext.ResolveSheetTarget(sheetPath, target);
            element.Remove();
            indexRemoved = true;
        }
        if (!indexRemoved)
            return;

        updates[relsPath] = Encoding.UTF8.GetBytes(rels.ToString());
        if (partPath is not null)
        {
            if (!removed.Contains(partPath))
                removed.Add(partPath);
            const string contentTypesPath = "[Content_Types].xml";
            byte[]? contentTypes = updates.TryGetValue(contentTypesPath, out byte[]? pendingTypes)
                ? pendingTypes
                : _package.TryGetPart(contentTypesPath);
            if (contentTypes is not null)
            {
                using var typesStream = new MemoryStream(contentTypes);
                XDocument types = XDocument.Load(typesStream);
                XElement? typesRoot = types.Root;
                if (typesRoot is not null)
                {
                    XNamespace typesNs = typesRoot.Name.Namespace;
                    var overrides = typesRoot.Elements(typesNs + "Override")
                        .Where(element => string.Equals(
                            element.Attribute("PartName")?.Value, "/" + partPath, StringComparison.Ordinal))
                        .ToList();
                    if (overrides.Count > 0)
                    {
                        foreach (XElement element in overrides)
                            element.Remove();
                        updates[contentTypesPath] = Encoding.UTF8.GetBytes(types.ToString());
                    }
                }
            }
        }
    }

    private (byte[] Patched, int RemovedSharedRefs) RebuildBinRows(
        byte[] data,
        BinSheetScan scan,
        Dictionary<string, UpdaterRows.CellEdit> targets,
        Dictionary<string, (int Column, int Row)> coords,
        XlsbFormulaContext? context,
        string sheetName)
    {
        var byRow = new Dictionary<int, SortedDictionary<int, UpdaterRows.CellEdit>>();
        foreach (var (reference, edit) in targets)
        {
            var (col, row) = coords[reference];
            if (!byRow.TryGetValue(row, out var edits))
            {
                edits = new SortedDictionary<int, UpdaterRows.CellEdit>();
                byRow[row] = edits;
            }
            edits[col] = edit;
        }

        using var output = new MemoryStream();
        output.Write(data, 0, scan.BeginEnd);
        int cursor = scan.BeginEnd;
        int removedSharedRefs = 0;
        var pendingRows = byRow.Keys.OrderBy(row => row).ToList();
        int nextPending = 0;
        for (int i = 0; i < scan.Rows.Count; i++)
        {
            var (rowStart, row) = scan.Rows[i];
            int rowEnd = i + 1 < scan.Rows.Count ? scan.Rows[i + 1].Start : scan.EndStart;
            output.Write(data, cursor, rowStart - cursor);
            while (nextPending < pendingRows.Count && pendingRows[nextPending] < row)
            {
                int newRow = pendingRows[nextPending++];
                if (!byRow.TryGetValue(newRow, out var newEdits))
                    continue;
                byte[] newRowBytes = NewBinRowBytes(newRow, newEdits, context, sheetName);
                output.Write(newRowBytes, 0, newRowBytes.Length);
                byRow.Remove(newRow);
            }
            if (byRow.TryGetValue(row, out var edits))
            {
                var (edited, count) = PatchBinRow(
                    data.AsSpan(rowStart, rowEnd - rowStart).ToArray(), edits, context, sheetName, row);
                output.Write(edited, 0, edited.Length);
                removedSharedRefs += count;
                byRow.Remove(row);
            }
            else
            {
                output.Write(data, rowStart, rowEnd - rowStart);
            }
            cursor = rowEnd;
        }
        output.Write(data, cursor, scan.EndStart - cursor);
        foreach (int row in byRow.Keys.OrderBy(row => row).ToList())
        {
            byte[] newRowBytes = NewBinRowBytes(row, byRow[row], context, sheetName);
            output.Write(newRowBytes, 0, newRowBytes.Length);
        }
        output.Write(data, scan.EndStart, data.Length - scan.EndStart);
        return (output.ToArray(), removedSharedRefs);
    }

    private byte[] NewBinRowBytes(
        int row, SortedDictionary<int, UpdaterRows.CellEdit> edits,
        XlsbFormulaContext? context, string sheetName)
    {
        var payload = new byte[25];
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(0, 4), (uint)row);
        payload[8] = 0x2C;
        payload[9] = 0x01;
        payload[13] = 0x01;
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(17, 4), (uint)edits.Keys.Min());
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(21, 4), (uint)edits.Keys.Max());
        using var output = new MemoryStream();
        TableRules.WriteBrtRecord(output, 0x0000, payload);
        foreach (var (column, edit) in edits)
        {
            byte[] cell = EncodeEntry(edit, column, 0, context, sheetName, row);
            output.Write(cell, 0, cell.Length);
        }
        return output.ToArray();
    }

    private (byte[] RowBytes, int RemovedSharedRefs) PatchBinRow(
        byte[] rowData,
        SortedDictionary<int, UpdaterRows.CellEdit> edits,
        XlsbFormulaContext? context,
        string sheetName,
        int row)
    {
        var pending = new SortedDictionary<int, UpdaterRows.CellEdit>(edits);
        using var output = new MemoryStream();
        int removedShared = 0;
        int previousColumn = -1;
        int lastColumn = pending.Keys.Max();
        byte[]? rowHeader = null;
        foreach (var record in XlsbFormulaContext.ReadRecords(rowData))
        {
            int kind = record.Id;
            byte[] payload = rowData.AsSpan(record.DataStart, record.DataEnd - record.DataStart).ToArray();
            if (kind == 0)
            {
                rowHeader = payload;
                continue;
            }
            if (kind is >= 1 and <= 0x12)
            {
                int column;
                int fullKind;
                byte[] fullPayload;
                if (kind >= 0xC)
                {
                    column = previousColumn + 1;
                    fullKind = kind - 0xB;
                    fullPayload = BitConverter.GetBytes((uint)column).Concat(payload).ToArray();
                }
                else
                {
                    column = (int)BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(0, 4));
                    fullKind = kind;
                    fullPayload = payload;
                }
                previousColumn = column;
                lastColumn = Math.Max(lastColumn, column);

                foreach (int newColumn in pending.Keys.Where(candidate => candidate < column).ToList())
                {
                    byte[] cell = EncodeEntry(pending[newColumn], newColumn, 0, context, sheetName, row);
                    output.Write(cell, 0, cell.Length);
                    pending.Remove(newColumn);
                }

                if (pending.TryGetValue(column, out UpdaterRows.CellEdit edit))
                {
                    pending.Remove(column);
                    uint current = BinaryPrimitives.ReadUInt32LittleEndian(fullPayload.AsSpan(4, 4));
                    if (edit.Keep)
                    {
                        byte[] newPayload = fullPayload.ToArray();
                        BinaryPrimitives.WriteUInt32LittleEndian(
                            newPayload.AsSpan(4, 4), (current & 0xFF000000u) | (uint)edit.Style!.Value);
                        TableRules.WriteBrtRecord(output, (uint)fullKind, newPayload);
                    }
                    else
                    {
                        int style = edit.Style is null
                            ? (int)current
                            : (int)((current & 0xFF000000u) | (uint)edit.Style.Value);
                        byte[] cell = EncodeUpdateCell(edit.Value, column, style, context, sheetName, row);
                        output.Write(cell, 0, cell.Length);
                        if (fullKind == 7)
                            removedShared++;
                    }
                }
                else if (kind >= 0xC)
                {
                    TableRules.WriteBrtRecord(output, (uint)fullKind, fullPayload);
                }
                else
                {
                    output.Write(rowData, record.HeaderStart, record.DataEnd - record.HeaderStart);
                }
            }
            else
            {
                output.Write(rowData, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
        }

        foreach (var (column, edit) in pending)
        {
            byte[] cell = EncodeEntry(edit, column, 0, context, sheetName, row);
            output.Write(cell, 0, cell.Length);
        }

        if (rowHeader is null)
            throw new InvalidDataException("row header was not found");
        if (rowHeader.Length >= 25)
        {
            int firstColumn = (int)BinaryPrimitives.ReadUInt32LittleEndian(rowHeader.AsSpan(17, 4));
            BinaryPrimitives.WriteUInt32LittleEndian(
                rowHeader.AsSpan(17, 4), (uint)Math.Min(firstColumn, edits.Keys.Min()));
            BinaryPrimitives.WriteUInt32LittleEndian(rowHeader.AsSpan(21, 4), (uint)lastColumn);
        }

        using var result = new MemoryStream();
        TableRules.WriteBrtRecord(result, 0x0000, rowHeader);
        result.Write(output.ToArray());
        return (result.ToArray(), removedShared);
    }

    private byte[] EncodeEntry(
        UpdaterRows.CellEdit edit, int column, int currentStyle,
        XlsbFormulaContext? context, string sheetName, int row)
    {
        int style = edit.Style ?? currentStyle;
        return EncodeUpdateCell(edit.Keep ? null : edit.Value, column, style, context, sheetName, row);
    }

    private byte[] EncodeUpdateCell(
        object? value, int column, int style, XlsbFormulaContext? context, string sheetName, int row)
    {
        using var output = new MemoryStream();
        Span<byte> header = stackalloc byte[8];
        BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(0, 4), (uint)column);
        BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(4, 4), (uint)style);
        if (value is null)
        {
            TableRules.WriteBrtRecord(output, 0x0001, header.ToArray());
            return output.ToArray();
        }
        if (value is ArrayFormula arrayFormula)
        {
            return EncodeArrayFormulaCell(arrayFormula, column, style, context, sheetName, row);
        }
        if (value is DataTableFormula)
        {
            throw new UnsupportedFeatureException(
                "an XLSB workbook cannot store a data-table formula; write it to XLSX");
        }
        if (value is Formula formula)
        {
            if (formula.ArrayRef is not null)
                throw new ArgumentException("update_cells supports scalar formulas only");
            if (formula.SpillRef is not null)
                throw new UnsupportedFeatureException("update_cells cannot write dynamic-array formulas");
            string normalized = FormulaTextEncoder.Encode(formula.Text);
            byte[] parsed = XlsbFormulaCompiler.Compile(
                normalized, context!, sheet: sheetName, originColumn: column, originRow: row);
            WriteFormulaRecord(output, column, style, formula.Value, parsed);
            return output.ToArray();
        }
        if (value is bool boolean)
        {
            using var payload = new MemoryStream();
            payload.Write(header);
            payload.WriteByte(boolean ? (byte)1 : (byte)0);
            TableRules.WriteBrtRecord(output, 0x0004, payload.ToArray());
            return output.ToArray();
        }
        double? serial = value switch
        {
            DateTime dateTime => ToExcelDateSerial(dateTime),
            DateTimeOffset dateTimeOffset => ToExcelDateSerial(dateTimeOffset.DateTime),
            DateOnly dateOnly => ToExcelDateSerial(dateOnly.ToDateTime(TimeOnly.MinValue)),
            _ => null,
        };
        if (serial is { } dateSerial)
        {
            using var payload = new MemoryStream();
            payload.Write(header);
            Span<byte> numberBytes = stackalloc byte[8];
            BinaryPrimitives.WriteDoubleLittleEndian(numberBytes, dateSerial);
            payload.Write(numberBytes);
            TableRules.WriteBrtRecord(output, 0x0005, payload.ToArray());
            return output.ToArray();
        }
        if (value is sbyte or byte or short or ushort or int or uint or long or ulong
            or float or double or decimal)
        {
            double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            if (!double.IsFinite(number))
                throw new ArgumentException("numeric cell values must be finite");
            using var payload = new MemoryStream();
            payload.Write(header);
            Span<byte> numberBytes = stackalloc byte[8];
            BinaryPrimitives.WriteDoubleLittleEndian(numberBytes, number);
            payload.Write(numberBytes);
            TableRules.WriteBrtRecord(output, 0x0005, payload.ToArray());
            return output.ToArray();
        }
        if (value is string text)
        {
            if (text.Length > 32767)
            {
                throw new ArgumentException(
                    $"cell text exceeds Excel's 32767-character limit ({text.Length} UTF-16 code units)");
            }
            using var payload = new MemoryStream();
            payload.Write(header);
            byte[] wide = XlsbFormulaContext.WideString(text);
            payload.Write(wide, 0, wide.Length);
            TableRules.WriteBrtRecord(output, 0x0006, payload.ToArray());
            return output.ToArray();
        }
        throw new ArgumentException($"unsupported cell value {value.GetType().Name}");
    }

    private byte[] EncodeArrayFormulaCell(
        ArrayFormula arrayFormula, int column, int style,
        XlsbFormulaContext? context, string sheetName, int row)
    {
        var bounds = A1Reference.ParseRangeBounds(arrayFormula.Ref);
        if (bounds.FirstColumn != column || bounds.FirstRow != row)
            throw new ArgumentException("array formula must be written in its top-left cell");
        string normalized = FormulaTextEncoder.Encode(arrayFormula.Text);
        byte[] group = XlsbFormulaCompiler.Compile(
            normalized, context!, sheet: sheetName,
            originColumn: bounds.FirstColumn, originRow: bounds.FirstRow);
        using var output = new MemoryStream();
        byte[] anchorTokens = new byte[5];
        anchorTokens[0] = 0x01;
        BinaryPrimitives.WriteUInt32LittleEndian(anchorTokens.AsSpan(1, 4), (uint)row);
        byte[] anchorExtra = new byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(anchorExtra, (uint)column);
        WriteFormulaRecord(output, column, style, arrayFormula.Value,
            XlsbFormulaContext.ParsedFormula(anchorTokens, anchorExtra));
        using var groupPayload = new MemoryStream();
        Span<byte> groupHeader = stackalloc byte[16];
        BinaryPrimitives.WriteUInt32LittleEndian(groupHeader.Slice(0, 4), (uint)bounds.FirstRow);
        BinaryPrimitives.WriteUInt32LittleEndian(groupHeader.Slice(4, 4), (uint)bounds.LastRow);
        BinaryPrimitives.WriteUInt32LittleEndian(groupHeader.Slice(8, 4), (uint)bounds.FirstColumn);
        BinaryPrimitives.WriteUInt32LittleEndian(groupHeader.Slice(12, 4), (uint)bounds.LastColumn);
        groupPayload.Write(groupHeader);
        groupPayload.WriteByte(0x01);
        groupPayload.Write(group, 0, group.Length);
        TableRules.WriteBrtRecord(output, 0x1AA, groupPayload.ToArray());
        return output.ToArray();
    }

    private static byte[] PatchBinDimension(
        byte[] patched, BinSheetScan scan,
        Dictionary<string, (int Column, int Row)> coords)
    {
        int minColumn = int.MaxValue;
        int minRow = int.MaxValue;
        int maxColumn = int.MinValue;
        int maxRow = int.MinValue;
        void Include(int col, int row)
        {
            minColumn = Math.Min(minColumn, col);
            maxColumn = Math.Max(maxColumn, col);
            minRow = Math.Min(minRow, row);
            maxRow = Math.Max(maxRow, row);
        }
        foreach (var (col, row) in coords.Values)
            Include(col, row);
        if (scan.CellBounds is { } bounds)
        {
            Include(bounds.FirstColumn, bounds.FirstRow);
            Include(bounds.LastColumn, bounds.LastRow);
        }
        if (scan.Dimension is { } dimension && dimension.Range != (0, 0, 0, 0))
        {
            Include(dimension.Range.FirstColumn, dimension.Range.FirstRow);
            Include(dimension.Range.LastColumn, dimension.Range.LastRow);
        }

        using var payload = new MemoryStream();
        Span<byte> word = stackalloc byte[4];
        foreach (uint value in new[] { (uint)minRow, (uint)maxRow, (uint)minColumn, (uint)maxColumn })
        {
            BinaryPrimitives.WriteUInt32LittleEndian(word, value);
            payload.Write(word);
        }
        byte[] record = RecordBytesForDimension(payload.ToArray());
        if (scan.Dimension is { } existing && existing.HeaderStart <= scan.BeginStart)
        {
            using var output = new MemoryStream();
            output.Write(patched, 0, existing.HeaderStart);
            output.Write(record, 0, record.Length);
            output.Write(patched, existing.DataEnd, patched.Length - existing.DataEnd);
            return output.ToArray();
        }
        return XlsbFormulaContext.ReplaceRecords(patched, new[] { 0x94 }, record, new[] { 0x85, 0x91 });
    }

    private static byte[] RecordBytesForDimension(byte[] payload)
    {
        using var stream = new MemoryStream();
        TableRules.WriteBrtRecord(stream, 0x94, payload);
        return stream.ToArray();
    }

    private XlsbFormulaContext CreateFormulaContext()
    {
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        return XlsbFormulaContext.FromWorkbook(
            workbook,
            () => _sheetNames.ToArray(),
            BuildTableCatalog,
            partName => _package.TryGetPart(partName));
    }

    private void ApplyWorkbookContext(XlsbFormulaContext context)
    {
        byte[] original = _package.GetPart("xl/workbook.bin");
        var updates = new Dictionary<string, byte[]>
        {
            ["xl/workbook.bin"] = context.WriteWorkbook(original),
        };
        var removed = new List<string>();
        InvalidateCalculation(updates, removed);
        ApplyParts(updates, removed);
    }

    // Asks Excel to recalculate on load and drops the calculation chain
    // (its entries would name cells whose formulas may have changed).
    private void InvalidateCalculation(Dictionary<string, byte[]> updates, List<string> removed)
    {
        byte[] workbook = updates.TryGetValue("xl/workbook.bin", out byte[]? pending)
            ? pending
            : _package.GetPart("xl/workbook.bin");
        updates["xl/workbook.bin"] = XlsbFormulaContext.PatchRecalculation(workbook);

        const string relsPath = "xl/_rels/workbook.bin.rels";
        byte[]? relsBytes = updates.TryGetValue(relsPath, out byte[]? pendingRels)
            ? pendingRels
            : _package.TryGetPart(relsPath);
        if (relsBytes is null)
            return;
        XDocument rels;
        using (var relsStream = new MemoryStream(relsBytes))
            rels = XDocument.Load(relsStream);
        XElement root = rels.Root ?? throw new InvalidDataException("The workbook relationships part has no root element.");
        XNamespace ns = root.Name.Namespace;
        var calcChainRels = root.Elements(ns + "Relationship")
            .Where(element => (element.Attribute("Type")?.Value ?? string.Empty)
                .EndsWith("/calcChain", StringComparison.Ordinal))
            .ToList();
        if (calcChainRels.Count == 0)
            return;

        string? partPath = null;
        foreach (XElement element in calcChainRels)
        {
            string? target = element.Attribute("Target")?.Value;
            if (target is not null)
                partPath = ResolveWorkbookTarget(target);
            element.Remove();
        }
        updates[relsPath] = Encoding.UTF8.GetBytes(rels.ToString());

        if (partPath is not null)
        {
            if (!removed.Contains(partPath))
                removed.Add(partPath);
            const string contentTypesPath = "[Content_Types].xml";
            byte[]? contentTypes = updates.TryGetValue(contentTypesPath, out byte[]? pendingTypes)
                ? pendingTypes
                : _package.TryGetPart(contentTypesPath);
            if (contentTypes is not null)
            {
                using var typesStream = new MemoryStream(contentTypes);
                XDocument types = XDocument.Load(typesStream);
                XElement? typesRoot = types.Root;
                if (typesRoot is not null)
                {
                    XNamespace typesNs = typesRoot.Name.Namespace;
                    var overrides = typesRoot.Elements(typesNs + "Override")
                        .Where(element => string.Equals(
                            element.Attribute("PartName")?.Value, "/" + partPath, StringComparison.Ordinal))
                        .ToList();
                    if (overrides.Count > 0)
                    {
                        foreach (XElement element in overrides)
                            element.Remove();
                        updates[contentTypesPath] = Encoding.UTF8.GetBytes(types.ToString());
                    }
                }
            }
        }
    }

    private void RemoveCalcChainIfPresent()
    {
        var updates = new Dictionary<string, byte[]>();
        var removed = new List<string>();
        InvalidateCalculation(updates, removed);
        ApplyParts(updates, removed);
    }

    private void ApplyParts(Dictionary<string, byte[]> updates, List<string> removed)
    {
        foreach (var (path, data) in updates)
            _package.SetPart(path, data);
        foreach (string path in removed)
        {
            if (_package.Contains(path))
                _package.RemovePart(path);
        }
    }

    private static string ResolveWorkbookTarget(string target)
    {
        string joined = target.StartsWith('/') ? target[1..] : "xl/" + target;
        return NormalizeZipPath(joined);
    }

    private static string NormalizeZipPath(string path)
    {
        var segments = new List<string>();
        foreach (string segment in path.Replace('\\', '/').Split('/'))
        {
            if (segment is "" or ".")
                continue;
            if (segment == "..")
            {
                if (segments.Count > 0)
                    segments.RemoveAt(segments.Count - 1);
                continue;
            }
            segments.Add(segment);
        }
        return string.Join("/", segments);
    }

    private IReadOnlyList<XlsbTableInfo> BuildTableCatalog()
        => XlsbFormulaContext.BuildTableCatalog(_package.TryGetPart, _package.PartNames, _sheetNameToPath);

    /// <summary>
    /// Replaces worksheet data read from an IDataReader. Larger inputs may be staged in the system
    /// temporary directory to reduce peak managed-memory use.
    /// </summary>
    public void ReplaceSheetData(string sheetName, IDataReader reader, ReplaceSheetDataOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(reader);
        ReplaceSheetDataFromReaderCore(sheetName, reader, options);
    }

    /// <summary>
    /// Replaces worksheet data read from a DataTable. Larger inputs may be staged in the system
    /// temporary directory to reduce peak managed-memory use.
    /// </summary>
    public void ReplaceSheetData(string sheetName, DataTable table, ReplaceSheetDataOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(table);
        if (table.Rows.Count <= ReaderInMemoryRowLimit)
        {
            ReplaceSheetDataCore(sheetName, UpdaterRows.FromDataTable(table, options), options);
            return;
        }
        using var reader = table.CreateDataReader();
        ReplaceSheetData(sheetName, reader, options);
    }

    /// <summary>Replaces worksheet data supplied as a jagged array.</summary>
    public void ReplaceSheetData(string sheetName, object?[][] rows, ReplaceSheetDataOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(rows);
        ReplaceSheetDataCore(sheetName, UpdaterRows.FromArray(rows, options), options);
    }

    /// <summary>Replaces worksheet data supplied as a list of rows.</summary>
    public void ReplaceSheetData(string sheetName, IReadOnlyList<object?[]> rows, ReplaceSheetDataOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(rows);
        ReplaceSheetDataCore(sheetName, UpdaterRows.FromList(rows, options), options);
    }

    /// <summary>
    /// Replaces worksheet data streamed from an enumerable of rows (one pass;
    /// larger inputs are staged like the IDataReader path). The field count
    /// is the header count when <see cref="ReplaceSheetDataOptions.Headers"/>
    /// is supplied, otherwise the first row's length; shorter rows are padded
    /// with nulls and longer rows truncated.
    /// </summary>
    public void ReplaceSheetData(string sheetName, IEnumerable<object?[]> rows, ReplaceSheetDataOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(rows);
        using var reader = new EnumerableRowsReader(rows, options?.Headers?.Count);
        ReplaceSheetData(sheetName, reader, options);
    }

    /// <summary>Saves the updated workbook, overwriting the source by default.</summary>
    public void Save(string? outputPath = null)
    {
        ThrowIfDisposed();
        if (outputPath is not null)
            UpdaterPackage.EnsureExtension(Path.GetFullPath(outputPath), ".xlsb", nameof(XlsbUpdater));
        _package.Save(outputPath);
    }

    /// <summary>Returns the updated workbook as a complete ZIP package.</summary>
    public byte[] ToArray()
    {
        ThrowIfDisposed();
        return _package.ToArray();
    }

    /// <inheritdoc />
    public void Dispose()
    {
        if (_disposed)
            return;
        _disposed = true;
        _package.Dispose();
    }

    private void ReplaceSheetDataCore(string sheetName, UpdaterRows data, ReplaceSheetDataOptions? options)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);

        if (!_sheetNameToPath.TryGetValue(sheetName, out string? sheetPath))
            throw new KeyNotFoundException($"XlsbUpdater: worksheet '{sheetName}' was not found.");

        byte[] originalSheet = _package.GetPart(sheetPath);
        EnsureSharedStringsLoaded();
        SharedStringsCheckpoint checkpoint = CaptureSharedStringsCheckpoint();
        try
        {
            if (_sharedStrings is not null)
                _sharedStrings.TotalCount = (uint)Math.Max(0, (long)_sharedStrings.TotalCount - CountSharedStringReferences(originalSheet));

            Dictionary<int, int> dataStyles = [];
            Dictionary<int, int> headerStyles = [];
            int? dateStyle = null;
            if (options?.StyleFallback != ReplaceSheetDataStyleFallback.General)
            {
                (dataStyles, headerStyles) = CollectExistingStyles(originalSheet);
                dateStyle = FindDateStyleIndex();
            }

            BeginReplaceFormulas(sheetName);
            byte[] replacementRows = BuildRows(data, dataStyles, headerStyles, dateStyle);
            RowRegion region = FindRowsRegion(originalSheet);
            int delta = replacementRows.Length - (region.RowsEnd - region.RowsStart);
            var updatedSheet = new byte[originalSheet.Length + delta];

            Buffer.BlockCopy(originalSheet, 0, updatedSheet, 0, region.RowsStart);
            Buffer.BlockCopy(replacementRows, 0, updatedSheet, region.RowsStart, replacementRows.Length);
            Buffer.BlockCopy(originalSheet, region.RowsEnd, updatedSheet, region.RowsStart + replacementRows.Length,
                originalSheet.Length - region.RowsEnd);

            int totalRows = data.TotalRowCount;
            int lastRow = totalRows == 0 ? 0 : totalRows - 1;
            int lastColumn = Math.Max(0, data.LastColumnIndex);
            if (_arrayRanges.Count > 0)
            {
                lastRow = Math.Max(lastRow, _arrayRanges.Max(range => range.LastRow));
                lastColumn = Math.Max(lastColumn, _arrayRanges.Max(range => range.LastColumn));
            }
            foreach (int originalOffset in region.AutoFilterPayloadOffsets)
            {
                int offset = originalOffset >= region.RowsEnd ? originalOffset + delta : originalOffset;
                if (offset < 0 || offset > updatedSheet.Length - 16)
                    continue;
                Biff12UpdaterUtils.WriteInt32(updatedSheet, offset + 4, lastRow);
                Biff12UpdaterUtils.WriteInt32(updatedSheet, offset + 12, lastColumn);
            }

            PatchDimension(updatedSheet, lastRow, lastColumn);

            byte[]? newWorkbook = null;
            if (_wroteFormula)
            {
                newWorkbook = XlsbFormulaContext.PatchRecalculation(
                    _replaceContext!.WriteWorkbook(_package.GetPart("xl/workbook.bin")));
            }
            _package.SetPart(sheetPath, updatedSheet);
            if (newWorkbook is not null)
            {
                _package.SetPart("xl/workbook.bin", newWorkbook);
                RemoveCalcChainIfPresent();
            }

            CommitSharedStrings();
            PatchPivotCaches(sheetName, lastRow, lastColumn);
        }
        catch
        {
            RestoreSharedStringsCheckpoint(checkpoint);
            throw;
        }
        finally
        {
            EndReplaceFormulas();
        }
    }

    private void BeginReplaceFormulas(string sheetName)
    {
        _replaceContext = CreateFormulaContext();
        _replaceSheetName = sheetName;
        _arrayRanges.Clear();
        _followerColumnsThisRow.Clear();
        _wroteFormula = false;
    }

    private void EndReplaceFormulas()
    {
        _replaceContext = null;
        _replaceSheetName = string.Empty;
        _arrayRanges.Clear();
        _followerColumnsThisRow.Clear();
        _wroteFormula = false;
    }

    private void ReplaceSheetDataFromReaderCore(string sheetName, IDataReader reader, ReplaceSheetDataOptions? options)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        UpdaterRows.ValidateHeaders(options?.Headers);

        if (!_sheetNameToPath.TryGetValue(sheetName, out string? sheetPath))
            throw new KeyNotFoundException($"XlsbUpdater: worksheet '{sheetName}' was not found.");

        List<object?[]> initialRows = UpdaterRows.ReadReaderPrefix(reader, ReaderInMemoryRowLimit, out bool hasMore);
        if (!hasMore)
        {
            ReplaceSheetDataCore(sheetName, UpdaterRows.FromRows(initialRows, options), options);
            return;
        }

        ReplaceSheetDataFromLargeReaderCore(sheetName, sheetPath, reader, initialRows, options);
    }

    private void ReplaceSheetDataFromLargeReaderCore(
        string sheetName,
        string sheetPath,
        IDataReader reader,
        IReadOnlyList<object?[]> initialRows,
        ReplaceSheetDataOptions? options)
    {
        byte[] originalSheet = _package.GetPart(sheetPath);
        EnsureSharedStringsLoaded();
        SharedStringsCheckpoint checkpoint = CaptureSharedStringsCheckpoint();
        string rowsPath = CreateTemporaryPath(".sheet-rows");
        string? updatedSheetPath = CreateTemporaryPath(".worksheet-bin");
        bool worksheetStaged = false;
        StreamedSheetData data = default;
        try
        {
            if (_sharedStrings is not null)
            {
                _sharedStrings.TotalCount = (uint)Math.Max(
                    0,
                    (long)_sharedStrings.TotalCount - CountSharedStringReferences(originalSheet));
            }

            Dictionary<int, int> dataStyles = [];
            Dictionary<int, int> headerStyles = [];
            int? dateStyle = null;
            if (options?.StyleFallback != ReplaceSheetDataStyleFallback.General)
            {
                (dataStyles, headerStyles) = CollectExistingStyles(originalSheet);
                dateStyle = FindDateStyleIndex();
            }

            BeginReplaceFormulas(sheetName);
            data = WriteRowsFile(reader, initialRows, options?.Headers, dataStyles, headerStyles, dateStyle, rowsPath);
            RowRegion region = FindRowsRegion(originalSheet);
            PatchDimension(originalSheet, data.TotalRowCount == 0 ? 0 : data.TotalRowCount - 1,
                Math.Max(0, data.LastColumnIndex));
            WriteUpdatedSheetFile(originalSheet, region, rowsPath, updatedSheetPath);
            PatchAutoFilterRanges(updatedSheetPath, region, new FileInfo(rowsPath).Length,
                region.RowsEnd - region.RowsStart, data.TotalRowCount == 0 ? 0 : data.TotalRowCount - 1,
                Math.Max(0, data.LastColumnIndex));

            byte[]? newWorkbook = null;
            if (_wroteFormula)
            {
                newWorkbook = XlsbFormulaContext.PatchRecalculation(
                    _replaceContext!.WriteWorkbook(_package.GetPart("xl/workbook.bin")));
            }

            _package.SetPartFromFile(sheetPath, updatedSheetPath);
            worksheetStaged = true;
            updatedSheetPath = null;
            if (newWorkbook is not null)
            {
                _package.SetPart("xl/workbook.bin", newWorkbook);
                RemoveCalcChainIfPresent();
            }
        }
        catch
        {
            if (!worksheetStaged)
                RestoreSharedStringsCheckpoint(checkpoint);
            throw;
        }
        finally
        {
            DeleteTemporaryFile(rowsPath);
            if (updatedSheetPath is not null)
                DeleteTemporaryFile(updatedSheetPath);
            EndReplaceFormulas();
        }

        int lastRow = data.TotalRowCount == 0 ? 0 : data.TotalRowCount - 1;
        int lastColumn = Math.Max(0, data.LastColumnIndex);
        CommitSharedStrings();
        PatchPivotCaches(sheetName, lastRow, lastColumn);
    }

    private readonly record struct StreamedSheetData(int DataRowCount, int TotalRowCount, int LastColumnIndex);

    private StreamedSheetData WriteRowsFile(
        IDataReader reader,
        IReadOnlyList<object?[]> initialRows,
        IReadOnlyList<string>? headers,
        IReadOnlyDictionary<int, int> dataStyles,
        IReadOnlyDictionary<int, int> headerStyles,
        int? dateStyle,
        string path)
    {
        using var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None,
            bufferSize: 1024 * 1024, FileOptions.SequentialScan);

        int rowNumber = 0;
        int dataRowCount = 0;
        int totalRowCount = 0;
        int lastColumnIndex = (headers?.Count ?? 0) - 1;
        int pendingEmptyRows = 0;
        if (headers is not null)
        {
            object?[] headerValues = new object?[headers.Count];
            for (int column = 0; column < headers.Count; column++)
                headerValues[column] = headers[column];
            WriteRow(output, rowNumber++, headerValues, Math.Max(0, headers.Count - 1), headerStyles,
                dateStyle: null, isHeader: true);
            totalRowCount++;
        }

        int fieldCount = reader.FieldCount;
        void WriteDataRow(object?[] rowValues)
        {
            if (UpdaterRows.IsEmptyRow(rowValues))
            {
                pendingEmptyRows++;
                return;
            }

            while (pendingEmptyRows > 0)
            {
                WriteRow(output, rowNumber++, Array.Empty<object?>(), Math.Max(0, fieldCount - 1),
                    dataStyles, dateStyle, isHeader: false);
                pendingEmptyRows--;
                dataRowCount++;
                totalRowCount++;
                lastColumnIndex = Math.Max(lastColumnIndex, fieldCount - 1);
            }

            WriteRow(output, rowNumber++, rowValues, Math.Max(0, fieldCount - 1), dataStyles, dateStyle, isHeader: false);
            dataRowCount++;
            totalRowCount++;
            lastColumnIndex = Math.Max(lastColumnIndex, fieldCount - 1);
        }

        foreach (object?[] rowValues in initialRows)
            WriteDataRow(rowValues);

        var row = new object?[fieldCount];
        while (reader.Read())
        {
            for (int column = 0; column < fieldCount; column++)
            {
                object value = reader.GetValue(column);
                row[column] = value == DBNull.Value ? null : value;
            }
            WriteDataRow(row);
        }

        if (_arrayRanges.Count > 0)
        {
            int finalRow = _arrayRanges.Max(range => range.LastRow);
            for (int extraRow = rowNumber; extraRow <= finalRow; extraRow++)
            {
                WriteRow(output, extraRow, Array.Empty<object?>(), Math.Max(0, fieldCount - 1),
                    dataStyles, dateStyle, isHeader: false);
                totalRowCount = Math.Max(totalRowCount, extraRow + 1);
            }
            lastColumnIndex = Math.Max(lastColumnIndex, _arrayRanges.Max(range => range.LastColumn));
        }

        return new StreamedSheetData(dataRowCount, totalRowCount, lastColumnIndex);
    }

    private static void WriteUpdatedSheetFile(byte[] originalSheet, RowRegion region, string rowsPath, string outputPath)
    {
        using var output = new FileStream(outputPath, FileMode.CreateNew, FileAccess.Write, FileShare.None,
            bufferSize: 1024 * 1024, FileOptions.SequentialScan);
        output.Write(originalSheet, 0, region.RowsStart);
        using (var rows = new FileStream(rowsPath, FileMode.Open, FileAccess.Read, FileShare.Read,
            bufferSize: 1024 * 1024, FileOptions.SequentialScan))
        {
            rows.CopyTo(output, 1024 * 1024);
        }
        output.Write(originalSheet, region.RowsEnd, originalSheet.Length - region.RowsEnd);
    }

    private static void PatchAutoFilterRanges(
        string sheetPath,
        RowRegion region,
        long replacementLength,
        int originalLength,
        int lastRow,
        int lastColumn)
    {
        long delta = replacementLength - originalLength;
        using var sheet = new FileStream(sheetPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        Span<byte> value = stackalloc byte[sizeof(int)];
        foreach (int originalOffset in region.AutoFilterPayloadOffsets)
        {
            long offset = originalOffset >= region.RowsEnd ? originalOffset + delta : originalOffset;
            if (offset < 0 || offset > sheet.Length - 16)
                continue;
            BinaryPrimitives.WriteInt32LittleEndian(value, lastRow);
            sheet.Position = offset + 4;
            sheet.Write(value);
            BinaryPrimitives.WriteInt32LittleEndian(value, lastColumn);
            sheet.Position = offset + 12;
            sheet.Write(value);
        }
    }

    private SharedStringsCheckpoint CaptureSharedStringsCheckpoint()
    {
        if (_sharedStrings is null)
            return default;
        return new SharedStringsCheckpoint(
            _sharedStrings,
            _sharedStrings.Values.Count,
            _sharedStrings.TotalCount,
            _sharedStrings.UniqueCount,
            _sharedStrings.EndSstOffset,
            _sharedStrings.CommittedValueCount,
            _sharedStrings.Dirty);
    }

    private void RestoreSharedStringsCheckpoint(SharedStringsCheckpoint checkpoint)
    {
        if (checkpoint.State is null)
        {
            _sharedStrings = null;
            return;
        }

        Biff12UpdaterUtils.SharedStringsState state = checkpoint.State;
        for (int i = state.Values.Count - 1; i >= checkpoint.ValueCount; i--)
            state.Index.Remove(state.Values[i]);
        if (state.Values.Count > checkpoint.ValueCount)
            state.Values.RemoveRange(checkpoint.ValueCount, state.Values.Count - checkpoint.ValueCount);
        state.TotalCount = checkpoint.TotalCount;
        state.UniqueCount = checkpoint.UniqueCount;
        state.EndSstOffset = checkpoint.EndSstOffset;
        state.CommittedValueCount = checkpoint.CommittedValueCount;
        state.Dirty = checkpoint.Dirty;
        _sharedStrings = state;
    }

    private static string CreateTemporaryPath(string suffix)
    {
        return Path.Combine(Path.GetTempPath(), $"SpreadSheetTasks-{Guid.NewGuid():N}{suffix}");
    }

    private static void DeleteTemporaryFile(string path)
    {
        try
        {
            File.Delete(path);
        }
        catch (FileNotFoundException)
        {
        }
    }

    private void LoadWorkbookStructure()
    {
        byte[]? relationships = _package.TryGetPart("xl/_rels/workbook.bin.rels");
        var chartsheetRelIds = new HashSet<string>(StringComparer.Ordinal);
        if (relationships is not null)
        {
            using (var relsStream = new MemoryStream(relationships, writable: false))
            {
                XDocument relsDocument = XDocument.Load(relsStream);
                XElement relsRoot = relsDocument.Root!;
                XNamespace relsNs = relsRoot.Name.Namespace;
                foreach (XElement relationship in relsRoot.Elements(relsNs + "Relationship"))
                {
                    string type = relationship.Attribute("Type")?.Value ?? string.Empty;
                    string? id = relationship.Attribute("Id")?.Value;
                    if (type.EndsWith("/chartsheet", StringComparison.Ordinal) && id is not null)
                        chartsheetRelIds.Add(id);
                }
            }
            var targets = UpdaterXmlUtils.ReadRelationships(relationships, "xl/workbook.bin");
            foreach (var pair in targets)
            {
                _relationshipTargets[pair.Key] = pair.Value;
                if (pair.Value.EndsWith("sharedStrings.bin", StringComparison.OrdinalIgnoreCase))
                    _sharedStringsPath = pair.Value;
                else if (pair.Value.EndsWith("styles.bin", StringComparison.OrdinalIgnoreCase))
                    _stylesPath = pair.Value;
            }
        }

        byte[] workbook = _package.GetPart("xl/workbook.bin");
        int position = 0;
        while (TryReadRecordOrThrow(workbook, position, out var record))
        {
            position = record.DataEnd;
            if (record.Id == 0x0099 && record.Length >= sizeof(uint))
            {
                _uses1904DateSystem = (Biff12UpdaterUtils.ReadUInt32(workbook, record.DataStart) & 1) != 0;
                continue;
            }
            if (record.Id != 0x009C || record.Length < 12)
                continue;

            int cursor = record.DataStart + 8; // hidden + sheet id
            uint relationshipLength = Biff12UpdaterUtils.ReadUInt32(workbook, cursor);
            cursor += 4;
            if (relationshipLength > int.MaxValue || relationshipLength > (uint)((record.DataEnd - cursor) / 2))
                throw new InvalidDataException("Invalid XLSB worksheet relationship string.");
            string relationshipId = Biff12UpdaterUtils.ReadUtf16(workbook, cursor, (int)relationshipLength);
            cursor += checked((int)relationshipLength * 2);
            uint nameLength = Biff12UpdaterUtils.ReadUInt32(workbook, cursor);
            cursor += 4;
            if (nameLength > int.MaxValue || nameLength > (uint)((record.DataEnd - cursor) / 2))
                throw new InvalidDataException("Invalid XLSB worksheet name string.");
            string name = Biff12UpdaterUtils.ReadUtf16(workbook, cursor, (int)nameLength);

            if (!_relationshipTargets.TryGetValue(relationshipId, out string? location) || string.IsNullOrEmpty(location))
                continue;
            if (_sheetNameToPath.ContainsKey(name))
                throw new InvalidDataException($"The XLSB workbook contains duplicate worksheet name '{name}'.");
            _sheetNameToPath[name] = location;
            _sheetNames.Add(name);
            if (chartsheetRelIds.Contains(relationshipId))
                _chartsheetNames.Add(name);
        }

        foreach (string partName in _package.PartNames)
        {
            if (Regex.IsMatch(partName, @"^xl/pivotCache/pivotCacheDefinition\d*\.bin$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                _pivotCachePaths.Add(partName);
        }

        if (_sheetNames.Count == 0)
            throw new InvalidDataException("The XLSB workbook contains no resolvable worksheets.");
    }

    private void EnsureSharedStringsLoaded()
    {
        if (_sharedStrings is not null || _sharedStringsPath is null)
            return;

        byte[]? bytes = _package.TryGetPart(_sharedStringsPath);
        if (bytes is not null)
            _sharedStrings = Biff12UpdaterUtils.ParseSharedStrings(bytes);
    }

    private int CountSharedStringReferences(byte[] sheet)
    {
        int count = 0;
        int position = 0;
        while (TryReadRecordOrThrow(sheet, position, out var record))
        {
            position = record.DataEnd;
            if (record.Id == 0x0007)
                count++;
        }
        return count;
    }

    private void CommitSharedStrings()
    {
        if (_sharedStrings is null || !_sharedStrings.Dirty || _sharedStringsPath is null)
            return;

        int newValueCount = _sharedStrings.Values.Count - _sharedStrings.CommittedValueCount;
        using var appended = new MemoryStream();
        for (int i = _sharedStrings.CommittedValueCount; i < _sharedStrings.Values.Count; i++)
        {
            string value = _sharedStrings.Values[i];
            var payload = new byte[5 + value.Length * 2];
            payload[0] = 0;
            Biff12UpdaterUtils.WriteUInt32(payload, 1, (uint)value.Length);
            Encoding.Unicode.GetBytes(value, payload.AsSpan(5));
            byte[] record = Biff12UpdaterUtils.BuildRecord(0x0013, payload);
            appended.Write(record, 0, record.Length);
        }

        byte[] old = _sharedStrings.Buffer;
        byte[] added = appended.ToArray();
        byte[] updated = new byte[old.Length + added.Length];
        Buffer.BlockCopy(old, 0, updated, 0, _sharedStrings.EndSstOffset);
        Buffer.BlockCopy(added, 0, updated, _sharedStrings.EndSstOffset, added.Length);
        Buffer.BlockCopy(old, _sharedStrings.EndSstOffset, updated, _sharedStrings.EndSstOffset + added.Length,
            old.Length - _sharedStrings.EndSstOffset);

        int position = 0;
        bool beginFound = false;
        while (TryReadRecordOrThrow(updated, position, out var record))
        {
            position = record.DataEnd;
            if (record.Id != 0x009F || record.Length < 8)
                continue;
            Biff12UpdaterUtils.WriteUInt32(updated, record.DataStart, _sharedStrings.TotalCount);
            Biff12UpdaterUtils.WriteUInt32(updated, record.DataStart + 4, (uint)_sharedStrings.Values.Count);
            beginFound = true;
            break;
        }
        if (!beginFound)
            throw new InvalidDataException("The XLSB Shared Strings part has no BrtBeginSst record.");

        _sharedStrings.Buffer = updated;
        _sharedStrings.EndSstOffset += added.Length;
        _sharedStrings.CommittedValueCount += newValueCount;
        _sharedStrings.UniqueCount = (uint)_sharedStrings.Values.Count;
        _sharedStrings.Dirty = false;
        _package.SetPart(_sharedStringsPath, updated);
    }

    private (Dictionary<int, int> dataStyles, Dictionary<int, int> headerStyles) CollectExistingStyles(byte[] sheet)
    {
        var dataCounts = new Dictionary<int, Dictionary<int, int>>();
        var headerStyles = new Dictionary<int, int>();
        int currentRow = -1;
        int position = 0;
        while (TryReadRecordOrThrow(sheet, position, out var record))
        {
            position = record.DataEnd;
            if (record.Id == 0x0000)
            {
                if (record.Length >= 4)
                    currentRow = Biff12UpdaterUtils.ReadInt32(sheet, record.DataStart);
                continue;
            }
            if (!CellRecordIds.Contains(record.Id) || record.Length < 8)
                continue;

            int column = checked((int)Biff12UpdaterUtils.ReadUInt32(sheet, record.DataStart));
            int style = (int)(Biff12UpdaterUtils.ReadUInt32(sheet, record.DataStart + 4) & 0x00FF_FFFF);
            if (currentRow == 0)
            {
                headerStyles.TryAdd(column, style);
                continue;
            }
            if (style <= 0)
                continue;
            if (!dataCounts.TryGetValue(column, out var counts))
            {
                counts = new Dictionary<int, int>();
                dataCounts[column] = counts;
            }
            counts[style] = counts.GetValueOrDefault(style) + 1;
        }

        var dataStyles = new Dictionary<int, int>();
        foreach (var pair in dataCounts)
        {
            int bestStyle = 0;
            int bestCount = -1;
            foreach (var style in pair.Value)
            {
                if (style.Value > bestCount)
                {
                    bestStyle = style.Key;
                    bestCount = style.Value;
                }
            }
            if (bestCount > 0)
                dataStyles[pair.Key] = bestStyle;
        }
        return (dataStyles, headerStyles);
    }

    private int? FindDateStyleIndex()
    {
        if (_stylesPath is null)
            return null;
        byte[]? styles = _package.TryGetPart(_stylesPath);
        if (styles is null)
            return null;

        bool inCellXfs = false;
        int styleIndex = 0;
        int position = 0;
        while (TryReadRecordOrThrow(styles, position, out var record))
        {
            position = record.DataEnd;
            if (record.Id == 0x0269)
            {
                inCellXfs = true;
                styleIndex = 0;
                continue;
            }
            if (record.Id == 0x026A)
            {
                inCellXfs = false;
                continue;
            }
            if (inCellXfs && record.Id == 0x002F && record.Length >= 4)
            {
                int numberFormat = BinaryPrimitives.ReadUInt16LittleEndian(styles.AsSpan(record.DataStart + 2));
                if ((numberFormat >= 14 && numberFormat <= 22) || (numberFormat >= 45 && numberFormat <= 47))
                    return styleIndex;
                styleIndex++;
            }
        }
        return null;
    }

    private byte[] BuildRows(
        UpdaterRows data,
        IReadOnlyDictionary<int, int> dataStyles,
        IReadOnlyDictionary<int, int> headerStyles,
        int? dateStyle)
    {
        int maxColumn = Math.Max(0, data.LastColumnIndex + 1);
        int lastColumn = Math.Max(0, maxColumn - 1);
        using var output = new MemoryStream();

        int rowNumber = 0;
        if (data.Headers is not null)
        {
            object?[] headers = data.Headers.Select(static value => (object?)value).ToArray();
            WriteRow(output, rowNumber++, headers, lastColumn, headerStyles, dateStyle: null, isHeader: true);
        }

        foreach (var row in data.Rows)
        {
            WriteRow(output, rowNumber++, row, lastColumn, dataStyles, dateStyle, isHeader: false);
        }
        return output.ToArray();
    }

    private void WriteRow(
        Stream output,
        int rowNumber,
        IReadOnlyList<object?> values,
        int lastColumn,
        IReadOnlyDictionary<int, int> styles,
        int? dateStyle,
        bool isHeader)
    {
        var rowPayload = new byte[25];
        Biff12UpdaterUtils.WriteInt32(rowPayload, 0, rowNumber);
        rowPayload[8] = 0x2C;
        rowPayload[9] = 0x01;
        rowPayload[13] = 0x01;
        Biff12UpdaterUtils.WriteInt32(rowPayload, 17, 0);
        Biff12UpdaterUtils.WriteInt32(rowPayload, 21, lastColumn);
        byte[] rowRecord = Biff12UpdaterUtils.BuildRecord(0x0000, rowPayload);
        output.Write(rowRecord, 0, rowRecord.Length);

        _followerColumnsThisRow.Clear();
        for (int column = 0; column < values.Count; column++)
        {
            object? raw = values[column];
            object? value = UpdaterRows.Unwrap(raw);
            if (_followerColumnsThisRow.Contains(column))
                continue;
            var prior = FindPriorArrayRange(rowNumber, column);
            if (prior is { } priorRange)
            {
                byte[] follower = BuildArrayFollowerRecord(
                    priorRange.FirstRow, priorRange.FirstColumn, column,
                    styles.GetValueOrDefault(column), UnwrapArrayCache(raw));
                output.Write(follower, 0, follower.Length);
                continue;
            }
            if (UpdaterRows.IsEmpty(value))
                continue;
            byte[] bytes = isHeader
                ? BuildStringCell(column, styles.GetValueOrDefault(column), Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty)
                : BuildValueCell(value!, column, styles, dateStyle, rowNumber, values);
            output.Write(bytes, 0, bytes.Length);
        }

        int maxPriorLastColumn = -1;
        foreach (var range in _arrayRanges)
        {
            if (range.FirstRow < rowNumber && rowNumber <= range.LastRow)
                maxPriorLastColumn = Math.Max(maxPriorLastColumn, range.LastColumn);
        }
        for (int column = values.Count; column <= maxPriorLastColumn; column++)
        {
            if (FindPriorArrayRange(rowNumber, column) is not { } range)
                continue;
            byte[] follower = BuildArrayFollowerRecord(
                range.FirstRow, range.FirstColumn, column, styles.GetValueOrDefault(column), null);
            output.Write(follower, 0, follower.Length);
        }
    }

    private (int FirstRow, int FirstColumn, int LastRow, int LastColumn)? FindPriorArrayRange(int row, int column)
    {
        foreach (var range in _arrayRanges)
        {
            if (range.FirstRow < row && row <= range.LastRow
                && column >= range.FirstColumn && column <= range.LastColumn)
            {
                return range;
            }
        }
        return null;
    }

    private static object? UnwrapArrayCache(object? raw)
    {
        object? value = TableRules.UnwrapCell(raw);
        if (value is Formula or DataTableFormula)
            throw new ArgumentException("overlapping array formulas");
        return value;
    }

    private byte[] BuildArrayFollowerRecord(int sourceRow, int sourceColumn, int column, int style, object? cache)
    {
        byte[] tokens = new byte[5];
        tokens[0] = 0x01;
        BinaryPrimitives.WriteUInt32LittleEndian(tokens.AsSpan(1, 4), (uint)sourceRow);
        byte[] extra = new byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(extra, (uint)sourceColumn);
        using var output = new MemoryStream();
        WriteFormulaRecord(output, column, style, cache, XlsbFormulaContext.ParsedFormula(tokens, extra));
        return output.ToArray();
    }

    private byte[] BuildValueCell(
        object value, int column, IReadOnlyDictionary<int, int> styles, int? dateStyle,
        int rowNumber, IReadOnlyList<object?> rowValues)
    {
        value = UpdaterRows.Unwrap(value)!;
        if (value is DataTableFormula)
            throw new UnsupportedFeatureException("an XLSB workbook cannot store a data-table formula; write it to XLSX");
        if (value is Hyperlink)
            throw new UnsupportedFeatureException("Writing hyperlinks through ReplaceSheetData is not supported; use SetHyperlinks or pass the link text only.");
        int style = styles.GetValueOrDefault(column);
        if (value is Formula formula)
            return BuildFormulaValue(formula, column, style, rowNumber, rowValues, styles);

        if (value is DateTime dateTime)
        {
            try
            {
                double serial = ToExcelDateSerial(dateTime);
                if (double.IsFinite(serial))
                    return BuildDoubleCell(column, style > 0 ? style : dateStyle ?? 0, serial);
            }
            catch (ArgumentException)
            {
                // Store an unrepresentable date as text.
            }
            return BuildStringCell(column, style, dateTime.ToString(CultureInfo.InvariantCulture));
        }
        if (value is DateTimeOffset dateTimeOffset)
            return BuildValueCell(dateTimeOffset.DateTime, column, styles, dateStyle, rowNumber, rowValues);
        if (value is bool boolean)
        {
            var payload = new byte[9];
            Biff12UpdaterUtils.WriteUInt32(payload, 0, (uint)column);
            Biff12UpdaterUtils.WriteUInt32(payload, 4, (uint)style);
            payload[8] = boolean ? (byte)1 : (byte)0;
            return Biff12UpdaterUtils.BuildRecord(0x0004, payload);
        }

        if (TryConvertNumber(value, out double number))
        {
            if (double.IsFinite(number))
            {
                if (number >= RkIntegerLowerLimit && number <= RkIntegerUpperLimit && number == Math.Truncate(number))
                {
                    var payload = new byte[12];
                    Biff12UpdaterUtils.WriteUInt32(payload, 0, (uint)column);
                    Biff12UpdaterUtils.WriteUInt32(payload, 4, (uint)style);
                    Biff12UpdaterUtils.WriteInt32(payload, 8, ((int)number << 2) | 2);
                    return Biff12UpdaterUtils.BuildRecord(0x0002, payload);
                }
                return BuildDoubleCell(column, style, number);
            }
            return BuildStringCell(column, style, number.ToString(CultureInfo.InvariantCulture));
        }

        string text = value switch
        {
            string stringValue => stringValue,
            char character => character.ToString(),
            byte[] bytes => Encoding.UTF8.GetString(bytes),
            Memory<byte> memory => Encoding.UTF8.GetString(memory.Span),
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty
        };
        return BuildStringCell(column, style, text);
    }

    private byte[] BuildFormulaValue(
        Formula formula, int column, int style, int rowNumber,
        IReadOnlyList<object?> rowValues, IReadOnlyDictionary<int, int> styles)
    {
        _wroteFormula = true;
        XlsbFormulaContext context = _replaceContext
            ?? throw new InvalidOperationException("The XLSB formula context is not initialized.");
        string normalized = FormulaTextEncoder.Encode(formula.Text);
        using var output = new MemoryStream();

        if (formula.ArrayRef is { } arrayRef)
        {
            var bounds = A1Reference.ParseRangeBounds(arrayRef);
            if (bounds.FirstColumn != column || bounds.FirstRow != rowNumber)
                throw new ArgumentException("array formula must be written in its top-left cell");
            var range = (bounds.FirstRow, bounds.FirstColumn, bounds.LastRow, bounds.LastColumn);
            foreach (var existing in _arrayRanges)
            {
                if (existing.FirstRow <= range.Item3 && range.Item1 <= existing.LastRow
                    && existing.FirstColumn <= range.Item4 && range.Item2 <= existing.LastColumn)
                {
                    throw new ArgumentException("overlapping array formulas");
                }
            }

            byte[] group = XlsbFormulaCompiler.Compile(
                normalized, context, sheet: _replaceSheetName,
                originColumn: bounds.FirstColumn, originRow: bounds.FirstRow);
            byte[] anchorTokens = new byte[5];
            anchorTokens[0] = 0x01;
            BinaryPrimitives.WriteUInt32LittleEndian(anchorTokens.AsSpan(1, 4), (uint)rowNumber);
            byte[] anchorExtra = new byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(anchorExtra, (uint)column);
            WriteFormulaRecord(output, column, style, formula.Value,
                XlsbFormulaContext.ParsedFormula(anchorTokens, anchorExtra));

            using (var groupPayload = new MemoryStream())
            {
                Span<byte> header = stackalloc byte[16];
                BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(0, 4), (uint)bounds.FirstRow);
                BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(4, 4), (uint)bounds.LastRow);
                BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(8, 4), (uint)bounds.FirstColumn);
                BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(12, 4), (uint)bounds.LastColumn);
                groupPayload.Write(header);
                groupPayload.WriteByte(0x01);
                groupPayload.Write(group, 0, group.Length);
                TableRules.WriteBrtRecord(output, 0x1AA, groupPayload.ToArray());
            }
            _arrayRanges.Add(range);

            for (int followerColumn = bounds.FirstColumn + 1; followerColumn <= bounds.LastColumn; followerColumn++)
            {
                object? cache = followerColumn < rowValues.Count
                    ? UnwrapArrayCache(rowValues[followerColumn])
                    : null;
                byte[] follower = BuildArrayFollowerRecord(
                    bounds.FirstRow, bounds.FirstColumn, followerColumn,
                    styles.GetValueOrDefault(followerColumn), cache);
                output.Write(follower, 0, follower.Length);
                _followerColumnsThisRow.Add(followerColumn);
            }
            return output.ToArray();
        }

        byte[] parsed = XlsbFormulaCompiler.Compile(
            normalized, context, sheet: _replaceSheetName,
            originColumn: column, originRow: rowNumber);
        WriteFormulaRecord(output, column, style, formula.Value, parsed);
        return output.ToArray();
    }

    private void WriteFormulaRecord(Stream output, int column, int style, object? rawValue, byte[] parsed)
    {
        if (rawValue is null or DBNull)
        {
            byte[] zero = new byte[8];
            WriteFormulaRecordWithCache(output, 0x0009, column, style, zero, parsed);
            return;
        }
        if (rawValue is DateTime dateTime)
        {
            rawValue = ToExcelDateSerial(dateTime);
        }
        else if (rawValue is DateTimeOffset dateTimeOffset)
        {
            rawValue = ToExcelDateSerial(dateTimeOffset.DateTime);
        }
        else if (rawValue is DateOnly dateOnly)
        {
            rawValue = ToExcelDateSerial(dateOnly.ToDateTime(TimeOnly.MinValue));
        }
        if (rawValue is string text)
        {
            WriteFormulaRecordWithCache(output, 0x0008, column, style, XlsbFormulaContext.WideString(text), parsed);
            return;
        }
        if (rawValue is bool boolean)
        {
            WriteFormulaRecordWithCache(output, 0x000A, column, style,
                new byte[] { (byte)(boolean ? 1 : 0) }, parsed);
            return;
        }
        if (rawValue is sbyte or byte or short or ushort or int or uint or long or ulong
            or float or double or decimal)
        {
            double number = Convert.ToDouble(rawValue, CultureInfo.InvariantCulture);
            if (!double.IsFinite(number))
                throw new ArgumentException("XLSB formula cached values must be finite");
            byte[] numberBytes = new byte[8];
            BinaryPrimitives.WriteDoubleLittleEndian(numberBytes, number);
            WriteFormulaRecordWithCache(output, 0x0009, column, style, numberBytes, parsed);
            return;
        }
        throw new ArgumentException(
            $"unsupported XLSB formula cached value '{rawValue.GetType().Name}'");
    }

    private static void WriteFormulaRecordWithCache(
        Stream output, int recordId, int column, int style, byte[] cache, byte[] parsed)
    {
        using var payload = new MemoryStream();
        Span<byte> header = stackalloc byte[8];
        BinaryPrimitives.WriteInt32LittleEndian(header.Slice(0, 4), column);
        BinaryPrimitives.WriteInt32LittleEndian(header.Slice(4, 4), style);
        payload.Write(header);
        payload.Write(cache, 0, cache.Length);
        payload.WriteByte(0x01);
        payload.WriteByte(0x00);
        payload.Write(parsed, 0, parsed.Length);
        TableRules.WriteBrtRecord(output, (uint)recordId, payload.ToArray());
    }

    private double ToExcelDateSerial(DateTime value)
    {
        const double DateSystemOffset = 1462d;
        return value.ToOADate() - (_uses1904DateSystem ? DateSystemOffset : 0d);
    }

    private static bool TryConvertNumber(object value, out double number)
    {
        number = 0;
        if (value is bool || value is DateTime || value is DateTimeOffset || value is string || value is char)
            return false;
        TypeCode typeCode = Type.GetTypeCode(value.GetType());
        if (typeCode is not (TypeCode.Byte or TypeCode.SByte or TypeCode.UInt16 or TypeCode.UInt32 or TypeCode.UInt64 or
            TypeCode.Int16 or TypeCode.Int32 or TypeCode.Int64 or TypeCode.Single or TypeCode.Double or TypeCode.Decimal))
        {
            return false;
        }
        try
        {
            number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            return true;
        }
        catch (Exception) when (value is IConvertible)
        {
            return false;
        }
    }

    private byte[] BuildDoubleCell(int column, int style, double value)
    {
        var payload = new byte[16];
        Biff12UpdaterUtils.WriteUInt32(payload, 0, (uint)column);
        Biff12UpdaterUtils.WriteUInt32(payload, 4, (uint)style);
        Biff12UpdaterUtils.WriteDouble(payload, 8, value);
        return Biff12UpdaterUtils.BuildRecord(0x0005, payload);
    }

    private byte[] BuildStringCell(int column, int style, string value)
    {
        if (_sharedStrings is null)
        {
            var payload = new byte[12 + value.Length * 2];
            Biff12UpdaterUtils.WriteUInt32(payload, 0, (uint)column);
            Biff12UpdaterUtils.WriteUInt32(payload, 4, (uint)style);
            Biff12UpdaterUtils.WriteUInt32(payload, 8, (uint)value.Length);
            Encoding.Unicode.GetBytes(value, payload.AsSpan(12));
            return Biff12UpdaterUtils.BuildRecord(0x0006, payload);
        }

        if (!_sharedStrings.Index.TryGetValue(value, out int index))
        {
            index = _sharedStrings.Values.Count;
            _sharedStrings.Values.Add(value);
            _sharedStrings.Index[value] = index;
        }
        _sharedStrings.TotalCount++;
        _sharedStrings.Dirty = true;

        var sharedPayload = new byte[12];
        Biff12UpdaterUtils.WriteUInt32(sharedPayload, 0, (uint)column);
        Biff12UpdaterUtils.WriteUInt32(sharedPayload, 4, (uint)style);
        Biff12UpdaterUtils.WriteUInt32(sharedPayload, 8, (uint)index);
        return Biff12UpdaterUtils.BuildRecord(0x0007, sharedPayload);
    }

    private readonly struct RowRegion
    {
        internal RowRegion(int rowsStart, int rowsEnd, List<int> autoFilterPayloadOffsets)
        {
            RowsStart = rowsStart;
            RowsEnd = rowsEnd;
            AutoFilterPayloadOffsets = autoFilterPayloadOffsets;
        }

        internal int RowsStart { get; }
        internal int RowsEnd { get; }
        internal List<int> AutoFilterPayloadOffsets { get; }
    }

    private RowRegion FindRowsRegion(byte[] sheet)
    {
        int rowsStart = -1;
        int lastRowEnd = -1;
        int lastCellEnd = -1;
        int lastWrapper = -1;
        var autoFilters = new List<int>();
        int position = 0;
        while (TryReadRecordOrThrow(sheet, position, out var record))
        {
            position = record.DataEnd;
            if (record.Id == 0x0000)
            {
                if (rowsStart < 0)
                    rowsStart = record.HeaderStart;
                lastRowEnd = record.DataEnd;
            }
            else if (CellRecordIds.Contains(record.Id))
            {
                lastCellEnd = record.DataEnd;
            }
            else if (record.Id == 0x0025 && record.Length == 6)
            {
                lastWrapper = record.HeaderStart;
            }
            else if (record.Id == 0x00A1 && record.Length >= 16)
            {
                autoFilters.Add(record.DataStart);
            }
        }

        if (rowsStart < 0)
        {
            int insertAt = lastWrapper >= 0 ? lastWrapper : sheet.Length;
            return new RowRegion(insertAt, insertAt, autoFilters);
        }

        int rowsEnd = Math.Max(lastRowEnd, lastCellEnd);
        if (rowsEnd < 0)
            rowsEnd = lastWrapper >= 0 ? lastWrapper : sheet.Length;
        return new RowRegion(rowsStart, rowsEnd, autoFilters);
    }

    private static void PatchDimension(byte[] sheet, int lastRow, int lastColumn)
    {
        int position = 0;
        while (TryReadRecordOrThrow(sheet, position, out var record))
        {
            position = record.DataEnd;
            if (record.Id == 0x0098 && record.Length >= 36)
            {
                Biff12UpdaterUtils.WriteInt32(sheet, record.DataStart + 24, lastRow);
                Biff12UpdaterUtils.WriteInt32(sheet, record.DataStart + 32, lastColumn);
                return;
            }
        }
    }

    private void PatchPivotCaches(string sheetName, int lastRow, int lastColumn)
    {
        foreach (string path in _pivotCachePaths)
        {
            byte[] cache = _package.GetPart(path);
            bool affected = false;
            int? refreshFlagsOffset = null;
            int position = 0;
            while (TryReadRecordOrThrow(cache, position, out var record))
            {
                position = record.DataEnd;
                if (record.Id == 0x00B3 && record.Length >= 4)
                {
                    // BrtBeginPivotCacheDefinition flags: refreshOnLoad is bit 0x04.
                    refreshFlagsOffset = record.DataStart + 3;
                }
                else if (record.Id == 0x00BB && record.Length >= 23)
                {
                    uint characterCount = Biff12UpdaterUtils.ReadUInt32(cache, record.DataStart + 3);
                    if (characterCount > int.MaxValue || characterCount > (uint)((record.DataEnd - (record.DataStart + 7)) / 2))
                        throw new InvalidDataException("Invalid XLSB pivot cache worksheet source.");
                    int nameStart = record.DataStart + 7;
                    int rangeStart = checked(nameStart + (int)characterCount * 2);
                    string sourceSheet = Biff12UpdaterUtils.ReadUtf16(cache, nameStart, (int)characterCount);
                    if (string.Equals(sourceSheet, sheetName, StringComparison.Ordinal))
                    {
                        if (rangeStart > record.DataEnd - 16)
                            throw new InvalidDataException("XLSB pivot cache worksheet source is truncated.");
                        Biff12UpdaterUtils.WriteInt32(cache, rangeStart + 4, lastRow);
                        Biff12UpdaterUtils.WriteInt32(cache, rangeStart + 12, lastColumn);
                        if (refreshFlagsOffset.HasValue)
                            cache[refreshFlagsOffset.Value] |= 0x04;
                        affected = true;
                    }
                }
            }

            if (affected)
                _package.SetPart(path, cache);
        }
    }

    private static bool TryReadRecordOrThrow(byte[] buffer, int position, out Biff12Record record)
    {
        if (position == buffer.Length)
        {
            record = default;
            return false;
        }
        if (!Biff12UpdaterUtils.TryReadRecord(buffer, position, out record))
            throw new InvalidDataException($"Malformed BIFF12 record at byte offset {position}.");
        return true;
    }

    private List<(int Id, int HeaderStart, int DataStart, int DataEnd)> ReadStylesRecords(byte[] data)
    {
        var records = new List<(int Id, int HeaderStart, int DataStart, int DataEnd)>();
        int position = 0;
        while (TryReadRecordOrThrow(data, position, out var record))
        {
            records.Add(((int)record.Id, position, record.DataStart, record.DataEnd));
            position = record.DataEnd;
        }
        return records;
    }

    private byte[] SpliceStylesData(
        byte[] data,
        List<(int Id, int HeaderStart, int DataStart, int DataEnd)> records,
        Dictionary<int, List<byte[]>> insertions,
        Dictionary<int, int> deltas)
    {
        foreach (int endId in insertions.Keys)
        {
            if (!records.Any(r => r.Id == endId))
                throw new InvalidDataException("XlsbUpdater: the styles part is missing a section end record.");
        }
        using var output = new MemoryStream();
        foreach (var record in records)
        {
            if (insertions.TryGetValue(record.Id, out var list))
            {
                foreach (byte[] bytes in list)
                    output.Write(bytes, 0, bytes.Length);
            }
            output.Write(data, record.HeaderStart, record.DataEnd - record.HeaderStart);
        }
        byte[] result = output.ToArray();
        int pos = 0;
        while (TryReadRecordOrThrow(result, pos, out var record))
        {
            if (deltas.TryGetValue((int)record.Id, out int delta) && record.Length >= 4)
            {
                uint count = BinaryPrimitives.ReadUInt32LittleEndian(result.AsSpan(record.DataStart));
                BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(record.DataStart), count + (uint)delta);
            }
            pos = record.DataEnd;
        }
        return result;
    }

    private static int FindStylesRecordIndex(
        byte[] data,
        List<(int Id, int HeaderStart, int DataStart, int DataEnd)> records,
        int beginId, int endId, int recordId, byte[] wanted)
    {
        bool inBlock = false;
        int index = 0;
        foreach (var record in records)
        {
            if (record.Id == beginId) { inBlock = true; continue; }
            if (record.Id == endId) { inBlock = false; continue; }
            if (!inBlock || record.Id != recordId)
                continue;
            if (data.AsSpan(record.HeaderStart, record.DataEnd - record.HeaderStart).SequenceEqual(wanted))
                return index;
            index++;
        }
        return -1;
    }

    /// <summary>
    /// Appends a named style definition (a style XF with parent 0xFFFF and a
    /// BrtStyle record) to the styles part, registering its font, fill, border
    /// and number format components first. Returns the new style XF index.
    /// </summary>
    public int AddNamedStyle(NamedStyle style)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(style);
        if (_stylesPath is null || _package.TryGetPart(_stylesPath) is null)
            throw new InvalidDataException("XlsbUpdater: the workbook has no styles part.");
        byte[] data = _package.GetPart(_stylesPath);

        var records = ReadStylesRecords(data);

        int CountOf(int id) => records.Count(r => r.Id == id);

        var formats = new Dictionary<int, string>();
        bool inStyleXfs = false;
        int styleXfCount = 0;
        foreach (var record in records)
        {
            if (record.Id == 0x272) { inStyleXfs = true; continue; }
            if (record.Id == 0x273) { inStyleXfs = false; continue; }
            if (inStyleXfs && record.Id == 0x2F)
                styleXfCount++;
            if (record.Id == 0x2C && record.DataEnd - record.DataStart >= 6)
            {
                int ifmt = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(record.DataStart));
                uint count = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 2));
                int available = (record.DataEnd - record.DataStart - 6) / 2;
                formats[ifmt] = System.Text.Encoding.Unicode.GetString(data, record.DataStart + 6, (int)Math.Min(count, (uint)available) * 2);
            }
            if (record.Id == 0x30 && record.DataEnd - record.DataStart >= 12)
            {
                uint count = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 8));
                int available = (record.DataEnd - record.DataStart - 12) / 2;
                string existing = System.Text.Encoding.Unicode.GetString(data, record.DataStart + 12, (int)Math.Min(count, (uint)available) * 2);
                if (string.Equals(existing, style.Name, StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException($"A named style '{style.Name}' already exists.", nameof(style));
            }
        }

        var insertions = new Dictionary<int, List<byte[]>>();
        void QueueInsertion(int endRecordId, byte[] recordBytes)
        {
            if (!insertions.TryGetValue(endRecordId, out var list))
                insertions[endRecordId] = list = [];
            list.Add(recordBytes);
        }

        var deltas = new Dictionary<int, int>();
        int fontId = 0;
        if (style.Font is not null)
        {
            fontId = CountOf(0x2B);
            QueueInsertion(0x264, XlsbWriter.BuildFontRecord(style.Font));
            deltas[0x263] = 1;
        }
        int fillId = 0;
        if (style.Fill is not null)
        {
            fillId = CountOf(0x2D);
            QueueInsertion(0x25C, XlsbWriter.BuildFillRecord(style.Fill));
            deltas[0x25B] = 1;
        }
        int borderId = 0;
        if (style.Border is not null)
        {
            borderId = CountOf(0x2E);
            QueueInsertion(0x266, XlsbWriter.BuildBorderRecord(style.Border));
            deltas[0x265] = 1;
        }

        int numFmtId = 0;
        if (!string.IsNullOrEmpty(style.NumberFormat) && !string.Equals(style.NumberFormat, "General", StringComparison.OrdinalIgnoreCase))
        {
            int? found = null;
            foreach (var pair in formats)
            {
                if (string.Equals(pair.Value, style.NumberFormat, StringComparison.Ordinal))
                {
                    found = pair.Key;
                    break;
                }
            }
            if (found is { } existingId)
            {
                numFmtId = existingId;
            }
            else
            {
                numFmtId = Math.Max(164, formats.Count == 0 ? 164 : formats.Keys.Max() + 1);
                byte[] codeBytes = System.Text.Encoding.Unicode.GetBytes(style.NumberFormat);
                byte[] payload = new byte[6 + codeBytes.Length];
                BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(0), (ushort)numFmtId);
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(2), (uint)style.NumberFormat.Length);
                codeBytes.CopyTo(payload.AsSpan(6));
                QueueInsertion(0x268, Biff12UpdaterUtils.BuildRecord(0x2C, payload));
                deltas[0x267] = 1;
            }
        }

        Alignment? alignment = style.Alignment is { IsEmpty: false } ? style.Alignment : null;
        Protection? protection = style.Protection is { IsEmpty: false } ? style.Protection : null;
        ushort flags = (ushort)(
            (numFmtId != 0 ? 0x01 : 0)
            | (fontId != 0 ? 0x02 : 0)
            | (alignment is not null ? 0x04 : 0)
            | (borderId != 0 ? 0x08 : 0)
            | (fillId != 0 ? 0x10 : 0)
            | (protection is not null ? 0x20 : 0));
        byte[] styleXf = XlsbWriter.BuildXfRecord(numFmtId, fontId, fillId, borderId, flags, alignment, protection, ixfeParent: 0xFFFF);
        QueueInsertion(0x273, styleXf);
        deltas[0x272] = 1;

        ushort grbit = (ushort)((style.BuiltinId is not null ? 0x01 : 0) | (style.Hidden ? 0x02 : 0));
        byte[] nameBytes = System.Text.Encoding.Unicode.GetBytes(style.Name);
        byte[] cellStylePayload = new byte[12 + nameBytes.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(cellStylePayload.AsSpan(0), (uint)styleXfCount);
        BinaryPrimitives.WriteUInt16LittleEndian(cellStylePayload.AsSpan(4), grbit);
        cellStylePayload[6] = (byte)(style.BuiltinId ?? 0);
        cellStylePayload[7] = 0xFF;
        BinaryPrimitives.WriteUInt32LittleEndian(cellStylePayload.AsSpan(8), (uint)style.Name.Length);
        nameBytes.CopyTo(cellStylePayload.AsSpan(12));
        QueueInsertion(0x26C, Biff12UpdaterUtils.BuildRecord(0x30, cellStylePayload));
        deltas[0x26B] = 1;

        byte[] result = SpliceStylesData(data, records, insertions, deltas);

        _package.SetPart(_stylesPath, result);
        return styleXfCount;
    }

    private int RegisterXlsbCellXf(CellStyle style, ref byte[] data)
    {
        var records = ReadStylesRecords(data);
        var insertions = new Dictionary<int, List<byte[]>>();
        var deltas = new Dictionary<int, int>();
        void QueueInsertion(int endRecordId, byte[] recordBytes)
        {
            if (!insertions.TryGetValue(endRecordId, out var list))
                insertions[endRecordId] = list = [];
            list.Add(recordBytes);
        }

        int fontId = 0;
        if (StyleResolver.ResolveFont(style) is { } font)
        {
            byte[] bytes = XlsbWriter.BuildFontRecord(font);
            int existing = FindStylesRecordIndex(data, records, 0x263, 0x264, 0x2B, bytes);
            if (existing >= 0)
                fontId = existing;
            else
            {
                fontId = records.Count(r => r.Id == 0x2B);
                QueueInsertion(0x264, bytes);
                deltas[0x263] = 1;
            }
        }
        int fillId = 0;
        if (StyleResolver.ResolveFill(style) is { } fill)
        {
            byte[] bytes = XlsbWriter.BuildFillRecord(fill);
            int existing = FindStylesRecordIndex(data, records, 0x25B, 0x25C, 0x2D, bytes);
            if (existing >= 0)
                fillId = existing;
            else
            {
                fillId = records.Count(r => r.Id == 0x2D);
                QueueInsertion(0x25C, bytes);
                deltas[0x25B] = 1;
            }
        }
        int borderId = 0;
        if (StyleResolver.ResolveBorder(style) is { } border)
        {
            byte[] bytes = XlsbWriter.BuildBorderRecord(border);
            int existing = FindStylesRecordIndex(data, records, 0x265, 0x266, 0x2E, bytes);
            if (existing >= 0)
                borderId = existing;
            else
            {
                borderId = records.Count(r => r.Id == 0x2E);
                QueueInsertion(0x266, bytes);
                deltas[0x265] = 1;
            }
        }

        int numFmtId = 0;
        if (!string.IsNullOrEmpty(style.NumberFormat) && !string.Equals(style.NumberFormat, "General", StringComparison.OrdinalIgnoreCase))
        {
            int? found = null;
            int maxId = 163;
            foreach (var record in records)
            {
                if (record.Id != 0x2C || record.DataEnd - record.DataStart < 6)
                    continue;
                int ifmt = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(record.DataStart));
                maxId = Math.Max(maxId, ifmt);
                uint count = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 2));
                int available = (record.DataEnd - record.DataStart - 6) / 2;
                string code = System.Text.Encoding.Unicode.GetString(data, record.DataStart + 6, (int)Math.Min(count, (uint)available) * 2);
                if (string.Equals(code, style.NumberFormat, StringComparison.Ordinal))
                    found = ifmt;
            }
            if (found is { } existingId)
            {
                numFmtId = existingId;
            }
            else
            {
                numFmtId = maxId + 1;
                byte[] codeBytes = System.Text.Encoding.Unicode.GetBytes(style.NumberFormat);
                byte[] payload = new byte[6 + codeBytes.Length];
                BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(0), (ushort)numFmtId);
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(2), (uint)style.NumberFormat.Length);
                codeBytes.CopyTo(payload.AsSpan(6));
                QueueInsertion(0x268, Biff12UpdaterUtils.BuildRecord(0x2C, payload));
                deltas[0x267] = 1;
            }
        }

        Alignment? alignment = StyleResolver.ResolveAlignment(style);
        Protection? protection = StyleResolver.ResolveProtection(style);
        ushort flags = (ushort)(
            (numFmtId != 0 ? 0x01 : 0)
            | (fontId != 0 ? 0x02 : 0)
            | (alignment is not null ? 0x04 : 0)
            | (borderId != 0 ? 0x08 : 0)
            | (fillId != 0 ? 0x10 : 0)
            | (protection is not null ? 0x20 : 0));
        byte[] xfRecord = XlsbWriter.BuildXfRecord(numFmtId, fontId, fillId, borderId, flags, alignment, protection);
        int existingXf = FindStylesRecordIndex(data, records, 0x269, 0x26A, 0x2F, xfRecord);
        if (existingXf >= 0)
            return existingXf;

        int xfIndex = 0;
        bool inCellXfs = false;
        foreach (var record in records)
        {
            if (record.Id == 0x269) { inCellXfs = true; continue; }
            if (record.Id == 0x26A) { inCellXfs = false; continue; }
            if (inCellXfs && record.Id == 0x2F)
                xfIndex++;
        }
        QueueInsertion(0x26A, xfRecord);
        deltas[0x269] = 1;
        data = SpliceStylesData(data, records, insertions, deltas);
        return xfIndex;
    }

    /// <summary>
    /// Like <see cref="UpdateCells(string, IReadOnlyDictionary{string, object?}, IReadOnlyDictionary{string, int}?)"/>,
    /// but the per-address styles are <see cref="CellStyle"/> values, registered
    /// into the styles part (font/fill/border/number format/cellXfs) on demand.
    /// An address present only in <paramref name="styles"/> keeps its value and
    /// gains the style.
    /// </summary>
    public void UpdateCellsWithStyles(string sheetName, IReadOnlyDictionary<string, object?> cells,
        IReadOnlyDictionary<string, CellStyle>? styles)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(cells);
        if (styles is null || styles.Count == 0)
        {
            UpdateCells(sheetName, cells, (IReadOnlyDictionary<string, int>?)null);
            return;
        }
        if (_stylesPath is null || _package.TryGetPart(_stylesPath) is null)
            throw new InvalidDataException("XlsbUpdater: the workbook has no styles part.");
        byte[] data = _package.GetPart(_stylesPath);
        var xfStyles = new Dictionary<string, int>(styles.Count, StringComparer.OrdinalIgnoreCase);
        foreach (var (reference, style) in styles)
        {
            ArgumentNullException.ThrowIfNull(style);
            xfStyles[reference] = RegisterXlsbCellXf(style, ref data);
        }
        _package.SetPart(_stylesPath, data);
        UpdateCells(sheetName, cells, xfStyles);
    }

    /// <summary>
    /// Renames a pivot table everywhere it is referenced by name: the table
    /// definition (SXView name) and the pivot slicer/timeline cache definitions.
    /// </summary>
    public void RenamePivotTable(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);

        static string? ReadSxViewName(byte[] bytes, out int cacheId)
        {
            cacheId = -1;
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id != 0x118 || record.DataEnd - record.DataStart < 36)
                    continue;
                cacheId = (int)BitConverter.ToUInt32(bytes, record.DataStart + 28);
                uint count = BitConverter.ToUInt32(bytes, record.DataStart + 32);
                int available = (record.DataEnd - record.DataStart - 36) / 2;
                return System.Text.Encoding.Unicode.GetString(bytes, record.DataStart + 36, (int)Math.Min(count, (uint)available) * 2);
            }
            return null;
        }

        string? pivotPart = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.bin$", RegexOptions.CultureInvariant))
                continue;
            string? name = ReadSxViewName(_package.GetPart(part), out _);
            if (string.Equals(name, newName, StringComparison.Ordinal))
                throw new ArgumentException($"A pivot table named '{newName}' already exists.", nameof(newName));
            if (string.Equals(name, oldName, StringComparison.Ordinal))
                pivotPart = part;
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsbUpdater: pivot table '{oldName}' was not found.");

        byte[] WideBytes(string value)
        {
            byte[] encoded = System.Text.Encoding.Unicode.GetBytes(value);
            byte[] wide = new byte[4 + encoded.Length];
            BinaryPrimitives.WriteUInt32LittleEndian(wide.AsSpan(0), (uint)value.Length);
            encoded.CopyTo(wide.AsSpan(4));
            return wide;
        }

        byte[] pivotBytes = _package.GetPart(pivotPart);
        byte[] rebuiltPivot;
        using (var rebuilt = new MemoryStream())
        {
            foreach (var record in XlsbFormulaContext.ReadRecords(pivotBytes))
            {
                if (record.Id == 0x118)
                {
                    uint oldCount = BitConverter.ToUInt32(pivotBytes, record.DataStart + 32);
                    int afterName = record.DataStart + 36 + (int)oldCount * 2;
                    byte[] newPayload = new byte[32 + 4 + newName.Length * 2 + (record.DataEnd - afterName)];
                    Array.Copy(pivotBytes, record.DataStart, newPayload, 0, 32);
                    WideBytes(newName).CopyTo(newPayload.AsSpan(32));
                    Array.Copy(pivotBytes, afterName, newPayload, 32 + 4 + newName.Length * 2, record.DataEnd - afterName);
                    byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x118, newPayload);
                    rebuilt.Write(recordBytes, 0, recordBytes.Length);
                }
                else
                {
                    rebuilt.Write(pivotBytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
                }
            }
            rebuiltPivot = rebuilt.ToArray();
        }
        _package.SetPart(pivotPart, rebuiltPivot);

        foreach (string part in _package.PartNames)
        {
            if (Regex.IsMatch(part, @"^xl/slicerCaches/[^/]+\.bin$", RegexOptions.CultureInvariant))
            {
                byte[] bytes = _package.GetPart(part);
                using var rebuiltCache = new MemoryStream();
                bool changed = false;
                foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
                {
                    if (record.Id == 0x43D && record.DataEnd - record.DataStart >= 12)
                    {
                        uint count = BitConverter.ToUInt32(bytes, record.DataStart + 8);
                        int available = (record.DataEnd - record.DataStart - 12) / 2;
                        string referenced = System.Text.Encoding.Unicode.GetString(bytes, record.DataStart + 12, (int)Math.Min(count, (uint)available) * 2);
                        if (string.Equals(referenced, oldName, StringComparison.Ordinal))
                        {
                            byte[] payload = new byte[8 + 4 + newName.Length * 2];
                            Array.Copy(bytes, record.DataStart, payload, 0, 8);
                            WideBytes(newName).CopyTo(payload.AsSpan(8));
                            byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x43D, payload);
                            rebuiltCache.Write(recordBytes, 0, recordBytes.Length);
                            changed = true;
                            continue;
                        }
                    }
                    rebuiltCache.Write(bytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
                }
                if (changed)
                    _package.SetPart(part, rebuiltCache.ToArray());
            }
            else if (Regex.IsMatch(part, @"^xl/timelineCaches/[^/]+\.xml$", RegexOptions.CultureInvariant))
            {
                var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
                bool changed = false;
                foreach (XmlElement element in UpdaterXmlUtils.Descendants(doc, "pivotTable"))
                {
                    if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), oldName, StringComparison.Ordinal))
                    {
                        UpdaterXmlUtils.SetAttribute(element, "name", newName);
                        changed = true;
                    }
                }
                if (changed)
                    _package.SetPart(part, UpdaterXmlUtils.SaveDocument(doc));
            }
        }
    }

    private int RegisterXlsbNumberFormat(byte[] data, string format, out byte[] updatedData)
    {
        updatedData = data;
        var records = ReadStylesRecords(data);
        int maxId = 163;
        foreach (var record in records)
        {
            if (record.Id != 0x2C || record.DataEnd - record.DataStart < 6)
                continue;
            int ifmt = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(record.DataStart));
            maxId = Math.Max(maxId, ifmt);
            uint count = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 2));
            int available = (record.DataEnd - record.DataStart - 6) / 2;
            string code = System.Text.Encoding.Unicode.GetString(data, record.DataStart + 6, (int)Math.Min(count, (uint)available) * 2);
            if (string.Equals(code, format, StringComparison.Ordinal))
                return ifmt;
        }
        int newId = maxId + 1;
        byte[] codeBytes = System.Text.Encoding.Unicode.GetBytes(format);
        byte[] payload = new byte[6 + codeBytes.Length];
        BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(0), (ushort)newId);
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(2), (uint)format.Length);
        codeBytes.CopyTo(payload.AsSpan(6));
        var insertions = new Dictionary<int, List<byte[]>> { [0x268] = [Biff12UpdaterUtils.BuildRecord(0x2C, payload)] };
        var deltas = new Dictionary<int, int> { [0x267] = 1 };
        updatedData = SpliceStylesData(data, records, insertions, deltas);
        return newId;
    }

    /// <summary>
    /// Replaces a pivot table's cache and table parts with a newly rendered
    /// definition (from the Workbook model's pivot editing): registers value
    /// number formats, preserves the slicer-binding cache uid, clears the old
    /// rendered range and writes the new one.
    /// </summary>
    internal void RerenderPivot(PivotRender render)
    {
        ThrowIfDisposed();
        string pivotName = render.Plan.Name;
        string? pivotPart = null;
        int cacheId = -1;
        (int FirstRow, int LastRow, int FirstColumn, int LastColumn)? oldBounds = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.bin$", RegexOptions.CultureInvariant))
                continue;
            byte[] bytes = _package.GetPart(part);
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id == 0x118 && record.DataEnd - record.DataStart >= 36)
                {
                    uint count = BitConverter.ToUInt32(bytes, record.DataStart + 32);
                    int available = (record.DataEnd - record.DataStart - 36) / 2;
                    string name = System.Text.Encoding.Unicode.GetString(bytes, record.DataStart + 36, (int)Math.Min(count, (uint)available) * 2);
                    if (string.Equals(name, pivotName, StringComparison.Ordinal))
                    {
                        pivotPart = part;
                        cacheId = (int)BitConverter.ToUInt32(bytes, record.DataStart + 28);
                    }
                }
                else if (record.Id == 0x13A && record.DataEnd - record.DataStart >= 16 && pivotPart == part)
                {
                    oldBounds = (
                        (int)BitConverter.ToUInt32(bytes, record.DataStart),
                        (int)BitConverter.ToUInt32(bytes, record.DataStart + 4),
                        (int)BitConverter.ToUInt32(bytes, record.DataStart + 8),
                        (int)BitConverter.ToUInt32(bytes, record.DataStart + 12));
                }
            }
            if (pivotPart is not null)
                break;
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsbUpdater: pivot table '{pivotName}' was not found.");
        var idMatch = Regex.Match(pivotPart, @"pivotTable(\d+)\.bin$", RegexOptions.CultureInvariant);
        if (idMatch.Success)
            render.PivotId = int.Parse(idMatch.Groups[1].Value, CultureInfo.InvariantCulture);
        render.CacheId = cacheId;

        string? hostSheet = null;
        foreach (var (sheetName, sheetPath) in _sheetNameToPath)
        {
            string relsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
            byte[]? relsBytes = _package.TryGetPart(relsPath);
            if (relsBytes is null)
                continue;
            XDocument rels = CommentPartEditing.LoadRelationships(relsBytes);
            XElement relsRoot = rels.Root!;
            XNamespace relsNs = relsRoot.Name.Namespace;
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship"))
            {
                string target = rel.Attribute("Target")?.Value ?? string.Empty;
                if (string.Equals(XlsxUpdater.NormalizePartTarget(directory, target), pivotPart, StringComparison.Ordinal))
                {
                    hostSheet = sheetName;
                    break;
                }
            }
            if (hostSheet is not null)
                break;
        }
        if (hostSheet is null)
            throw new InvalidDataException($"XlsbUpdater: pivot table '{pivotName}' has no host worksheet.");

        string? cachePart = null;
        byte[] workbook = _package.GetPart("xl/workbook.bin");
        string? cacheRelId = null;
        foreach (var record in XlsbFormulaContext.ReadRecords(workbook))
        {
            if (record.Id != 0x182 || record.DataEnd - record.DataStart < 8
                || (int)BitConverter.ToUInt32(workbook, record.DataStart) != cacheId)
            {
                continue;
            }
            uint count = BitConverter.ToUInt32(workbook, record.DataStart + 4);
            int available = (record.DataEnd - record.DataStart - 8) / 2;
            cacheRelId = System.Text.Encoding.Unicode.GetString(workbook, record.DataStart + 8, (int)Math.Min(count, (uint)available) * 2);
            break;
        }
        if (cacheRelId is not null)
        {
            XDocument wbRels = CommentPartEditing.LoadRelationships(_package.GetPart("xl/_rels/workbook.bin.rels"));
            XElement wbRelsRoot = wbRels.Root!;
            XNamespace wbRelsNs = wbRelsRoot.Name.Namespace;
            foreach (XElement rel in wbRelsRoot.Elements(wbRelsNs + "Relationship"))
            {
                if (string.Equals(rel.Attribute("Id")?.Value, cacheRelId, StringComparison.Ordinal))
                {
                    cachePart = XlsxUpdater.NormalizePartTarget("xl", rel.Attribute("Target")?.Value ?? string.Empty);
                    break;
                }
            }
        }
        if (cachePart is null || !_package.Contains(cachePart))
            throw new InvalidDataException($"XlsbUpdater: pivot cache for '{pivotName}' was not found.");

        byte[] stylesData = _package.GetPart(_stylesPath!);
        int?[] formatIds = new int?[render.Pivot.Values.Count];
        for (int i = 0; i < render.Pivot.Values.Count; i++)
        {
            if (render.Pivot.Values[i].NumberFormat is { } format)
                formatIds[i] = RegisterXlsbNumberFormat(stylesData, format, out stylesData);
        }
        _package.SetPart(_stylesPath!, stylesData);

        int slicerUid = 0;
        byte[] oldCache = _package.GetPart(cachePart);
        foreach (var record in XlsbFormulaContext.ReadRecords(oldCache))
        {
            if (record.Id == 0x42A && record.DataEnd - record.DataStart >= 9)
                slicerUid = (int)BitConverter.ToUInt32(oldCache, record.DataStart + 5);
        }
        byte[] cacheBin = PivotBinaryXml.BuildCacheBin(render, slicerUid);
        byte[] tableBin = PivotBinaryXml.BuildTableBin(render, formatIds);
        _package.SetPart(cachePart, cacheBin);
        _package.SetPart(pivotPart, tableBin);

        var cells = new Dictionary<string, object?>(StringComparer.Ordinal);
        if (oldBounds is { } range)
        {
            long count = (long)(range.LastRow - range.FirstRow + 1) * (range.LastColumn - range.FirstColumn + 1);
            if (count > 1_000_000)
                throw new InvalidDataException("XlsbUpdater: pivot location is too large to clear.");
            for (int r = range.FirstRow; r <= range.LastRow; r++)
            {
                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                    cells[$"{UpdaterXmlUtils.ColumnToLetters(c)}{r + 1}"] = null;
            }
        }
        foreach ((int row, int column, object? value) in render.Cells)
            cells[$"{UpdaterXmlUtils.ColumnToLetters(column)}{row + 1}"] = value;
        UpdateCells(hostSheet, cells);
    }

    private static byte[] WideBytes(string value)
    {
        byte[] encoded = System.Text.Encoding.Unicode.GetBytes(value);
        byte[] wide = new byte[4 + encoded.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(wide.AsSpan(0), (uint)value.Length);
        encoded.CopyTo(wide.AsSpan(4));
        return wide;
    }

    private static (string Value, int Next) ReadStylesWide(byte[] data, int offset, int end)
    {
        if (offset + 4 > end)
            return (string.Empty, end);
        uint count = BitConverter.ToUInt32(data, offset);
        offset += 4;
        if (count == 0xFFFFFFFFu)
            return (string.Empty, offset);
        int available = Math.Max(0, (end - offset) / 2);
        int take = (int)Math.Min(count, (uint)available);
        return (System.Text.Encoding.Unicode.GetString(data, offset, take * 2), offset + take * 2);
    }

    private (string Part, string CacheName, string HostSheet, string SheetPath, string RelId) FindXlsbSlicerPart(string name)
    {
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/slicers/[^/]+\.bin$", RegexOptions.CultureInvariant))
                continue;
            byte[] bytes = _package.GetPart(part);
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id != 0x43B || record.DataEnd - record.DataStart < 21)
                    continue;
                (string slicerName, int afterName) = ReadStylesWide(bytes, record.DataStart + 17, record.DataEnd);
                if (!string.Equals(slicerName, name, StringComparison.Ordinal))
                    continue;
                string cacheName = ReadStylesWide(bytes, afterName, record.DataEnd).Value;
                foreach (var (sheetName, sheetPath) in _sheetNameToPath)
                {
                    string relsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
                    byte[]? relsBytes = _package.TryGetPart(relsPath);
                    if (relsBytes is null)
                        continue;
                    XDocument relsDoc = CommentPartEditing.LoadRelationships(relsBytes);
                    XElement relsRoot = relsDoc.Root!;
                    XNamespace relsNs = relsRoot.Name.Namespace;
                    string directory = sheetPath[..sheetPath.LastIndexOf('/')];
                    foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship"))
                    {
                        string target = rel.Attribute("Target")?.Value ?? string.Empty;
                        if (string.Equals(XlsxUpdater.NormalizePartTarget(directory, target), part, StringComparison.Ordinal))
                            return (part, cacheName, sheetName, sheetPath, rel.Attribute("Id")?.Value ?? string.Empty);
                    }
                }
                throw new InvalidDataException($"XlsbUpdater: slicer '{name}' has no host worksheet.");
            }
        }
        throw new KeyNotFoundException($"XlsbUpdater: slicer '{name}' was not found.");
    }

    private (string Part, string CacheName, string HostSheet, string SheetPath, string RelId) FindXlsbTimelinePart(string name)
    {
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/timelines/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            foreach (XmlElement element in UpdaterXmlUtils.Descendants(doc, "timeline"))
            {
                if (!string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), name, StringComparison.Ordinal))
                    continue;
                string cacheName = UpdaterXmlUtils.GetAttribute(element, "cache");
                foreach (var (sheetName, sheetPath) in _sheetNameToPath)
                {
                    string relsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
                    byte[]? relsBytes = _package.TryGetPart(relsPath);
                    if (relsBytes is null)
                        continue;
                    XDocument relsDoc = CommentPartEditing.LoadRelationships(relsBytes);
                    XElement relsRoot = relsDoc.Root!;
                    XNamespace relsNs = relsRoot.Name.Namespace;
                    string directory = sheetPath[..sheetPath.LastIndexOf('/')];
                    foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship"))
                    {
                        string target = rel.Attribute("Target")?.Value ?? string.Empty;
                        if (string.Equals(XlsxUpdater.NormalizePartTarget(directory, target), part, StringComparison.Ordinal))
                            return (part, cacheName, sheetName, sheetPath, rel.Attribute("Id")?.Value ?? string.Empty);
                    }
                }
                throw new InvalidDataException($"XlsbUpdater: timeline '{name}' has no host worksheet.");
            }
        }
        throw new KeyNotFoundException($"XlsbUpdater: timeline '{name}' was not found.");
    }

    private void UpdateXlsbDrawingFrames(string sheetPath, string oldName, string? newName)
    {
        string relsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
        byte[]? relsBytes = _package.TryGetPart(relsPath);
        if (relsBytes is null)
            return;
        XDocument relsDoc = CommentPartEditing.LoadRelationships(relsBytes);
        XElement relsRoot = relsDoc.Root!;
        XNamespace relsNs = relsRoot.Name.Namespace;
        string directory = sheetPath[..sheetPath.LastIndexOf('/')];
        string? drawingPart = null;
        foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship"))
        {
            string type = rel.Attribute("Type")?.Value ?? string.Empty;
            if (type.EndsWith("/drawing", StringComparison.Ordinal))
                drawingPart = XlsxUpdater.NormalizePartTarget(directory, rel.Attribute("Target")?.Value ?? string.Empty);
        }
        if (drawingPart is null || !_package.Contains(drawingPart))
            return;
        var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(drawingPart));
        bool changed = false;
        foreach (XmlElement anchor in UpdaterXmlUtils.Descendants(doc, "oneCellAnchor"))
        {
            XmlElement? cNvPr = UpdaterXmlUtils.Descendants(anchor, "cNvPr").FirstOrDefault();
            if (cNvPr is null || !string.Equals(UpdaterXmlUtils.GetAttribute(cNvPr, "name"), oldName, StringComparison.Ordinal))
                continue;
            if (newName is null)
            {
                anchor.ParentNode?.RemoveChild(anchor);
            }
            else
            {
                UpdaterXmlUtils.SetAttribute(cNvPr, "name", newName);
                foreach (XmlElement frame in UpdaterXmlUtils.Descendants(anchor, "slicer")
                    .Concat(UpdaterXmlUtils.Descendants(anchor, "timeslicer")))
                {
                    if (string.Equals(UpdaterXmlUtils.GetAttribute(frame, "name"), oldName, StringComparison.Ordinal))
                        UpdaterXmlUtils.SetAttribute(frame, "name", newName);
                }
            }
            changed = true;
        }
        if (changed)
            _package.SetPart(drawingPart, UpdaterXmlUtils.SaveDocument(doc));
    }

    private byte[] DropSheetFrtBlock(byte[] sheetBytes, int relRecordId, string relId)
    {
        var records = XlsbFormulaContext.ReadRecords(sheetBytes);
        int targetIndex = -1;
        for (int i = 0; i < records.Count; i++)
        {
            var record = records[i];
            if (record.Id != relRecordId || record.DataEnd - record.DataStart < 6)
                continue;
            ushort count = BinaryPrimitives.ReadUInt16LittleEndian(sheetBytes.AsSpan(record.DataStart + 4));
            string value = System.Text.Encoding.Unicode.GetString(sheetBytes, record.DataStart + 6, Math.Min(count * 2, record.DataEnd - record.DataStart - 6));
            if (string.Equals(value, relId, StringComparison.Ordinal))
            {
                targetIndex = i;
                break;
            }
        }
        if (targetIndex < 0)
            return sheetBytes;
        int start = targetIndex;
        while (start > 0 && records[start].Id != 0x23)
            start--;
        if (records[start].Id != 0x23)
            start = targetIndex;
        int end = targetIndex;
        while (end + 1 < records.Count && records[end].Id != 0x24)
            end++;
        using var output = new MemoryStream();
        for (int i = 0; i < records.Count; i++)
        {
            if (i >= start && i <= end)
                continue;
            var record = records[i];
            output.Write(sheetBytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
        }
        return output.ToArray();
    }

    private List<(string Id, string Target, string Type)> TypedRelationships(string relsPath)
    {
        var result = new List<(string, string, string)>();
        byte[]? bytes = _package.TryGetPart(relsPath);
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

    private void RemoveXlsbRelationship(string relsPath, string relId, Dictionary<string, byte[]> updates)
    {
        XDocument relsDoc = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
        XElement relsRoot = relsDoc.Root!;
        XNamespace relsNs = relsRoot.Name.Namespace;
        foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship").ToList())
        {
            if (string.Equals(rel.Attribute("Id")?.Value, relId, StringComparison.Ordinal))
                rel.Remove();
        }
        updates[relsPath] = UpdaterXmlUtils.SaveXDocument(relsDoc);
    }

    private void RemoveContentTypeOverrides(Dictionary<string, byte[]> updates, IEnumerable<string> removedParts)
    {
        const string contentTypesPath = "[Content_Types].xml";
        byte[]? contentTypes = updates.TryGetValue(contentTypesPath, out byte[]? pending) ? pending : _package.TryGetPart(contentTypesPath);
        if (contentTypes is null)
            return;
        using var stream = new MemoryStream(contentTypes);
        XDocument types = XDocument.Load(stream);
        XElement typesRoot = types.Root!;
        XNamespace typesNs = typesRoot.Name.Namespace;
        var names = new HashSet<string>(removedParts.Select(p => "/" + p), StringComparer.Ordinal);
        foreach (XElement element in typesRoot.Elements(typesNs + "Override").ToList())
        {
            if (names.Contains(element.Attribute("PartName")?.Value ?? string.Empty))
                element.Remove();
        }
        updates[contentTypesPath] = UpdaterXmlUtils.SaveXDocument(types);
    }

    /// <summary>Renames a slicer (display name) in its binary part and drawing frame.</summary>
    public void RenameSlicer(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);
        var found = FindXlsbSlicerPart(oldName);
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/slicers/[^/]+\.bin$", RegexOptions.CultureInvariant) || part == found.Part)
                continue;
            foreach (var record in XlsbFormulaContext.ReadRecords(_package.GetPart(part)))
            {
                if (record.Id == 0x43B && record.DataEnd - record.DataStart >= 21
                    && string.Equals(ReadStylesWide(_package.GetPart(part), record.DataStart + 17, record.DataEnd).Value, newName, StringComparison.Ordinal))
                {
                    throw new ArgumentException($"A slicer named '{newName}' already exists.", nameof(newName));
                }
            }
        }
        byte[] bytes = _package.GetPart(found.Part);
        using var rebuilt = new MemoryStream();
        foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
        {
            if (record.Id == 0x43B)
            {
                (string slicerName, int afterName) = ReadStylesWide(bytes, record.DataStart + 17, record.DataEnd);
                if (string.Equals(slicerName, oldName, StringComparison.Ordinal))
                {
                    byte[] payload = new byte[17 + 4 + newName.Length * 2 + (record.DataEnd - afterName)];
                    Array.Copy(bytes, record.DataStart, payload, 0, 17);
                    WideBytes(newName).CopyTo(payload.AsSpan(17));
                    Array.Copy(bytes, afterName, payload, 17 + 4 + newName.Length * 2, record.DataEnd - afterName);
                    byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x43B, payload);
                    rebuilt.Write(recordBytes, 0, recordBytes.Length);
                    continue;
                }
            }
            rebuilt.Write(bytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
        }
        _package.SetPart(found.Part, rebuilt.ToArray());
        UpdateXlsbDrawingFrames(found.SheetPath, oldName, newName);
    }

    /// <summary>Renames a timeline (display name) in its part and drawing frame.</summary>
    public void RenameTimeline(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);
        var found = FindXlsbTimelinePart(oldName);
        foreach (string part in _package.PartNames)
        {
            if (part == found.Part || !Regex.IsMatch(part, @"^xl/timelines/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            foreach (XmlElement element in UpdaterXmlUtils.Descendants(doc, "timeline"))
            {
                if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), newName, StringComparison.Ordinal))
                    throw new ArgumentException($"A timeline named '{newName}' already exists.", nameof(newName));
            }
        }
        var partDoc = UpdaterXmlUtils.LoadDocument(_package.GetPart(found.Part));
        foreach (XmlElement element in UpdaterXmlUtils.Descendants(partDoc, "timeline"))
        {
            if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), oldName, StringComparison.Ordinal))
                UpdaterXmlUtils.SetAttribute(element, "name", newName);
        }
        _package.SetPart(found.Part, UpdaterXmlUtils.SaveDocument(partDoc));
        UpdateXlsbDrawingFrames(found.SheetPath, oldName, newName);
    }

    /// <summary>Removes a slicer: binary part entry, cache part, drawing frame, FRT blocks, relationships and cache defined name.</summary>
    public void RemoveSlicer(string name)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        var found = FindXlsbSlicerPart(name);

        string? cachePart = null;
        string? cacheRelId = null;
        {
            var wbRels = TypedRelationships("xl/_rels/workbook.bin.rels");
            foreach (var (id, target, type) in wbRels)
            {
                if (!type.EndsWith("/slicerCache", StringComparison.Ordinal))
                    continue;
                string candidate = XlsxUpdater.NormalizePartTarget("xl", target);
                if (!_package.Contains(candidate))
                    continue;
                byte[] bytes = _package.GetPart(candidate);
                foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
                {
                    if (record.Id == 0x435 && record.DataEnd - record.DataStart >= 4
                        && string.Equals(ReadStylesWide(bytes, record.DataStart, record.DataEnd).Value, found.CacheName, StringComparison.Ordinal))
                    {
                        cachePart = candidate;
                        cacheRelId = id;
                    }
                }
            }
        }

        var updates = new Dictionary<string, byte[]>();
        var removedParts = new List<string>();
        byte[] partBytes = _package.GetPart(found.Part);
        using (var rebuilt = new MemoryStream())
        {
            bool inTargetSlicer = false;
            foreach (var record in XlsbFormulaContext.ReadRecords(partBytes))
            {
                if (record.Id == 0x43B)
                {
                    string slicerName = ReadStylesWide(partBytes, record.DataStart + 17, record.DataEnd).Value;
                    inTargetSlicer = string.Equals(slicerName, name, StringComparison.Ordinal);
                    if (inTargetSlicer)
                        continue;
                }
                else if (record.Id == 0x43C && inTargetSlicer)
                {
                    inTargetSlicer = false;
                    continue;
                }
                rebuilt.Write(partBytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
            byte[] rebuiltBytes = rebuilt.ToArray();
            bool anyLeft = XlsbFormulaContext.ReadRecords(rebuiltBytes).Any(r => r.Id == 0x43B);
            if (anyLeft)
            {
                updates[found.Part] = rebuiltBytes;
            }
            else
            {
                removedParts.Add(found.Part);
                string partRels = CommentPartEditing.RelationshipsPathFor(found.Part);
                if (_package.Contains(partRels))
                    removedParts.Add(partRels);
                RemoveXlsbRelationship(CommentPartEditing.RelationshipsPathFor(found.SheetPath), found.RelId, updates);
                byte[] sheetBytes = _package.GetPart(found.SheetPath);
                updates[found.SheetPath] = DropSheetFrtBlock(sheetBytes, 0x439, found.RelId);
            }
        }

        if (cachePart is not null)
        {
            removedParts.Add(cachePart);
            string cacheRels = CommentPartEditing.RelationshipsPathFor(cachePart);
            if (_package.Contains(cacheRels))
                removedParts.Add(cacheRels);
            if (cacheRelId is not null)
            {
                RemoveXlsbRelationship("xl/_rels/workbook.bin.rels", cacheRelId, updates);
                byte[] workbook = _package.GetPart("xl/workbook.bin");
                using var rebuiltWb = new MemoryStream();
                foreach (var record in XlsbFormulaContext.ReadRecords(workbook))
                {
                    if (record.Id == 0x81C && record.DataEnd - record.DataStart >= 6)
                    {
                        ushort count = BinaryPrimitives.ReadUInt16LittleEndian(workbook.AsSpan(record.DataStart + 4));
                        string value = System.Text.Encoding.Unicode.GetString(workbook, record.DataStart + 6, Math.Min(count * 2, record.DataEnd - record.DataStart - 6));
                        if (string.Equals(value, cacheRelId, StringComparison.Ordinal))
                            continue;
                    }
                    rebuiltWb.Write(workbook, record.HeaderStart, record.DataEnd - record.HeaderStart);
                }
                updates["xl/workbook.bin"] = rebuiltWb.ToArray();
            }
        }

        UpdateXlsbDrawingFrames(found.SheetPath, name, newName: null);
        RemoveDefinedName(found.CacheName);
        RemoveContentTypeOverrides(updates, removedParts);
        InvalidateCalculation(updates, removedParts);
        ApplyParts(updates, removedParts);
    }

    /// <summary>Removes a timeline: XML part, cache part, drawing frame, FRT blocks, relationships and cache defined name.</summary>
    public void RemoveTimeline(string name)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        var found = FindXlsbTimelinePart(name);

        string? cachePart = null;
        string? cacheRelId = null;
        {
            var wbRels = TypedRelationships("xl/_rels/workbook.bin.rels");
            foreach (var (id, target, type) in wbRels)
            {
                if (!type.EndsWith("/timelineCache", StringComparison.Ordinal))
                    continue;
                string candidate = XlsxUpdater.NormalizePartTarget("xl", target);
                if (!_package.Contains(candidate))
                    continue;
                var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(candidate));
                XmlElement? root = doc.DocumentElement;
                if (root is not null && string.Equals(UpdaterXmlUtils.GetAttribute(root, "name"), found.CacheName, StringComparison.Ordinal))
                {
                    cachePart = candidate;
                    cacheRelId = id;
                }
            }
        }

        var updates = new Dictionary<string, byte[]>();
        var removedParts = new List<string> { found.Part };
        string partRels = CommentPartEditing.RelationshipsPathFor(found.Part);
        if (_package.Contains(partRels))
            removedParts.Add(partRels);
        if (cachePart is not null)
        {
            removedParts.Add(cachePart);
            string cacheRels = CommentPartEditing.RelationshipsPathFor(cachePart);
            if (_package.Contains(cacheRels))
                removedParts.Add(cacheRels);
            if (cacheRelId is not null)
            {
                RemoveXlsbRelationship("xl/_rels/workbook.bin.rels", cacheRelId, updates);
                byte[] workbook = _package.GetPart("xl/workbook.bin");
                using var rebuiltWb = new MemoryStream();
                var wbRecords = XlsbFormulaContext.ReadRecords(workbook);
                for (int i = 0; i < wbRecords.Count; i++)
                {
                    var record = wbRecords[i];
                    if (record.Id == 0x825 && record.DataEnd - record.DataStart >= 6)
                    {
                        ushort count = BinaryPrimitives.ReadUInt16LittleEndian(workbook.AsSpan(record.DataStart + 4));
                        string value = System.Text.Encoding.Unicode.GetString(workbook, record.DataStart + 6, Math.Min(count * 2, record.DataEnd - record.DataStart - 6));
                        if (string.Equals(value, cacheRelId, StringComparison.Ordinal))
                        {
                            if (i + 1 < wbRecords.Count && wbRecords[i + 1].Id == 0x826)
                                i++;
                            continue;
                        }
                    }
                    rebuiltWb.Write(workbook, record.HeaderStart, record.DataEnd - record.HeaderStart);
                }
                updates["xl/workbook.bin"] = rebuiltWb.ToArray();
            }
        }

        RemoveXlsbRelationship(CommentPartEditing.RelationshipsPathFor(found.SheetPath), found.RelId, updates);
        byte[] sheetBytes = _package.GetPart(found.SheetPath);
        updates[found.SheetPath] = DropSheetFrtBlock(sheetBytes, 0x829, found.RelId);

        UpdateXlsbDrawingFrames(found.SheetPath, name, newName: null);
        RemoveDefinedName(found.CacheName);
        RemoveContentTypeOverrides(updates, removedParts);
        InvalidateCalculation(updates, removedParts);
        ApplyParts(updates, removedParts);
    }

    /// <summary>Sets a slicer's caption in its binary part (the caption wide string of its BrtSlicer record).</summary>
    public void SetSlicerCaption(string name, string caption)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(caption);
        var found = FindXlsbSlicerPart(name);
        byte[] bytes = _package.GetPart(found.Part);
        using var rebuilt = new MemoryStream();
        foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
        {
            if (record.Id == 0x43B)
            {
                (string slicerName, int afterName) = ReadStylesWide(bytes, record.DataStart + 17, record.DataEnd);
                if (string.Equals(slicerName, name, StringComparison.Ordinal))
                {
                    (string _, int afterCache) = ReadStylesWide(bytes, afterName, record.DataEnd);
                    byte[] payload = new byte[afterCache - record.DataStart + 4 + caption.Length * 2];
                    Array.Copy(bytes, record.DataStart, payload, 0, afterCache - record.DataStart);
                    WideBytes(caption).CopyTo(payload.AsSpan(afterCache - record.DataStart));
                    byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x43B, payload);
                    rebuilt.Write(recordBytes, 0, recordBytes.Length);
                    continue;
                }
            }
            rebuilt.Write(bytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
        }
        _package.SetPart(found.Part, rebuilt.ToArray());
    }

    /// <summary>Sets a pivot slicer's selected shared-cache item indexes in its cache part (BrtSlicerCacheDef items).</summary>
    public void SetPivotSlicerSelection(string name, IReadOnlyList<int> selectedIndexes)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(selectedIndexes);
        var found = FindXlsbSlicerPart(name);
        var selected = new HashSet<int>(selectedIndexes);
        foreach (string part in TypedRelationships("xl/_rels/workbook.bin.rels")
            .Where(r => r.Type.EndsWith("/slicerCache", StringComparison.Ordinal))
            .Select(r => XlsxUpdater.NormalizePartTarget("xl", r.Target)))
        {
            if (!_package.Contains(part))
                continue;
            byte[] bytes = _package.GetPart(part);
            string? cacheName = null;
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id == 0x435 && record.DataEnd - record.DataStart >= 4)
                    cacheName = ReadStylesWide(bytes, record.DataStart, record.DataEnd).Value;
            }
            if (!string.Equals(cacheName, found.CacheName, StringComparison.Ordinal))
                continue;
            using var rebuilt = new MemoryStream();
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id == 0x44E && record.DataEnd - record.DataStart >= 4)
                {
                    uint itemCount = BitConverter.ToUInt32(bytes, record.DataStart);
                    byte[] payload = new byte[4 + itemCount * 5];
                    BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(0), itemCount);
                    for (uint i = 0; i < itemCount; i++)
                    {
                        int offset = record.DataStart + 4 + (int)i * 5;
                        if (offset + 5 > record.DataEnd)
                            break;
                        Array.Copy(bytes, offset, payload, 4 + (int)i * 5, 5);
                        int itemIndex = (int)BitConverter.ToUInt32(bytes, offset);
                        payload[4 + (int)i * 5 + 4] = selected.Contains(itemIndex) ? (byte)1 : (byte)0;
                    }
                    byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x44E, payload);
                    rebuilt.Write(recordBytes, 0, recordBytes.Length);
                }
                else
                {
                    rebuilt.Write(bytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
                }
            }
            _package.SetPart(part, rebuilt.ToArray());
            return;
        }
        throw new InvalidDataException($"XlsbUpdater: slicer cache '{found.CacheName}' was not found.");
    }

    /// <summary>Sets a timeline's caption in its part.</summary>
    public void SetTimelineCaption(string name, string caption)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(caption);
        var found = FindXlsbTimelinePart(name);
        var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(found.Part));
        foreach (XmlElement element in UpdaterXmlUtils.Descendants(doc, "timeline"))
        {
            if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), name, StringComparison.Ordinal))
                UpdaterXmlUtils.SetAttribute(element, "caption", caption);
        }
        _package.SetPart(found.Part, UpdaterXmlUtils.SaveDocument(doc));
    }

    /// <summary>Sets a timeline cache's bounds (null bounds are left unchanged).</summary>
    public void SetTimelineBounds(string name, DateTime? start, DateTime? end)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        var found = FindXlsbTimelinePart(name);
        string Format(DateTime value) => value.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/timelineCaches/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(doc, "timelineCacheDefinition");
            if (root is null || !string.Equals(UpdaterXmlUtils.GetAttribute(root, "name"), found.CacheName, StringComparison.Ordinal))
                continue;
            XmlElement? bounds = UpdaterXmlUtils.Descendants(root, "bounds").FirstOrDefault();
            if (bounds is null)
                throw new InvalidDataException($"XlsbUpdater: timeline cache '{found.CacheName}' has no bounds element.");
            if (start is { } s)
                UpdaterXmlUtils.SetAttribute(bounds, "startDate", Format(s));
            if (end is { } e)
                UpdaterXmlUtils.SetAttribute(bounds, "endDate", Format(e));
            _package.SetPart(part, UpdaterXmlUtils.SaveDocument(doc));
            return;
        }
        throw new InvalidDataException($"XlsbUpdater: timeline cache '{found.CacheName}' was not found.");
    }

    /// <summary>Sets a chart's title text (null clears it).</summary>
    public void SetChartTitle(string chartName, string? title)
    {
        ThrowIfDisposed();
        ChartEditing.SetChartTitle(_package, _sheetNameToPath, chartName, title);
    }

    /// <summary>Sets one series formula of a chart ("values", "categories", "xvalues", "yvalues" or "title").</summary>
    public void SetChartSeriesFormula(string chartName, int seriesIndex, string kind, string formula)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(formula);
        ChartEditing.SetSeriesFormula(_package, _sheetNameToPath, chartName, seriesIndex, kind, formula);
    }

    /// <summary>Sets a series' literal title text.</summary>
    public void SetChartSeriesTitle(string chartName, int seriesIndex, string text)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(text);
        ChartEditing.SetSeriesTitleText(_package, _sheetNameToPath, chartName, seriesIndex, text);
    }

    /// <summary>
    /// Removes a chart: its part, drawing frame, drawing relationship and
    /// content-type override.
    /// </summary>
    public void RemoveChart(string chartName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(chartName);
        var located = ChartEditing.FindChart(_package, _sheetNameToPath, chartName);
        var removedParts = new List<string> { located.ChartPart };
        string chartRels = CommentPartEditing.RelationshipsPathFor(located.ChartPart);
        if (_package.Contains(chartRels))
            removedParts.Add(chartRels);

        var updates = new Dictionary<string, byte[]>();
        string drawingDirectory = located.DrawingPart[..located.DrawingPart.LastIndexOf('/')];
        string drawingFile = located.DrawingPart[(located.DrawingPart.LastIndexOf('/') + 1)..];
        string drawingRelsPath = $"{drawingDirectory}/_rels/{drawingFile}.rels";
        XDocument drawingRels = CommentPartEditing.LoadRelationships(_package.GetPart(drawingRelsPath));
        XElement drawingRelsRoot = drawingRels.Root!;
        XNamespace drawingRelsNs = drawingRelsRoot.Name.Namespace;
        foreach (XElement rel in drawingRelsRoot.Elements(drawingRelsNs + "Relationship").ToList())
        {
            string target = rel.Attribute("Target")?.Value ?? string.Empty;
            if (string.Equals(XlsxUpdater.NormalizePartTarget(drawingDirectory, target), located.ChartPart, StringComparison.Ordinal))
                rel.Remove();
        }
        updates[drawingRelsPath] = UpdaterXmlUtils.SaveXDocument(drawingRels);

        ChartEditing.RemoveChartFrame(_package, located, chartName);
        RemoveContentTypeOverrides(updates, removedParts);
        InvalidateCalculation(updates, removedParts);
        ApplyParts(updates, removedParts);
    }

    /// <summary>
    /// Surgical pivot value patch: rewrites the data field records
    /// (function, caption, number format) of an existing pivot table and
    /// writes the recomputed data cells, leaving the layout untouched.
    /// </summary>
    internal void PatchPivotValues(string pivotName, IReadOnlyList<PivotValueInfo> values,
        IReadOnlyDictionary<string, object?> cells)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(values);
        ArgumentNullException.ThrowIfNull(cells);
        string? pivotPart = null;
        string? hostSheet = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.bin$", RegexOptions.CultureInvariant))
                continue;
            byte[] bytes = _package.GetPart(part);
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id != 0x118 || record.DataEnd - record.DataStart < 36)
                    continue;
                uint count = BitConverter.ToUInt32(bytes, record.DataStart + 32);
                int available = (record.DataEnd - record.DataStart - 36) / 2;
                string name = System.Text.Encoding.Unicode.GetString(bytes, record.DataStart + 36, (int)Math.Min(count, (uint)available) * 2);
                if (string.Equals(name, pivotName, StringComparison.Ordinal))
                    pivotPart = part;
            }
            if (pivotPart is not null)
                break;
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsbUpdater: pivot table '{pivotName}' was not found.");

        foreach (var (sheetName, sheetPath) in _sheetNameToPath)
        {
            string relsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
            byte[]? relsBytes = _package.TryGetPart(relsPath);
            if (relsBytes is null)
                continue;
            XDocument relsDoc = CommentPartEditing.LoadRelationships(relsBytes);
            XElement relsRoot = relsDoc.Root!;
            XNamespace relsNs = relsRoot.Name.Namespace;
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship"))
            {
                string target = rel.Attribute("Target")?.Value ?? string.Empty;
                if (string.Equals(XlsxUpdater.NormalizePartTarget(directory, target), pivotPart, StringComparison.Ordinal))
                {
                    hostSheet = sheetName;
                    break;
                }
            }
            if (hostSheet is not null)
                break;
        }
        if (hostSheet is null)
            throw new InvalidDataException($"XlsbUpdater: pivot table '{pivotName}' has no host worksheet.");

        byte[] stylesData = _package.GetPart(_stylesPath!);
        int?[] formatIds = new int?[values.Count];
        for (int i = 0; i < values.Count; i++)
        {
            if (values[i].NumberFormat is { } format)
                formatIds[i] = RegisterXlsbNumberFormat(stylesData, format, out stylesData);
        }
        _package.SetPart(_stylesPath!, stylesData);

        string[] subtotalCodes = ["sum", "count", "average", "max", "min"];
        byte[] tableBytes = _package.GetPart(pivotPart);
        using var rebuilt = new MemoryStream();
        int dataFieldIndex = 0;
        foreach (var record in XlsbFormulaContext.ReadRecords(tableBytes))
        {
            if (record.Id == 0x125)
            {
                if (dataFieldIndex >= values.Count)
                    throw new InvalidDataException($"XlsbUpdater: pivot '{pivotName}' data field count changed; surgical patching requires the same count.");
                PivotValueInfo value = values[dataFieldIndex];
                int payloadLength = record.DataEnd - record.DataStart;
                byte[] payload = new byte[value.Caption is null ? payloadLength : 25 + 4 + value.Caption.Length * 2];
                Array.Copy(tableBytes, record.DataStart, payload, 0, Math.Min(25, payloadLength));
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(0), (uint)value.FieldIndex);
                int code = Array.IndexOf(subtotalCodes, value.Function);
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(4), (uint)(code < 0 ? 0 : code));
                BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(20), (uint)(formatIds[dataFieldIndex] ?? 0));
                if (payloadLength > 24)
                    payload[24] = tableBytes[record.DataStart + 24];
                if (value.Caption is not null)
                {
                    byte[] wide = WideBytes(value.Caption);
                    wide.CopyTo(payload.AsSpan(25));
                }
                else if (payloadLength > 25)
                {
                    Array.Copy(tableBytes, record.DataStart + 25, payload, 25, Math.Min(payload.Length - 25, payloadLength - 25));
                }
                byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0x125, payload);
                rebuilt.Write(recordBytes, 0, recordBytes.Length);
                dataFieldIndex++;
            }
            else
            {
                rebuilt.Write(tableBytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
        }
        if (dataFieldIndex != values.Count)
            throw new InvalidDataException($"XlsbUpdater: pivot '{pivotName}' data field count changed; surgical patching requires the same count.");
        _package.SetPart(pivotPart, rebuilt.ToArray());
        UpdateCells(hostSheet, cells);
    }

    /// <summary>
    /// Removes a pivot table: its part (and its cache part and workbook cache
    /// entry when no other pivot uses the cache), the sheet/workbook
    /// relationships and content-type overrides, and clears the rendered
    /// pivot range. Pivots referenced by slicer caches are refused.
    /// </summary>
    public void RemovePivotTable(string pivotName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(pivotName);

        string? pivotPart = null;
        int cacheId = -1;
        (int FirstRow, int LastRow, int FirstColumn, int LastColumn)? bounds = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.bin$", RegexOptions.CultureInvariant))
                continue;
            byte[] bytes = _package.GetPart(part);
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id == 0x118 && record.DataEnd - record.DataStart >= 32)
                {
                    int id = (int)BitConverter.ToUInt32(bytes, record.DataStart + 28);
                    uint count = BitConverter.ToUInt32(bytes, record.DataStart + 32);
                    int available = (record.DataEnd - record.DataStart - 36) / 2;
                    string name = System.Text.Encoding.Unicode.GetString(bytes, record.DataStart + 36, (int)Math.Min(count, (uint)available) * 2);
                    if (string.Equals(name, pivotName, StringComparison.Ordinal))
                    {
                        pivotPart = part;
                        cacheId = id;
                    }
                }
                else if (record.Id == 0x13A && record.DataEnd - record.DataStart >= 16 && pivotPart == part)
                {
                    bounds = (
                        (int)BitConverter.ToUInt32(bytes, record.DataStart),
                        (int)BitConverter.ToUInt32(bytes, record.DataStart + 4),
                        (int)BitConverter.ToUInt32(bytes, record.DataStart + 8),
                        (int)BitConverter.ToUInt32(bytes, record.DataStart + 12));
                }
            }
            if (pivotPart is not null)
                break;
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsbUpdater: pivot table '{pivotName}' was not found.");

        byte[] pivotNameBytes = System.Text.Encoding.Unicode.GetBytes(pivotName);
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/slicerCaches/[^/]+\.bin$", RegexOptions.CultureInvariant))
                continue;
            byte[] bytes = _package.GetPart(part);
            if (bytes.AsSpan().IndexOf(pivotNameBytes) >= 0)
            {
                throw new UnsupportedFeatureException(
                    $"XlsbUpdater: pivot table '{pivotName}' is referenced by a slicer cache; removing it is not supported yet");
            }
        }

        var removedParts = new List<string> { pivotPart };
        string pivotRelsPath = CommentPartEditing.RelationshipsPathFor(pivotPart);
        if (_package.Contains(pivotRelsPath))
            removedParts.Add(pivotRelsPath);
        var updates = new Dictionary<string, byte[]>();

        bool cacheStillUsed = false;
        foreach (string part in _package.PartNames)
        {
            if (part == pivotPart || !Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.bin$", RegexOptions.CultureInvariant))
                continue;
            byte[] bytes = _package.GetPart(part);
            foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
            {
                if (record.Id == 0x118 && record.DataEnd - record.DataStart >= 32
                    && (int)BitConverter.ToUInt32(bytes, record.DataStart + 28) == cacheId)
                {
                    cacheStillUsed = true;
                }
            }
        }

        // Workbook cache entry + cache part (when unused afterwards).
        if (!cacheStillUsed && cacheId >= 0)
        {
            byte[] workbook = _package.GetPart("xl/workbook.bin");
            var wbRecords = XlsbFormulaContext.ReadRecords(workbook);
            string? cachePart = null;
            using (var wbRelsStream = new MemoryStream(_package.GetPart("xl/_rels/workbook.bin.rels"), writable: false))
            {
                XDocument wbRels = XDocument.Load(wbRelsStream);
                XElement wbRelsRoot = wbRels.Root!;
                XNamespace wbRelsNs = wbRelsRoot.Name.Namespace;
                foreach (var record in wbRecords)
                {
                    if (record.Id != 0x182 || record.DataEnd - record.DataStart < 8
                        || (int)BitConverter.ToUInt32(workbook, record.DataStart) != cacheId)
                    {
                        continue;
                    }
                    uint count = BitConverter.ToUInt32(workbook, record.DataStart + 4);
                    int available = (record.DataEnd - record.DataStart - 8) / 2;
                    string relId = System.Text.Encoding.Unicode.GetString(workbook, record.DataStart + 8, (int)Math.Min(count, (uint)available) * 2);
                    foreach (XElement rel in wbRelsRoot.Elements(wbRelsNs + "Relationship").ToList())
                    {
                        if (string.Equals(rel.Attribute("Id")?.Value, relId, StringComparison.Ordinal))
                        {
                            cachePart = XlsxUpdater.NormalizePartTarget("xl", rel.Attribute("Target")?.Value ?? string.Empty);
                            rel.Remove();
                        }
                    }
                }
                updates["xl/_rels/workbook.bin.rels"] = UpdaterXmlUtils.SaveXDocument(wbRels);
            }
            using var rebuilt = new MemoryStream();
            for (int i = 0; i < wbRecords.Count; i++)
            {
                var record = wbRecords[i];
                if (record.Id == 0x182 && record.DataEnd - record.DataStart >= 4
                    && (int)BitConverter.ToUInt32(workbook, record.DataStart) == cacheId)
                {
                    if (i + 1 < wbRecords.Count && wbRecords[i + 1].Id == 0x183)
                        i++;
                    continue;
                }
                rebuilt.Write(workbook, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
            updates["xl/workbook.bin"] = rebuilt.ToArray();
            if (cachePart is not null && _package.Contains(cachePart))
                removedParts.Add(cachePart);
        }

        // Host sheet relationship.
        string? hostSheet = null;
        foreach (var (sheetName, sheetPath) in _sheetNameToPath)
        {
            string relsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
            byte[]? relsBytes = _package.TryGetPart(relsPath);
            if (relsBytes is null)
                continue;
            XDocument rels = CommentPartEditing.LoadRelationships(relsBytes);
            XElement relsRoot = rels.Root!;
            XNamespace relsNs = relsRoot.Name.Namespace;
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            bool changed = false;
            foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship").ToList())
            {
                string target = rel.Attribute("Target")?.Value ?? string.Empty;
                if (string.Equals(XlsxUpdater.NormalizePartTarget(directory, target), pivotPart, StringComparison.Ordinal))
                {
                    rel.Remove();
                    hostSheet = sheetName;
                    changed = true;
                }
            }
            if (changed)
            {
                updates[relsPath] = UpdaterXmlUtils.SaveXDocument(rels);
                break;
            }
        }

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        XElement typesRoot = types.Root!;
        XNamespace typesNs = typesRoot.Name.Namespace;
        var removedNames = new HashSet<string>(removedParts.Select(p => "/" + p), StringComparer.Ordinal);
        foreach (XElement element in typesRoot.Elements(typesNs + "Override").ToList())
        {
            if (removedNames.Contains(element.Attribute("PartName")?.Value ?? string.Empty))
                element.Remove();
        }
        updates["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types);

        InvalidateCalculation(updates, removedParts);
        ApplyParts(updates, removedParts);

        if (hostSheet is not null && bounds is { } range)
        {
            long cellCount = (long)(range.LastRow - range.FirstRow + 1) * (range.LastColumn - range.FirstColumn + 1);
            if (cellCount > 1_000_000)
                throw new InvalidDataException("XlsbUpdater: pivot location is too large to clear.");
            var cleared = new Dictionary<string, object?>();
            for (int r = range.FirstRow; r <= range.LastRow; r++)
            {
                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                    cleared[$"{UpdaterXmlUtils.ColumnToLetters(c)}{r + 1}"] = null;
            }
            UpdateCells(hostSheet, cleared);
        }
    }

    private void ThrowIfDisposed()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
    }
}
