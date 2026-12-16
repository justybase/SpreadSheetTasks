using System.Data;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace SpreadSheetTasks;

/// <summary>
/// Replaces the cell data of an existing XLSX worksheet while preserving the
/// workbook package, worksheet metadata, styles and other sheets.
/// </summary>
public sealed class XlsxUpdater : IDisposable
{
    // Keep small imports in memory; staging them to disk only pays off above this measured break-even range.
    private const int ReaderInMemoryRowLimit = 4_096;

    private readonly record struct StreamedSheetData(int DataRowCount, int TotalRowCount, int LastColumnIndex);

    private readonly record struct SharedStringsCheckpoint(
        SharedStringsState? State,
        int ValueCount,
        int TotalCount,
        int CommittedValueCount,
        bool Dirty);

    private readonly record struct XmlReplacement(
        int Start,
        int Length,
        string? PrefixText,
        string? FilePath,
        string? SuffixText);

    private sealed class SharedStringsState
    {
        internal string Xml { get; set; } = string.Empty;
        internal List<string> Values { get; } = [];
        internal Dictionary<string, int> Index { get; } = new(StringComparer.Ordinal);
        internal int TotalCount { get; set; }
        internal int CommittedValueCount { get; set; }
        internal bool Dirty { get; set; }
    }

    private readonly UpdaterPackage _package;
    private readonly string _sourcePath;
    private readonly Dictionary<string, string> _sheetNameToPath = new(StringComparer.Ordinal);
    private readonly List<string> _sheetNames = [];
    private readonly List<string> _pivotCachePaths = [];
    private readonly List<string> _pivotTablePaths = [];
    private readonly Dictionary<string, string> _relationshipTargets = new(StringComparer.Ordinal);
    private readonly HashSet<string> _chartsheetNames = new(StringComparer.Ordinal);
    private string? _sharedStringsPath;
    private string? _stylesPath;
    private SharedStringsState? _sharedStrings;
    private bool _uses1904DateSystem;
    private bool _disposed;

    /// <summary>Opens an existing XLSX or macro-enabled XLSM file for in-memory updates (a contained VBA project is preserved byte-for-byte).</summary>
    public XlsxUpdater(string inputPath)
    {
        ArgumentNullException.ThrowIfNull(inputPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(inputPath);

        _sourcePath = Path.GetFullPath(inputPath);
        UpdaterPackage.EnsureExtensionAny(_sourcePath, nameof(XlsxUpdater), ".xlsx", ".xlsm");
        _package = UpdaterPackage.Load(_sourcePath);

        if (_package.Contains("xl/workbook.bin"))
        {
            _package.Dispose();
            throw new InvalidDataException("The supplied file is XLSB. Use XlsbUpdater for .xlsb files.");
        }
        if (!_package.Contains("xl/workbook.xml"))
        {
            _package.Dispose();
            throw new InvalidDataException("The supplied file is not a valid XLSX workbook (xl/workbook.xml is missing).");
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

    /// <summary>
    /// Saves the updated workbook. When no path is supplied, the source file is
    /// replaced safely through a temporary file.
    /// </summary>
    public void Save(string? outputPath = null)
    {
        ThrowIfDisposed();
        if (outputPath is not null)
        {
            string fullOutputPath = Path.GetFullPath(outputPath);
            UpdaterPackage.EnsureExtensionAny(fullOutputPath, nameof(XlsxUpdater), ".xlsx", ".xlsm");
            EnsureMacroExtensionMatches(fullOutputPath);
        }
        _package.Save(outputPath);
    }

    private void EnsureMacroExtensionMatches(string outputPath)
    {
        // Saving a VBA-bearing package as .xlsx would silently strip its
        // macros in Excel; an empty macro-enabled workbook (Excel-native
        // .xlsm without a vbaProject part) may save to either extension.
        bool hasVbaProject = _package.Contains("xl/vbaProject.bin");
        string extension = Path.GetExtension(outputPath);
        if (hasVbaProject && !string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase))
        {
            throw new NotSupportedException(
                $"XlsxUpdater: a workbook with a VBA project must be saved as '.xlsm'; received '{extension}'.");
        }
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
            throw new KeyNotFoundException($"XlsxUpdater: worksheet '{sheetName}' was not found.");

        byte[] originalBytes = _package.GetPart(sheetPath);
        string originalXml = Encoding.UTF8.GetString(originalBytes);

        EnsureSharedStringsLoaded();
        if (_sharedStrings is not null)
            _sharedStrings.TotalCount = Math.Max(0, _sharedStrings.TotalCount - CountSharedStringReferences(originalXml));

        Dictionary<int, int> dataStyles = [];
        Dictionary<int, int> headerStyles = [];
        int? dateStyle = null;
        if (options?.StyleFallback != ReplaceSheetDataStyleFallback.General)
        {
            (dataStyles, headerStyles) = CollectExistingStyles(originalXml);
            dateStyle = FindDateStyleIndex();
        }

        string sheetData = BuildSheetData(data, dataStyles, headerStyles, dateStyle, out string elementPrefix);
        string updatedXml = PatchWorksheetXml(originalXml, sheetData, data.TotalRowCount, data.LastColumnIndex, elementPrefix);
        _package.SetPart(sheetPath, Encoding.UTF8.GetBytes(updatedXml));

        CommitSharedStrings();

        string dimension = data.TotalRowCount > 0 && data.LastColumnIndex >= 0
            ? $"A1:{UpdaterXmlUtils.ColumnToLetters(data.LastColumnIndex)}{data.TotalRowCount}"
            : "A1";
        HashSet<string> affectedCacheIds = UpdatePivotCaches(sheetName, dimension, data.DataRowCount);
        UpdatePivotTables(affectedCacheIds);
    }

    private void ReplaceSheetDataFromReaderCore(string sheetName, IDataReader reader, ReplaceSheetDataOptions? options)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        UpdaterRows.ValidateHeaders(options?.Headers);

        if (!_sheetNameToPath.TryGetValue(sheetName, out string? sheetPath))
            throw new KeyNotFoundException($"XlsxUpdater: worksheet '{sheetName}' was not found.");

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
        string originalXml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));
        EnsureSharedStringsLoaded();
        SharedStringsCheckpoint checkpoint = CaptureSharedStringsCheckpoint();

        string rowsPath = CreateTemporaryPath(".sheet-data");
        string? updatedSheetPath = CreateTemporaryPath(".worksheet");
        bool worksheetStaged = false;
        StreamedSheetData data = default;
        try
        {
            if (_sharedStrings is not null)
                _sharedStrings.TotalCount = Math.Max(0, _sharedStrings.TotalCount - CountSharedStringReferences(originalXml));

            Dictionary<int, int> dataStyles = [];
            Dictionary<int, int> headerStyles = [];
            int? dateStyle = null;
            if (options?.StyleFallback != ReplaceSheetDataStyleFallback.General)
            {
                (dataStyles, headerStyles) = CollectExistingStyles(originalXml);
                dateStyle = FindDateStyleIndex();
            }

            Match sheetDataOpen = UpdaterXmlUtils.FindStartTag(originalXml, "sheetData");
            string prefix = UpdaterXmlUtils.PrefixFromTag(sheetDataOpen);
            data = WriteSheetDataFile(
                reader, initialRows, options?.Headers, dataStyles, headerStyles, dateStyle, prefix, rowsPath);
            PatchWorksheetXmlToFile(originalXml, rowsPath, updatedSheetPath, data);

            _package.SetPartFromFile(sheetPath, updatedSheetPath);
            worksheetStaged = true;
            updatedSheetPath = null;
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
        }

        CommitSharedStrings();

        string dimension = data.TotalRowCount > 0 && data.LastColumnIndex >= 0
            ? $"A1:{UpdaterXmlUtils.ColumnToLetters(data.LastColumnIndex)}{data.TotalRowCount}"
            : "A1";
        HashSet<string> affectedCacheIds = UpdatePivotCaches(sheetName, dimension, data.DataRowCount);
        UpdatePivotTables(affectedCacheIds);
    }

    /// <summary>
    /// Sets sparse cell values on a worksheet, preserving styles, notes and
    /// untouched cell XML. <paramref name="styles"/> maps addresses to cell XF
    /// indexes; an address only in <paramref name="styles"/> keeps its value
    /// (or becomes a styled blank). A null value clears the cell. Edits into
    /// merged ranges (other than their top-left cell) and into array/shared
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
            throw new KeyNotFoundException($"XlsxUpdater: worksheet '{sheetName}' was not found.");

        var (coords, values, targets) = UpdaterRows.NormalizeCellEdits(
            cells, styles, "duplicate cell reference: {ref}");
        if (targets.Count == 0)
            return;

        string originalXml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));
        EnsureSharedStringsLoaded();
        SharedStringsCheckpoint checkpoint = CaptureSharedStringsCheckpoint();
        try
        {
            var scan = ScanSheetCells(originalXml, targets.Keys);

            // Merged-cell guard (values only).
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

            RefuseFormulaGroupEdits(scan, values, coords);

            foreach (var (reference, value) in values)
            {
                if (value is Formula { ArrayRef: not null } and not ArrayFormula)
                    throw new ArgumentException("update_cells supports scalar formulas only");
            }

            Match sheetDataOpen = UpdaterXmlUtils.FindStartTag(originalXml, "sheetData");
            string prefix = UpdaterXmlUtils.PrefixFromTag(sheetDataOpen);
            bool sheetDataSelfClosing = sheetDataOpen.Value.EndsWith("/>", StringComparison.Ordinal);
            int contentStart = sheetDataOpen.Index + sheetDataOpen.Length;
            int contentEnd;
            if (sheetDataSelfClosing)
            {
                contentEnd = contentStart;
            }
            else
            {
                string closeTag = $"</{prefix}sheetData>";
                contentEnd = originalXml.IndexOf(closeTag, contentStart, StringComparison.Ordinal);
                if (contentEnd < 0)
                    throw new InvalidDataException("XLSX worksheet sheetData element was not found.");
            }

            // Encode every value before staging any mutation.
            var encoded = new Dictionary<string, (string? Kind, string Content)>(StringComparer.Ordinal);
            foreach (var (reference, value) in values)
                encoded[reference] = EncodeCellXmlValue(value, prefix);

            string newInner = RebuildSheetDataInner(
                originalXml, contentStart, contentEnd, sheetDataSelfClosing, scan, targets, coords, encoded, prefix);
            string updatedXml = sheetDataSelfClosing
                ? originalXml[..sheetDataOpen.Index]
                    + $"<{prefix}sheetData>" + newInner + $"</{prefix}sheetData>"
                    + originalXml[contentStart..]
                : originalXml[..contentStart] + newInner + originalXml[contentEnd..];

            var updates = new Dictionary<string, byte[]> { [sheetPath] = Encoding.UTF8.GetBytes(updatedXml) };
            var removed = new List<string>();

            int removedSharedRefs = scan.Edited
                .Where(entry => entry.Kind == "s" && values.ContainsKey(entry.Reference))
                .Count();
            bool hadFormula = scan.Edited.Any(entry => entry.HasFormula);
            bool hasNewFormula = values.Values.Any(value => value is Formula or DataTableFormula);
            if (hadFormula || hasNewFormula)
                RecalculateXlsx(updates, removed);

            foreach (var (path, bytes) in updates)
                _package.SetPart(path, bytes);
            foreach (string path in removed)
            {
                if (_package.Contains(path))
                    _package.RemovePart(path);
            }

            if (removedSharedRefs > 0 && _sharedStrings is not null)
            {
                _sharedStrings.TotalCount = Math.Max(0, _sharedStrings.TotalCount - removedSharedRefs);
                _sharedStrings.Dirty = true;
                CommitSharedStrings();
            }
        }
        catch
        {
            RestoreSharedStringsCheckpoint(checkpoint);
            throw;
        }
    }

    private static readonly string[] AfterHyperlinks =
    [
        "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
        "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing",
        "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems",
        "tableParts", "extLst",
    ];

    private string ResolveSheetPath(string sheetName)
    {
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        if (!_sheetNameToPath.TryGetValue(sheetName, out string? sheetPath))
            throw new KeyNotFoundException($"XlsxUpdater: worksheet '{sheetName}' was not found.");
        return sheetPath;
    }

    /// <summary>Replaces the worksheet's merged ranges; an empty sequence clears them.</summary>
    public void SetMergedCells(string sheetName, IEnumerable<string> ranges)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(ranges);
        var rangeList = ranges.ToList();
        if (rangeList.Any(range => range is null))
            throw new ArgumentException("Merged ranges cannot contain null entries.", nameof(ranges));
        string[] refs = A1Reference.NormalizeMergeRanges(rangeList);
        string sheetPath = ResolveSheetPath(sheetName);
        string xml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));
        string fragment = refs.Length == 0
            ? string.Empty
            : $"<mergeCells xmlns=\"{UpdaterXmlUtils.SpreadsheetNamespace}\" count=\"{refs.Length}\">"
                + string.Concat(refs.Select(reference =>
                    $"<mergeCell ref=\"{EscapeXmlAttributeValue(reference)}\"/>"))
                + "</mergeCells>";
        string[] before = ["phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", .. AfterHyperlinks];
        string updated = UpdaterXmlUtils.ReplaceElement(xml, "mergeCells", fragment, before);
        if (!string.Equals(updated, xml, StringComparison.Ordinal))
            _package.SetPart(sheetPath, Encoding.UTF8.GetBytes(updated));
    }

    /// <summary>Replaces the worksheet's data validation rules; an empty sequence clears them.</summary>
    public void SetDataValidations(string sheetName, IEnumerable<DataValidation> rules)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(rules);
        DataValidation[] ruleArray = rules.ToArray();
        if (ruleArray.Any(rule => rule is null))
            throw new ArgumentException("Data validation rules cannot contain null entries.", nameof(rules));
        string sheetPath = ResolveSheetPath(sheetName);
        string xml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));
        string fragment = string.Empty;
        if (ruleArray.Length > 0)
        {
            string body = DataValidationXml.BuildDataValidationsXml(ruleArray);
            fragment = body.Replace("<dataValidations ",
                $"<dataValidations xmlns=\"{UpdaterXmlUtils.SpreadsheetNamespace}\" ", StringComparison.Ordinal);
        }
        string[] before = ["hyperlinks", .. AfterHyperlinks];
        string updated = UpdaterXmlUtils.ReplaceElement(xml, "dataValidations", fragment, before);
        if (!string.Equals(updated, xml, StringComparison.Ordinal))
            _package.SetPart(sheetPath, Encoding.UTF8.GetBytes(updated));
    }

    /// <summary>Sets or replaces the worksheet's protection.</summary>
    public void SetSheetProtection(string sheetName, SheetProtection protection)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(protection);
        string sheetPath = ResolveSheetPath(sheetName);
        string xml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));
        string[] before =
        [
            "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
            "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting",
            "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
            "headerFooter", "rowBreaks", "colBreaks", "drawing", "legacyDrawing", "tableParts", "extLst",
        ];
        string updated = UpdaterXmlUtils.ReplaceElement(xml, "sheetProtection", protection.ToXml(), before);
        if (!string.Equals(updated, xml, StringComparison.Ordinal))
            _package.SetPart(sheetPath, Encoding.UTF8.GetBytes(updated));
    }

    /// <summary>Sets or replaces the workbook's structure protection.</summary>
    public void SetWorkbookProtection(WorkbookProtection protection)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(protection);
        const string workbookPath = "xl/workbook.xml";
        string xml = Encoding.UTF8.GetString(_package.GetPart(workbookPath));
        string updated = UpdaterXmlUtils.ReplaceElement(
            xml, "workbookProtection", protection.ToXml(), "bookViews", "sheets");
        if (!string.Equals(updated, xml, StringComparison.Ordinal))
            _package.SetPart(workbookPath, Encoding.UTF8.GetBytes(updated));
    }

    /// <summary>The workbook's user defined names (built-in filter/print names excluded).</summary>
    public IReadOnlyList<DefinedName> GetDefinedNames()
    {
        ThrowIfDisposed();
        byte[] bytes = _package.GetPart("xl/workbook.xml");
        using var stream = new MemoryStream(bytes, writable: false);
        XDocument document = XDocument.Load(stream);
        XElement root = document.Root!;
        XNamespace ns = root.Name.Namespace;
        var result = new List<DefinedName>();
        XElement? names = root.Element(ns + "definedNames");
        if (names is null)
            return result;
        foreach (XElement node in names.Elements(ns + "definedName"))
        {
            string name = node.Attribute("name")?.Value
                ?? throw new InvalidDataException("workbook.xml: a <definedName> has no name.");
            if (name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                continue;
            string? rawScope = node.Attribute("localSheetId")?.Value;
            int? localSheetId = null;
            string? scope = null;
            if (rawScope is not null)
            {
                if (!int.TryParse(rawScope, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed)
                    || parsed < 0 || parsed >= _sheetNames.Count)
                {
                    throw new InvalidDataException($"workbook.xml: defined name '{name}' has an invalid localSheetId.");
                }
                localSheetId = parsed;
                scope = _sheetNames[parsed];
            }
            string? hiddenRaw = node.Attribute("hidden")?.Value;
            bool? hidden = hiddenRaw is null
                ? null
                : string.Equals(hiddenRaw, "1", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(hiddenRaw, "true", StringComparison.OrdinalIgnoreCase);
            string? comment = node.Attribute("comment")?.Value;
            if (string.IsNullOrEmpty(comment))
                comment = null;
            result.Add(new DefinedName(name, node.Value, scope, localSheetId, hidden, comment));
        }
        return result;
    }

    /// <summary>Adds a defined name, replacing one with the same name (ignoring case) and scope.</summary>
    public void SetDefinedName(DefinedName definition)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(definition);
        SetDefinedNames([definition]);
    }

    /// <summary>Adds many defined names in one workbook rewrite; the last definition of a name+scope wins.</summary>
    public void SetDefinedNames(IEnumerable<DefinedName> definitions)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(definitions);
        List<DefinedName> list = definitions.ToList();
        if (list.Any(definition => definition is null))
            throw new ArgumentException("Defined name definitions cannot contain null entries.", nameof(definitions));
        if (list.Count == 0)
            return;
        foreach (DefinedName definition in list)
            _ = ScopeIdOf(definition);
        var deduped = new Dictionary<(string Name, string? ScopeId), DefinedName>();
        foreach (DefinedName definition in list)
        {
            var key = (definition.Name.ToLowerInvariant(), ScopeIdOf(definition));
            deduped.Remove(key);
            deduped[key] = definition;
        }
        List<DefinedName> resolved = deduped.Values.ToList();
        string combined = string.Concat(resolved.Select(definition => definition.ToXml(_sheetNames)));
        const string workbookPath = "xl/workbook.xml";
        string xml = Encoding.UTF8.GetString(_package.GetPart(workbookPath));
        foreach (DefinedName definition in resolved)
            xml = RemoveDefinedNameElement(xml, definition.Name, ScopeIdOf(definition));
        xml = UpdaterXmlUtils.ElementPattern("definedNames").IsMatch(xml)
            ? UpdaterXmlUtils.AppendChild(xml, "definedNames", combined)
            : UpdaterXmlUtils.ReplaceElement(
                xml,
                "definedNames",
                $"<definedNames xmlns=\"{UpdaterXmlUtils.SpreadsheetNamespace}\">{combined}</definedNames>",
                "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
                "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst");
        var updates = new Dictionary<string, byte[]> { [workbookPath] = Encoding.UTF8.GetBytes(xml) };
        var removed = new List<string>();
        RecalculateXlsx(updates, removed);
        ApplyParts(updates, removed);
    }

    /// <summary>Removes a defined name; with <paramref name="scope"/>, only the one local to that worksheet.</summary>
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
        var scopeIds = new List<string?>(list.Count);
        foreach ((string name, string? scope) in list)
        {
            var probe = new DefinedName(name, "0", scope);
            scopeIds.Add(ScopeIdOf(probe));
        }
        const string workbookPath = "xl/workbook.xml";
        string xml = Encoding.UTF8.GetString(_package.GetPart(workbookPath));
        string updated = xml;
        for (int i = 0; i < list.Count; i++)
            updated = RemoveDefinedNameElement(updated, list[i].Name, scopeIds[i]);
        if (string.Equals(updated, xml, StringComparison.Ordinal))
            return;
        var updates = new Dictionary<string, byte[]> { [workbookPath] = Encoding.UTF8.GetBytes(updated) };
        var removed = new List<string>();
        RecalculateXlsx(updates, removed);
        ApplyParts(updates, removed);
    }

    private string? ScopeIdOf(DefinedName definition)
    {
        if (definition.Scope is not null)
        {
            int index = _sheetNames.IndexOf(definition.Scope);
            if (index < 0)
                throw new KeyNotFoundException($"Worksheet not found: {definition.Scope}");
            return index.ToString(CultureInfo.InvariantCulture);
        }
        if (definition.LocalSheetId is int localSheetId)
        {
            if (localSheetId >= _sheetNames.Count)
                throw new ArgumentOutOfRangeException(nameof(definition), "localSheetId is out of range.");
            return localSheetId.ToString(CultureInfo.InvariantCulture);
        }
        return null;
    }

    private static string RemoveDefinedNameElement(string xml, string name, string? scopeId)
    {
        string updated = UpdaterXmlUtils.ElementPattern("definedName").Replace(xml, match =>
        {
            string? nodeName = GetTagAttribute(match.Value, "name");
            string? nodeScope = GetTagAttribute(match.Value, "localSheetId");
            bool matches = string.Equals(nodeName, name, StringComparison.OrdinalIgnoreCase)
                && string.Equals(nodeScope, scopeId, StringComparison.Ordinal);
            return matches ? string.Empty : match.Value;
        });
        if (!UpdaterXmlUtils.ElementPattern("definedName").IsMatch(updated))
            updated = UpdaterXmlUtils.ReplaceElement(updated, "definedNames", string.Empty);
        return updated;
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

    /// <summary>
    /// Sets selected cells' hyperlinks; <c>null</c> removes one, other links
    /// are kept. Only the link changes: the cell's value and style stay as
    /// they are. A link whose range starts at a given cell is replaced whole.
    /// </summary>
    public void SetHyperlinks(string sheetName, IReadOnlyDictionary<string, Hyperlink?> links)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(links);
        string sheetPath = ResolveSheetPath(sheetName);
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

        string xml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));
        string relationshipsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
        XDocument relationships = CommentPartEditing.LoadRelationships(_package.TryGetPart(relationshipsPath));
        XElement relationshipsRoot = relationships.Root!;
        XNamespace relationshipsNs = relationshipsRoot.Name.Namespace;
        Match rootMatch = UpdaterXmlUtils.FindStartTag(xml, "worksheet");
        string prefix = UpdaterXmlUtils.PrefixFromTag(rootMatch);

        var kept = new List<string>();
        var dropped = new HashSet<string>(StringComparer.Ordinal);
        Match container = UpdaterXmlUtils.ElementPattern("hyperlinks").Match(xml);
        if (container.Success)
        {
            foreach (Match match in UpdaterXmlUtils.ElementPattern("hyperlink").Matches(container.Value))
            {
                string? start = null;
                string reference = GetTagAttribute(match.Value, "ref") ?? string.Empty;
                string firstToken = reference.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
                    .FirstOrDefault() ?? string.Empty;
                try
                {
                    var bounds = A1Reference.ParseRangeBounds(firstToken);
                    start = UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)
                        + (bounds.FirstRow + 1).ToString(CultureInfo.InvariantCulture);
                }
                catch (ArgumentException)
                {
                    start = null;
                }
                if (start is not null && changes.ContainsKey(start))
                {
                    foreach (var (attrName, attrValue) in ParseTagAttributes(match.Value))
                    {
                        if (attrName.EndsWith(":id", StringComparison.Ordinal))
                            dropped.Add(attrValue);
                    }
                }
                else
                {
                    kept.Add(match.Value);
                }
            }
        }

        var usedIds = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement relationship in relationshipsRoot.Elements(relationshipsNs + "Relationship"))
        {
            string? id = relationship.Attribute("Id")?.Value;
            if (id is not null)
                usedIds.Add(id);
        }

        var added = new List<string>();
        int index = 1;
        foreach (var (reference, link) in changes)
        {
            if (link is null)
                continue;
            var text = new StringBuilder();
            text.Append(" ref=\"").Append(EscapeXmlAttributeValue(reference)).Append('"');
            if (link.IsInternal)
            {
                text.Append(" location=\"").Append(EscapeXmlAttributeValue(link.Location!)).Append('"');
            }
            else
            {
                string rid;
                do
                {
                    rid = $"rId{index}";
                    index++;
                }
                while (usedIds.Contains(rid));
                usedIds.Add(rid);
                relationshipsRoot.Add(new XElement(relationshipsNs + "Relationship",
                    new XAttribute("Id", rid),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"),
                    new XAttribute("Target", link.Target),
                    new XAttribute("TargetMode", "External")));
                text.Append(" xmlns:r=\"").Append(CommentPartEditing.OfficeRelationshipsNamespaceUri)
                    .Append("\" r:id=\"").Append(rid).Append('"');
            }
            string defaultText = link.IsInternal ? link.Location! : link.Target;
            if (!string.Equals(link.Text, defaultText, StringComparison.Ordinal))
                text.Append(" display=\"").Append(EscapeXmlAttributeValue(link.Text)).Append('"');
            if (link.Tooltip is not null)
                text.Append(" tooltip=\"").Append(EscapeXmlAttributeValue(link.Tooltip)).Append('"');
            added.Add($"<{prefix}hyperlink{text}/>");
        }

        List<string> items = [.. kept, .. added];
        string fragment = items.Count == 0
            ? string.Empty
            : $"<{prefix}hyperlinks>{string.Concat(items)}</{prefix}hyperlinks>";
        string updatedSheet = UpdaterXmlUtils.ReplaceElement(xml, "hyperlinks", fragment, AfterHyperlinks);

        if (dropped.Count > 0)
        {
            var stillUsed = new HashSet<string>(StringComparer.Ordinal);
            foreach (Match match in Regex.Matches(updatedSheet, "[\\w.-]+:id=[\"']([^\"']*)[\"']",
                RegexOptions.CultureInvariant))
            {
                stillUsed.Add(match.Groups[1].Value);
            }
            foreach (XElement relationship in relationshipsRoot.Elements(relationshipsNs + "Relationship").ToList())
            {
                string? id = relationship.Attribute("Id")?.Value;
                if (id is not null && dropped.Contains(id) && !stillUsed.Contains(id)
                    && string.Equals(
                        relationship.Attribute("Type")?.Value,
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                        StringComparison.Ordinal))
                {
                    relationship.Remove();
                }
            }
        }

        var updates = new Dictionary<string, byte[]> { [sheetPath] = Encoding.UTF8.GetBytes(updatedSheet) };
        var removedParts = new List<string>();
        if (relationshipsRoot.HasElements)
        {
            updates[relationshipsPath] = UpdaterXmlUtils.SaveXDocument(relationships);
        }
        else if (_package.Contains(relationshipsPath))
        {
            removedParts.Add(relationshipsPath);
        }
        ApplyParts(updates, removedParts);
    }

    /// <summary>The sheet's classic notes, keyed by cell reference (threaded companions excluded).</summary>
    public IReadOnlyDictionary<string, Comment> GetComments(string sheetName)
    {
        ThrowIfDisposed();
        string sheetPath = ResolveSheetPath(sheetName);
        _ = Encoding.UTF8.GetString(_package.GetPart(sheetPath));
        CommentPartsLayout layout = CommentPartEditing.FindCommentParts(
            part => _package.TryGetPart(part), sheetPath, legacyRelationshipId: null, anyVml: true);
        if (!layout.Parts.TryGetValue("comments", out CommentPartInfo? comments))
            return new Dictionary<string, Comment>();
        string xml = Encoding.UTF8.GetString(
            _package.TryGetPart(comments.Part)
            ?? throw new InvalidDataException("The comments part is missing."));
        return CommentParts.ParseCommentsXml(xml)
            .Where(pair => !CommentParts.IsThreadedCompanionAuthor(pair.Value.Author))
            .ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
    }

    /// <summary>Sets selected classic notes; <c>null</c> removes a note, other notes are kept.</summary>
    public void SetComments(string sheetName, IReadOnlyDictionary<string, Comment?> comments)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(comments);
        string sheetPath = ResolveSheetPath(sheetName);
        string xml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));

        var merges = new List<(int FirstRow, int LastRow, int FirstColumn, int LastColumn)>();
        foreach (Match match in Regex.Matches(xml, "<(?:[A-Za-z_][A-Za-z0-9_.-]*:)?mergeCell\\b[^>]*>",
            RegexOptions.CultureInvariant | RegexOptions.Singleline))
        {
            string? reference = GetTagAttribute(match.Value, "ref");
            if (reference is not null)
            {
                var bounds = A1Reference.ParseRangeBounds(reference);
                merges.Add((bounds.FirstRow, bounds.LastRow, bounds.FirstColumn, bounds.LastColumn));
            }
        }

        Dictionary<string, Comment?> changes = CommentParts.NormalizeCommentChanges(comments, merges);
        if (changes.Count == 0)
            return;

        string relationshipsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
        Match? legacyMatch = FindOptionalStartTag(xml, "legacyDrawing");
        string? legacyRid = null;
        if (legacyMatch is not null)
        {
            foreach (var (attrName, attrValue) in ParseTagAttributes(legacyMatch.Value))
            {
                if (attrName.EndsWith(":id", StringComparison.Ordinal))
                    legacyRid = attrValue;
            }
        }

        CommentPartsLayout layout = CommentPartEditing.FindCommentParts(
            part => _package.TryGetPart(part), sheetPath, legacyRid, anyVml: false);

        HashSet<string> occupied = CommentPartEditing.ThreadedOccupiedReferences(
            part => _package.TryGetPart(part), sheetPath, layout.Relationships);
        if (changes.Any(pair => pair.Value is not null && occupied.Contains(pair.Key)))
            throw new ArgumentException("a classic note cannot replace a threaded comment");

        Dictionary<string, Comment> current = layout.Parts.TryGetValue("comments", out CommentPartInfo? currentInfo)
            ? CommentParts.ParseCommentsXml(Encoding.UTF8.GetString(
                _package.TryGetPart(currentInfo.Part)
                ?? throw new InvalidDataException("The comments part is missing.")))
            : [];
        changes = changes
            .Where(pair => pair.Value is not null || current.ContainsKey(pair.Key))
            .ToDictionary(pair => pair.Key, pair => pair.Value, StringComparer.Ordinal);
        if (changes.Count == 0)
            return;

        CommentPartEditing.EnsureCommentPartsNotShared(
            part => _package.TryGetPart(part),
            _sheetNameToPath.Values,
            sheetPath,
            layout,
            "editing comment/VML parts shared by worksheets is unsupported");
        if (legacyRid is not null && !layout.Parts.ContainsKey("vmlDrawing"))
            throw new InvalidDataException("unsupported legacy drawing relationship");

        var edit = new NotePartsEdit(sheetPath, layout, _package.PartNames);
        string commentsPart = edit.Ensure("comments", "xl/comments", "comment", "xml");
        string vmlPart = edit.Ensure("vmlDrawing", "xl/drawings", "commentsDrawing", "vml");

        string commentsXml = CommentParts.PatchCommentsXml(
            _package.TryGetPart(commentsPart) is { } existingComments
                ? Encoding.UTF8.GetString(existingComments)
                : null,
            changes);
        string vmlXml = CommentParts.PatchVmlXml(
            _package.TryGetPart(vmlPart) is { } existingVml
                ? Encoding.UTF8.GetString(existingVml)
                : null,
            changes);
        int remaining = CommentParts.ParseCommentsXml(commentsXml).Count;
        bool hasShapes = CommentParts.VmlHasShapes(vmlXml);

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        bool typesChanged = false;
        var updates = new Dictionary<string, byte[]>();
        var removedParts = new List<string>();

        if (remaining > 0)
        {
            updates[commentsPart] = Encoding.UTF8.GetBytes(commentsXml);
            typesChanged |= CommentPartEditing.AddContentTypeOverride(
                types, commentsPart, CommentPartEditing.CommentsContentType);
        }
        else
        {
            typesChanged |= edit.Drop(commentsPart, "comments", types, updates, removedParts);
        }

        if (hasShapes)
        {
            updates[vmlPart] = Encoding.UTF8.GetBytes(vmlXml);
            if (!CommentPartEditing.HasContentTypeOverride(types, vmlPart)
                && !CommentPartEditing.HasDefaultForExtension(types, "vml"))
            {
                typesChanged |= CommentPartEditing.AddContentTypeOverride(
                    types, vmlPart, CommentPartEditing.VmlContentType);
            }
            if (legacyRid is null)
            {
                string legacyDrawingRid = EscapeXmlAttributeValue(layout.Parts["vmlDrawing"].RelationshipId);
                string fragment = $"<legacyDrawing xmlns=\"{UpdaterXmlUtils.SpreadsheetNamespace}\""
                    + $" xmlns:r=\"{CommentPartEditing.OfficeRelationshipsNamespaceUri}\""
                    + $" r:id=\"{legacyDrawingRid}\"/>";
                xml = UpdaterXmlUtils.ReplaceElement(
                    xml, "legacyDrawing", fragment,
                    "legacyDrawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst");
            }
        }
        else
        {
            typesChanged |= edit.Drop(vmlPart, "vmlDrawing", types, updates, removedParts);
            xml = UpdaterXmlUtils.ReplaceElement(xml, "legacyDrawing", string.Empty);
        }

        updates[sheetPath] = Encoding.UTF8.GetBytes(xml);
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

    /// <summary>The sheet's Excel 365 conversations, keyed by cell reference.</summary>
    public IReadOnlyDictionary<string, ThreadedComment> GetThreadedComments(string sheetName)
    {
        ThrowIfDisposed();
        string sheetPath = ResolveSheetPath(sheetName);
        _ = _package.GetPart(sheetPath);
        var threaded = ThreadedCommentParts.FindThreadedPart(part => _package.TryGetPart(part), sheetPath);
        if (threaded is null)
            return new Dictionary<string, ThreadedComment>();
        var peoplePart = ThreadedCommentParts.FindPersonPart(part => _package.TryGetPart(part), "xl/workbook.xml");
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
    /// conversation. The first message of each conversation owns its replies.
    /// Excel needs a classic note whose author is <c>tc={id}</c> to link a
    /// conversation to its cell, so the companion note is written too.
    /// </summary>
    public void SetThreadedComments(string sheetName, IReadOnlyDictionary<string, ThreadedComment?> comments)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(comments);
        string sheetPath = ResolveSheetPath(sheetName);
        string xml = Encoding.UTF8.GetString(_package.GetPart(sheetPath));

        var merges = new List<(int FirstRow, int LastRow, int FirstColumn, int LastColumn)>();
        foreach (Match match in Regex.Matches(xml, "<(?:[A-Za-z_][A-Za-z0-9_.-]*:)?mergeCell\\b[^>]*>",
            RegexOptions.CultureInvariant | RegexOptions.Singleline))
        {
            string? reference = GetTagAttribute(match.Value, "ref");
            if (reference is not null)
            {
                var bounds = A1Reference.ParseRangeBounds(reference);
                merges.Add((bounds.FirstRow, bounds.LastRow, bounds.FirstColumn, bounds.LastColumn));
            }
        }

        Dictionary<string, ThreadedComment?> changes =
            ThreadedCommentParts.NormalizeThreadedChanges(comments, merges);
        if (changes.Count == 0)
            return;

        IReadOnlyList<string> names = _package.PartNames;
        Match? legacyMatch = FindOptionalStartTag(xml, "legacyDrawing");
        string? legacyRid = null;
        if (legacyMatch is not null)
        {
            foreach (var (attrName, attrValue) in ParseTagAttributes(legacyMatch.Value))
            {
                if (attrName.EndsWith(":id", StringComparison.Ordinal))
                    legacyRid = attrValue;
            }
        }

        CommentPartsLayout layout = CommentPartEditing.FindCommentParts(
            part => _package.TryGetPart(part), sheetPath, legacyRid, anyVml: false);

        Dictionary<string, Comment> existingComments =
            layout.Parts.TryGetValue("comments", out CommentPartInfo? currentInfo)
                ? CommentParts.ParseCommentsXml(Encoding.UTF8.GetString(
                    _package.TryGetPart(currentInfo.Part)
                    ?? throw new InvalidDataException("The comments part is missing.")))
                : [];
        var classicNotes = new HashSet<string>(
            existingComments.Where(pair => !CommentParts.IsThreadedCompanionAuthor(pair.Value.Author))
                .Select(pair => pair.Key),
            StringComparer.Ordinal);
        string? replaced = changes.FirstOrDefault(pair =>
            pair.Value is not null && classicNotes.Contains(pair.Key)).Key;
        if (replaced is not null)
            throw new ArgumentException($"a threaded comment cannot replace the classic note on {replaced}");

        var threaded = ThreadedCommentParts.FindThreadedPart(part => _package.TryGetPart(part), sheetPath);
        var peoplePart = ThreadedCommentParts.FindPersonPart(part => _package.TryGetPart(part), "xl/workbook.xml");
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
                "editing comment/VML parts shared by worksheets is unsupported");
            var edit = new NotePartsEdit(sheetPath, layout, names);
            string commentsPart = edit.Ensure("comments", "xl/comments", "comment", "xml");
            string vmlPart = edit.Ensure("vmlDrawing", "xl/drawings", "commentsDrawing", "vml");
            string commentsXml = CommentParts.PatchCommentsXml(
                _package.TryGetPart(commentsPart) is { } existingCommentsBytes
                    ? Encoding.UTF8.GetString(existingCommentsBytes)
                    : null,
                companionChanges);
            string vmlXml = CommentParts.PatchVmlXml(
                _package.TryGetPart(vmlPart) is { } existingVml
                    ? Encoding.UTF8.GetString(existingVml)
                    : null,
                companionChanges);
            int remaining = CommentParts.ParseCommentsXml(commentsXml).Count;
            bool hasShapes = CommentParts.VmlHasShapes(vmlXml);
            if (remaining > 0)
            {
                updates[commentsPart] = Encoding.UTF8.GetBytes(commentsXml);
                typesChanged |= CommentPartEditing.AddContentTypeOverride(
                    types, commentsPart, CommentPartEditing.CommentsContentType);
            }
            else
            {
                typesChanged |= edit.Drop(commentsPart, "comments", types, updates, removedParts);
            }
            if (hasShapes)
            {
                updates[vmlPart] = Encoding.UTF8.GetBytes(vmlXml);
                if (!CommentPartEditing.HasContentTypeOverride(types, vmlPart)
                    && !CommentPartEditing.HasDefaultForExtension(types, "vml"))
                {
                    typesChanged |= CommentPartEditing.AddContentTypeOverride(
                        types, vmlPart, CommentPartEditing.VmlContentType);
                }
                if (legacyRid is null)
                {
                    string legacyDrawingRid = EscapeXmlAttributeValue(layout.Parts["vmlDrawing"].RelationshipId);
                    string fragment = $"<legacyDrawing xmlns=\"{UpdaterXmlUtils.SpreadsheetNamespace}\""
                        + $" xmlns:r=\"{CommentPartEditing.OfficeRelationshipsNamespaceUri}\""
                        + $" r:id=\"{legacyDrawingRid}\"/>";
                    xml = UpdaterXmlUtils.ReplaceElement(
                        xml, "legacyDrawing", fragment,
                        "legacyDrawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst");
                }
            }
            else
            {
                typesChanged |= edit.Drop(vmlPart, "vmlDrawing", types, updates, removedParts);
                if (legacyRid is not null)
                    xml = UpdaterXmlUtils.ReplaceElement(xml, "legacyDrawing", string.Empty);
            }
        }

        ThreadedCommentParts.WriteThreadedPart(
            sheetPath, names, layout.Relationships, threaded,
            updatedThreads.Count > 0, updatedData, types, updates, removedParts, ref typesChanged);
        ThreadedCommentParts.WritePeoplePart(
            part => _package.TryGetPart(part),
            _sheetNameToPath.Values.ToList(),
            sheetPath,
            names,
            people,
            peoplePart,
            updatedThreads,
            types,
            updates,
            removedParts,
            "xl/_rels/workbook.xml.rels",
            ref typesChanged);

        updates[sheetPath] = Encoding.UTF8.GetBytes(xml);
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

    private const string WorksheetContentType =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

    private static readonly byte[] EmptyWorksheetXml = Encoding.UTF8.GetBytes(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        + $"<worksheet xmlns=\"{UpdaterXmlUtils.SpreadsheetNamespace}\"><sheetData/></worksheet>");

    private static readonly string[] WorkbookViewSuccessors =
    [
        "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize",
        "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing",
        "fileRecoveryPr", "webPublishObjects", "extLst",
    ];

    private static readonly HashSet<string> SheetStates = new(StringComparer.Ordinal)
    {
        "visible", "hidden", "veryHidden",
    };

    private string WorkbookXmlText() => Encoding.UTF8.GetString(_package.GetPart("xl/workbook.xml"));

    /// <summary>Sheet visibility (<c>visible</c>, <c>hidden</c> or <c>veryHidden</c>) by name.</summary>
    public IReadOnlyDictionary<string, string> GetSheetStates()
    {
        ThrowIfDisposed();
        using var stream = new MemoryStream(_package.GetPart("xl/workbook.xml"), writable: false);
        XDocument document = XDocument.Load(stream);
        XElement root = document.Root!;
        XNamespace ns = root.Name.Namespace;
        var states = new Dictionary<string, string>(StringComparer.Ordinal);
        XElement? sheets = root.Element(ns + "sheets");
        if (sheets is null)
            return states;
        foreach (XElement node in sheets.Elements(ns + "sheet"))
        {
            string? name = node.Attribute("name")?.Value;
            if (name is null)
                continue;
            string state = node.Attribute("state")?.Value ?? "visible";
            states[name] = SheetStates.Contains(state) ? state : "visible";
        }
        return states;
    }

    /// <summary>The index of the sheet Excel shows when the workbook opens.</summary>
    public int GetActiveSheet()
    {
        ThrowIfDisposed();
        using var stream = new MemoryStream(_package.GetPart("xl/workbook.xml"), writable: false);
        XDocument document = XDocument.Load(stream);
        XElement root = document.Root!;
        XNamespace ns = root.Name.Namespace;
        XElement? view = root.Element(ns + "bookViews")?.Element(ns + "workbookView");
        if (view is null)
            return 0;
        return ParseIntAttribute(view.Attribute("activeTab")?.Value) ?? 0;
    }

    /// <summary>Makes the sheet at zero-based <paramref name="index"/> the active one.</summary>
    public void SetActiveSheet(int index)
    {
        ThrowIfDisposed();
        if (index < 0 || index >= _sheetNames.Count)
            throw new ArgumentOutOfRangeException(nameof(index), "active sheet index out of range");
        string xml = WorkbookXmlText();
        int? first = null;
        Match viewMatch = UpdaterXmlUtils.ElementPattern("workbookView").Match(xml);
        if (viewMatch.Success)
            first = ParseIntAttribute(GetTagAttribute(OpeningTagOf(viewMatch.Value), "firstSheet"));
        string updated = WriteWorkbookView(xml, index, first);
        if (!string.Equals(updated, xml, StringComparison.Ordinal))
            _package.SetPart("xl/workbook.xml", Encoding.UTF8.GetBytes(updated));
    }

    /// <summary>Sets a sheet to <c>visible</c>, <c>hidden</c> or <c>veryHidden</c>.</summary>
    public void SetSheetState(string name, string state)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        CheckSheetState(state);
        string xml = WorkbookXmlText();
        bool found = false;
        string updated = UpdaterXmlUtils.ElementPattern("sheet").Replace(xml, match =>
        {
            if (!string.Equals(GetTagAttribute(match.Value, "name"), name, StringComparison.Ordinal))
                return match.Value;
            found = true;
            string opening = OpeningTagOf(match.Value);
            return UpdaterXmlUtils.ReplaceTagAttribute(opening, "state", state) + match.Value[opening.Length..];
        });
        if (!found)
            throw new KeyNotFoundException($"Worksheet not found: {name}");
        if (!string.Equals(updated, xml, StringComparison.Ordinal))
            _package.SetPart("xl/workbook.xml", Encoding.UTF8.GetBytes(updated));
    }

    /// <summary>
    /// Adds a chartsheet holding one chart (given as chart-part XML): chartsheet,
    /// drawing and chart parts, relationships, content types and the workbook
    /// sheet entry. Returns the chartsheet part path.
    /// </summary>
    public string AddChartsheet(string name, string chartXml)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(chartXml);
        CheckSheetName(name, _sheetNames);
        CheckSheetState("visible");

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

        string chartPart = $"xl/charts/chart{NextNumber(@"^xl/charts/chart(\d+)\.xml$")}.xml";
        string drawingPart = $"xl/drawings/drawing{NextNumber(@"^xl/drawings/drawing(\d+)\.xml$")}.xml";
        string chartsheetPart = $"xl/chartsheets/sheet{NextNumber(@"^xl/chartsheets/sheet(\d+)\.xml$")}.xml";

        const string chartsheetXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetPr/>"
            + "<sheetViews><sheetView zoomScale=\"100\" zoomToFit=\"1\" workbookViewId=\"0\"/></sheetViews>"
            + "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>"
            + "<drawing r:id=\"rId1\"/></chartsheet>";
        const string drawingXml = ChartEditing.ChartsheetDrawingXml;

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        _ = CommentPartEditing.AddContentTypeOverride(types, chartPart,
            "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        _ = CommentPartEditing.AddContentTypeOverride(types, drawingPart,
            "application/vnd.openxmlformats-officedocument.drawing+xml");
        _ = CommentPartEditing.AddContentTypeOverride(types, chartsheetPart,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml");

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

        const string relsPath = "xl/_rels/workbook.xml.rels";
        XDocument rels = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
        XElement relsRoot = rels.Root!;
        string rid = $"rId{NextRelationshipNumber(rels)}";
        relsRoot.Add(new XElement(relsRoot.Name.Namespace + "Relationship",
            new XAttribute("Id", rid),
            new XAttribute("Type", CommentPartEditing.OfficeRelationshipsNamespaceUri + "/chartsheet"),
            new XAttribute("Target", CommentPartEditing.RelativeTarget("xl/workbook.xml", chartsheetPart))));

        string xml = WorkbookXmlText();
        int sheetId = 0;
        using (var stream = new MemoryStream(_package.GetPart("xl/workbook.xml"), writable: false))
        {
            XDocument document = XDocument.Load(stream);
            XNamespace ns = document.Root!.Name.Namespace;
            XElement? sheets = document.Root.Element(ns + "sheets");
            if (sheets is not null)
            {
                foreach (XElement node in sheets.Elements(ns + "sheet"))
                    sheetId = Math.Max(sheetId, ParseIntAttribute(node.Attribute("sheetId")?.Value) ?? 0);
            }
        }
        sheetId++;
        string fragment = $"<sheet xmlns:r=\"{CommentPartEditing.OfficeRelationshipsNamespaceUri}\""
            + $" name=\"{EscapeXmlAttributeValue(name)}\" sheetId=\"{sheetId}\" r:id=\"{rid}\"/>";
        xml = SpliceSheetEntry(xml, fragment, _sheetNames.Count);

        var updates = new Dictionary<string, byte[]>
        {
            ["xl/workbook.xml"] = Encoding.UTF8.GetBytes(xml),
            [chartPart] = Encoding.UTF8.GetBytes(chartXml),
            [drawingPart] = Encoding.UTF8.GetBytes(drawingXml),
            [chartsheetPart] = Encoding.UTF8.GetBytes(chartsheetXml),
            [drawingRelsPath] = UpdaterXmlUtils.SaveXDocument(drawingRels),
            [chartsheetRelsPath] = UpdaterXmlUtils.SaveXDocument(chartsheetRels),
            [relsPath] = UpdaterXmlUtils.SaveXDocument(rels),
            ["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types),
        };
        var removedParts = new List<string>();
        RecalculateXlsx(updates, removedParts);
        ApplyParts(updates, removedParts);
        _relationshipTargets[rid] = chartsheetPart;
        return chartsheetPart;
    }

    /// <summary>Adds an empty worksheet at <paramref name="index"/> (default: last); returns its part path.</summary>
    public string AddSheet(string name, int? index = null, string state = "visible")
    {
        ThrowIfDisposed();
        CheckSheetName(name, _sheetNames);
        CheckSheetState(state);
        List<string> current = _sheetNames.ToList();
        int position = index is null ? current.Count : Math.Clamp(index.Value, 0, current.Count);
        string path = NextSheetPart();
        string xml = WorkbookXmlText();
        int sheetId = 0;
        using (var stream = new MemoryStream(_package.GetPart("xl/workbook.xml"), writable: false))
        {
            XDocument document = XDocument.Load(stream);
            XElement root = document.Root!;
            XNamespace ns = root.Name.Namespace;
            XElement? sheets = root.Element(ns + "sheets");
            if (sheets is not null)
            {
                foreach (XElement node in sheets.Elements(ns + "sheet"))
                    sheetId = Math.Max(sheetId, ParseIntAttribute(node.Attribute("sheetId")?.Value) ?? 0);
            }
        }
        sheetId++;

        const string relsPath = "xl/_rels/workbook.xml.rels";
        XDocument rels = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
        string rid = $"rId{NextRelationshipNumber(rels)}";
        XElement relsRoot = rels.Root!;
        relsRoot.Add(new XElement(relsRoot.Name.Namespace + "Relationship",
            new XAttribute("Id", rid),
            new XAttribute("Type", CommentPartEditing.OfficeRelationshipsNamespaceUri + "/worksheet"),
            new XAttribute("Target", CommentPartEditing.RelativeTarget("xl/workbook.xml", path))));

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        _ = CommentPartEditing.AddContentTypeOverride(types, path, WorksheetContentType);

        string stateAttribute = state == "visible" ? string.Empty : $" state=\"{state}\"";
        string fragment = $"<sheet xmlns:r=\"{CommentPartEditing.OfficeRelationshipsNamespaceUri}\""
            + $" name=\"{EscapeXmlAttributeValue(name)}\" sheetId=\"{sheetId}\" r:id=\"{rid}\"{stateAttribute}/>";
        xml = SpliceSheetEntry(xml, fragment, position);

        var order = current.ToList();
        order.Insert(position, name);
        var mapping = new Dictionary<int, int>();
        for (int oldIndex = 0; oldIndex < current.Count; oldIndex++)
            mapping[oldIndex] = order.IndexOf(current[oldIndex]);
        int previousActive = GetActiveSheet();
        int active = mapping.TryGetValue(previousActive, out int mapped) ? mapped : previousActive;
        var states = new Dictionary<string, string>(GetSheetStates(), StringComparer.Ordinal)
        {
            [name] = state,
        };
        xml = RemapActiveAndFirst(xml, mapping, order, states, active);

        var updates = new Dictionary<string, byte[]>
        {
            ["xl/workbook.xml"] = Encoding.UTF8.GetBytes(xml),
            [path] = EmptyWorksheetXml,
            [relsPath] = UpdaterXmlUtils.SaveXDocument(rels),
            ["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types),
        };
        var removedParts = new List<string>();
        RecalculateXlsx(updates, removedParts);
        ApplyParts(updates, removedParts);
        _relationshipTargets[rid] = path;
        RebuildSheetIndex(order, (name, path));
        return path;
    }

    /// <summary>
    /// Removes a sheet, its part and the parts only it refers to. References
    /// to it in defined names are dropped (local names) or left to Excel's
    /// `#REF!` handling; removing a sheet that hosts pivot tables, or that a
    /// pivot cache reads from, is refused.
    /// </summary>
    public void RemoveSheet(string name)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        if (!_sheetNameToPath.TryGetValue(name, out string? path))
            throw new KeyNotFoundException($"Worksheet not found: {name}");
        if (_sheetNames.Count == 1)
            throw new ArgumentException("a workbook must keep at least one sheet");

        if (_package.PartNames.Any(part =>
            Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.xml$", RegexOptions.CultureInvariant)))
        {
            foreach (string cachePart in _pivotCachePaths)
            {
                using var cacheStream = new MemoryStream(_package.GetPart(cachePart), writable: false);
                XDocument cacheDocument = XDocument.Load(cacheStream);
                XElement cacheRoot = cacheDocument.Root!;
                XNamespace cacheNs = cacheRoot.Name.Namespace;
                foreach (XElement source in cacheRoot.Descendants(cacheNs + "worksheetSource"))
                {
                    string? sourceSheet = source.Attribute("sheet")?.Value;
                    if (string.Equals(sourceSheet, name, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new UnsupportedFeatureException(
                            $"sheet '{name}' is the source of a pivot cache; removing it is not supported yet");
                    }
                }
            }
            string sheetRelsPath = CommentPartEditing.RelationshipsPathFor(path);
            byte[]? sheetRels = _package.TryGetPart(sheetRelsPath);
            if (sheetRels is not null)
            {
                XDocument sheetRelsDoc = CommentPartEditing.LoadRelationships(sheetRels);
                XElement sheetRelsRoot = sheetRelsDoc.Root!;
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
        }

        List<string> current = _sheetNames.ToList();
        int removedIndex = current.IndexOf(name);
        var order = current.Where(sheet => !string.Equals(sheet, name, StringComparison.Ordinal)).ToList();
        string xml = WorkbookXmlText();
        (xml, string? rid) = RemoveSheetEntry(xml, name);
        xml = StripLocalSheetNames(xml, removedIndex);
        var mapping = new Dictionary<int, int>();
        foreach (string sheet in order)
            mapping[current.IndexOf(sheet)] = order.IndexOf(sheet);
        int previousActive = GetActiveSheet();
        int active = mapping.TryGetValue(previousActive, out int mapped)
            ? mapped
            : Math.Min(previousActive, order.Count - 1);
        var states = new Dictionary<string, string>(GetSheetStates(), StringComparer.Ordinal);
        states.Remove(name);
        xml = RemapActiveAndFirst(xml, mapping, order, states, active);

        const string relsPath = "xl/_rels/workbook.xml.rels";
        XDocument rels = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
        XElement relsRoot = rels.Root!;
        XNamespace relsNs = relsRoot.Name.Namespace;
        if (rid is not null)
        {
            XElement? relationship = relsRoot.Elements(relsNs + "Relationship")
                .FirstOrDefault(element => string.Equals(
                    element.Attribute("Id")?.Value, rid, StringComparison.Ordinal));
            relationship?.Remove();
        }
        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));

        var removedParts = new List<string>();
        var skip = new HashSet<string>(StringComparer.Ordinal)
        {
            CommentPartEditing.RelationshipsPathFor(path),
        };
        DropSheetPartTree(path, removedParts, skip);
        RemovePartOverrides(types, removedParts);

        var updates = new Dictionary<string, byte[]>
        {
            ["xl/workbook.xml"] = Encoding.UTF8.GetBytes(xml),
            [relsPath] = UpdaterXmlUtils.SaveXDocument(rels),
            ["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types),
        };
        RecalculateXlsx(updates, removedParts);
        ApplyParts(updates, removedParts);
        if (rid is not null)
            _relationshipTargets.Remove(rid);
        _chartsheetNames.Remove(name);
        RebuildSheetIndex(order, null);
    }

    private (string Part, string CacheName, string HostSheet, string SheetPath, string RelId) FindDrawingObjectPart(
        string name, bool timeline)
    {
        string pattern = timeline ? @"^xl/timelines/[^/]+\.xml$" : @"^xl/slicers/[^/]+\.xml$";
        string elementName = timeline ? "timeline" : "slicer";
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, pattern, RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            foreach (XmlElement element in UpdaterXmlUtils.Descendants(doc, elementName))
            {
                if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), name, StringComparison.Ordinal))
                {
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
                            if (string.Equals(NormalizePartTarget(directory, target), part, StringComparison.Ordinal))
                                return (part, cacheName, sheetName, sheetPath, rel.Attribute("Id")?.Value ?? string.Empty);
                        }
                    }
                    throw new InvalidDataException($"XlsxUpdater: {(timeline ? "timeline" : "slicer")} '{name}' has no host worksheet.");
                }
            }
        }
        throw new KeyNotFoundException($"XlsxUpdater: {(timeline ? "timeline" : "slicer")} '{name}' was not found.");
    }

    private void UpdateDrawingObjectFrames(string sheetPath, string oldName, string? newName)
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
                drawingPart = NormalizePartTarget(directory, rel.Attribute("Target")?.Value ?? string.Empty);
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

    private static bool RemoveExtLstItemsByRelId(XmlDocument document, string relId)
    {
        bool changed = false;
        foreach (XmlElement extLst in UpdaterXmlUtils.Descendants(document, "extLst").ToList())
        {
            foreach (XmlElement item in UpdaterXmlUtils.Descendants(extLst, "slicer")
                .Concat(UpdaterXmlUtils.Descendants(extLst, "slicerCache"))
                .Concat(UpdaterXmlUtils.Descendants(extLst, "timelineRef"))
                .Concat(UpdaterXmlUtils.Descendants(extLst, "timelineCacheRef"))
                .ToList())
            {
                string? itemRelId = null;
                foreach (XmlAttribute attr in item.Attributes)
                {
                    if (attr.LocalName == "id")
                        itemRelId = attr.Value;
                }
                if (string.Equals(itemRelId, relId, StringComparison.Ordinal))
                {
                    item.ParentNode?.RemoveChild(item);
                    changed = true;
                }
            }
            // Prune containers left empty by the removal (list -> ext -> extLst).
            XmlNode? node = extLst;
            while (node is XmlElement element && !element.ChildNodes.Cast<XmlNode>().OfType<XmlElement>().Any())
            {
                XmlNode? parent = element.ParentNode;
                if (parent is null || parent is XmlDocument)
                    break;
                parent.RemoveChild(element);
                node = parent;
                if (node is XmlElement { LocalName: "extLst" })
                    break;
            }
        }
        return changed;
    }

    private void RenameDrawingObject(string oldName, string newName, bool timeline)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);
        var found = FindDrawingObjectPart(oldName, timeline);
        // Duplicate check across both kinds (they share the drawing namespace).
        foreach (bool otherKind in new[] { false, true })
        {
            string pattern = otherKind ? @"^xl/timelines/[^/]+\.xml$" : @"^xl/slicers/[^/]+\.xml$";
            string elementName = otherKind ? "timeline" : "slicer";
            foreach (string part in _package.PartNames)
            {
                if (!Regex.IsMatch(part, pattern, RegexOptions.CultureInvariant) || part == found.Part)
                    continue;
                var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
                foreach (XmlElement element in UpdaterXmlUtils.Descendants(doc, elementName))
                {
                    if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), newName, StringComparison.Ordinal))
                        throw new ArgumentException($"A {(timeline ? "timeline" : "slicer")} named '{newName}' already exists.", nameof(newName));
                }
            }
        }
        var partDoc = UpdaterXmlUtils.LoadDocument(_package.GetPart(found.Part));
        foreach (XmlElement element in UpdaterXmlUtils.Descendants(partDoc, timeline ? "timeline" : "slicer"))
        {
            if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), oldName, StringComparison.Ordinal))
                UpdaterXmlUtils.SetAttribute(element, "name", newName);
        }
        _package.SetPart(found.Part, UpdaterXmlUtils.SaveDocument(partDoc));
        UpdateDrawingObjectFrames(found.SheetPath, oldName, newName);
    }

    /// <summary>Renames a slicer (display name) in its part and drawing frame.</summary>
    public void RenameSlicer(string oldName, string newName) => RenameDrawingObject(oldName, newName, timeline: false);

    /// <summary>Renames a timeline (display name) in its part and drawing frame.</summary>
    public void RenameTimeline(string oldName, string newName) => RenameDrawingObject(oldName, newName, timeline: true);

    private void RemoveDrawingObject(string name, bool timeline)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        var found = FindDrawingObjectPart(name, timeline);

        // Cache part + workbook relationship, matched by cache name.
        string cachePattern = timeline ? @"^xl/timelineCaches/[^/]+\.xml$" : @"^xl/slicerCaches/[^/]+\.xml$";
        string cacheRootName = timeline ? "timelineCacheDefinition" : "slicerCacheDefinition";
        string? cachePart = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, cachePattern, RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(doc, cacheRootName);
            if (root is not null && string.Equals(UpdaterXmlUtils.GetAttribute(root, "name"), found.CacheName, StringComparison.Ordinal))
                cachePart = part;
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
        }

        // Sheet relationship + sheet extLst item.
        {
            string relsPath = CommentPartEditing.RelationshipsPathFor(found.SheetPath);
            XDocument relsDoc = CommentPartEditing.LoadRelationships(_package.GetPart(relsPath));
            XElement relsRoot = relsDoc.Root!;
            XNamespace relsNs = relsRoot.Name.Namespace;
            foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship").ToList())
            {
                if (string.Equals(rel.Attribute("Id")?.Value, found.RelId, StringComparison.Ordinal))
                    rel.Remove();
            }
            updates[relsPath] = UpdaterXmlUtils.SaveXDocument(relsDoc);

            var sheetDoc = UpdaterXmlUtils.LoadDocument(_package.GetPart(found.SheetPath));
            if (RemoveExtLstItemsByRelId(sheetDoc, found.RelId))
                updates[found.SheetPath] = UpdaterXmlUtils.SaveDocument(sheetDoc);
        }

        // Workbook cache relationship + workbook extLst item.
        if (cachePart is not null)
        {
            const string wbRelsPath = "xl/_rels/workbook.xml.rels";
            XDocument wbRels = CommentPartEditing.LoadRelationships(_package.GetPart(wbRelsPath));
            XElement wbRelsRoot = wbRels.Root!;
            XNamespace wbRelsNs = wbRelsRoot.Name.Namespace;
            string? cacheRelId = null;
            foreach (XElement rel in wbRelsRoot.Elements(wbRelsNs + "Relationship").ToList())
            {
                string target = rel.Attribute("Target")?.Value ?? string.Empty;
                if (string.Equals(NormalizePartTarget("xl", target), cachePart, StringComparison.Ordinal))
                {
                    cacheRelId = rel.Attribute("Id")?.Value;
                    rel.Remove();
                }
            }
            updates[wbRelsPath] = UpdaterXmlUtils.SaveXDocument(wbRels);

            var workbookDoc = UpdaterXmlUtils.LoadDocument(_package.GetPart("xl/workbook.xml"));
            if (cacheRelId is not null && RemoveExtLstItemsByRelId(workbookDoc, cacheRelId))
                updates["xl/workbook.xml"] = UpdaterXmlUtils.SaveDocument(workbookDoc);
        }

        // The cache link defined name (Slicer_<field> / Timeline_<field>).
        RemoveDefinedName(found.CacheName);

        UpdateDrawingObjectFrames(found.SheetPath, name, newName: null);

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        RemovePartOverrides(types, removedParts);
        updates["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types);

        RecalculateXlsx(updates, removedParts);
        ApplyParts(updates, removedParts);
    }

    /// <summary>Removes a slicer: its part, cache part, drawing frame, extLst items, relationships and cache defined name.</summary>
    public void RemoveSlicer(string name) => RemoveDrawingObject(name, timeline: false);

    /// <summary>Removes a timeline: its part, cache part, drawing frame, extLst items, relationships and cache defined name.</summary>
    public void RemoveTimeline(string name) => RemoveDrawingObject(name, timeline: true);

    /// <summary>Sets a slicer's caption in its part.</summary>
    public void SetSlicerCaption(string name, string caption)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(caption);
        var found = FindDrawingObjectPart(name, timeline: false);
        var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(found.Part));
        foreach (XmlElement element in UpdaterXmlUtils.Descendants(doc, "slicer"))
        {
            if (string.Equals(UpdaterXmlUtils.GetAttribute(element, "name"), name, StringComparison.Ordinal))
                UpdaterXmlUtils.SetAttribute(element, "caption", caption);
        }
        _package.SetPart(found.Part, UpdaterXmlUtils.SaveDocument(doc));
    }

    /// <summary>Sets a pivot slicer's selected shared-cache item indexes in its cache part.</summary>
    public void SetPivotSlicerSelection(string name, IReadOnlyList<int> selectedIndexes)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(selectedIndexes);
        var found = FindDrawingObjectPart(name, timeline: false);
        string? cachePart = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/slicerCaches/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var candidate = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(candidate, "slicerCacheDefinition");
            if (root is not null && string.Equals(UpdaterXmlUtils.GetAttribute(root, "name"), found.CacheName, StringComparison.Ordinal))
            {
                cachePart = part;
                var doc = candidate;
                var selected = new HashSet<int>(selectedIndexes);
                bool anyItem = false;
                foreach (XmlElement item in UpdaterXmlUtils.Descendants(root, "i"))
                {
                    anyItem = true;
                    int x = int.TryParse(UpdaterXmlUtils.GetAttribute(item, "x"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : -1;
                    if (selected.Contains(x))
                        UpdaterXmlUtils.SetAttribute(item, "s", "1");
                    else
                        item.RemoveAttribute("s");
                }
                if (!anyItem)
                    throw new UnsupportedFeatureException($"XlsxUpdater: slicer '{name}' cache has no selectable items.");
                _package.SetPart(part, UpdaterXmlUtils.SaveDocument(doc));
                return;
            }
        }
        throw new InvalidDataException($"XlsxUpdater: slicer cache '{found.CacheName}' was not found.");
    }

    /// <summary>Sets a timeline's caption in its part.</summary>
    public void SetTimelineCaption(string name, string caption)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(caption);
        var found = FindDrawingObjectPart(name, timeline: true);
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
        var found = FindDrawingObjectPart(name, timeline: true);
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
                throw new InvalidDataException($"XlsxUpdater: timeline cache '{found.CacheName}' has no bounds element.");
            if (start is { } s)
                UpdaterXmlUtils.SetAttribute(bounds, "startDate", Format(s));
            if (end is { } e)
                UpdaterXmlUtils.SetAttribute(bounds, "endDate", Format(e));
            _package.SetPart(part, UpdaterXmlUtils.SaveDocument(doc));
            return;
        }
        throw new InvalidDataException($"XlsxUpdater: timeline cache '{found.CacheName}' was not found.");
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
            if (string.Equals(NormalizePartTarget(drawingDirectory, target), located.ChartPart, StringComparison.Ordinal))
                rel.Remove();
        }
        updates[drawingRelsPath] = UpdaterXmlUtils.SaveXDocument(drawingRels);

        ChartEditing.RemoveChartFrame(_package, located, chartName);

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        RemovePartOverrides(types, removedParts);
        updates["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types);

        RecalculateXlsx(updates, removedParts);
        ApplyParts(updates, removedParts);
    }

    /// <summary>
    /// Replaces a pivot table's cache and table parts with a newly rendered
    /// definition (from the Workbook model's pivot editing): registers value
    /// number formats, preserves any slicer-binding extension in the cache
    /// definition, clears the old rendered range and writes the new one.
    /// </summary>
    internal void RerenderPivot(PivotRender render)
    {
        ThrowIfDisposed();
        string pivotName = render.Plan.Name;
        string? pivotPart = null;
        int cacheId = -1;
        string? oldLocationRef = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(doc, "pivotTableDefinition");
            if (root is not null && string.Equals(UpdaterXmlUtils.GetAttribute(root, "name"), pivotName, StringComparison.Ordinal))
            {
                pivotPart = part;
                cacheId = int.TryParse(UpdaterXmlUtils.GetAttribute(root, "cacheId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : -1;
                oldLocationRef = UpdaterXmlUtils.FirstDescendant(root, "location") is { } loc
                    ? UpdaterXmlUtils.GetAttribute(loc, "ref")
                    : null;
                break;
            }
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsxUpdater: pivot table '{pivotName}' was not found.");
        var idMatch = Regex.Match(pivotPart, @"pivotTable(\d+)\.xml$", RegexOptions.CultureInvariant);
        if (idMatch.Success)
            render.PivotId = int.Parse(idMatch.Groups[1].Value, CultureInfo.InvariantCulture);

        string? hostSheet = null;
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
                if (string.Equals(NormalizePartTarget(directory, target), pivotPart, StringComparison.Ordinal))
                {
                    hostSheet = sheetName;
                    break;
                }
            }
            if (hostSheet is not null)
                break;
        }
        if (hostSheet is null)
            throw new InvalidDataException($"XlsxUpdater: pivot table '{pivotName}' has no host worksheet.");

        string? cacheRelId = null;
        var workbookDoc = UpdaterXmlUtils.LoadDocument(_package.GetPart("xl/workbook.xml"));
        XmlElement? pivotCaches = UpdaterXmlUtils.FirstDescendant(workbookDoc, "pivotCaches");
        if (pivotCaches is not null)
        {
            foreach (XmlElement element in UpdaterXmlUtils.Descendants(pivotCaches, "pivotCache"))
            {
                if (int.TryParse(UpdaterXmlUtils.GetAttribute(element, "cacheId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) && id == cacheId)
                {
                    cacheRelId = UpdaterXmlUtils.GetAttribute(element, "r:id");
                    if (string.IsNullOrEmpty(cacheRelId))
                    {
                        foreach (XmlAttribute attr in element.Attributes)
                        {
                            if (attr.LocalName == "id")
                                cacheRelId = attr.Value;
                        }
                    }
                    break;
                }
            }
        }
        string? cachePart = null;
        if (cacheRelId is not null)
        {
            XDocument wbRels = CommentPartEditing.LoadRelationships(_package.GetPart("xl/_rels/workbook.xml.rels"));
            XElement wbRelsRoot = wbRels.Root!;
            XNamespace wbRelsNs = wbRelsRoot.Name.Namespace;
            foreach (XElement rel in wbRelsRoot.Elements(wbRelsNs + "Relationship"))
            {
                if (string.Equals(rel.Attribute("Id")?.Value, cacheRelId, StringComparison.Ordinal))
                {
                    cachePart = NormalizePartTarget("xl", rel.Attribute("Target")?.Value ?? string.Empty);
                    break;
                }
            }
        }
        if (cachePart is null || !_package.Contains(cachePart))
            throw new InvalidDataException($"XlsxUpdater: pivot cache for '{pivotName}' was not found.");

        (XmlDocument stylesDoc, XmlElement stylesRoot) = LoadStylesDocument();
        int?[] formatIds = render.Pivot.Values
            .Select(v => v.NumberFormat is null ? (int?)null : RegisterStylesNumberFormat(stylesDoc, stylesRoot, v.NumberFormat))
            .ToArray();
        _package.SetPart(_stylesPath!, UpdaterXmlUtils.SaveDocument(stylesDoc));

        string cacheXml = PivotXml.BuildCacheXml(render);
        string oldCacheXml = Encoding.UTF8.GetString(_package.GetPart(cachePart));
        int extStart = oldCacheXml.IndexOf("<extLst", StringComparison.Ordinal);
        int extEnd = oldCacheXml.IndexOf("</extLst>", StringComparison.Ordinal);
        if (extStart >= 0 && extEnd >= 0)
        {
            string ext = oldCacheXml[extStart..(extEnd + "</extLst>".Length)];
            cacheXml = cacheXml.Replace("</pivotCacheDefinition>", ext + "</pivotCacheDefinition>", StringComparison.Ordinal);
        }
        string tableXml = PivotXml.BuildTableXml(render, formatIds);
        _package.SetPart(cachePart, Encoding.UTF8.GetBytes(cacheXml));
        _package.SetPart(pivotPart, Encoding.UTF8.GetBytes(tableXml));

        var cells = new Dictionary<string, object?>(StringComparer.Ordinal);
        if (oldLocationRef is not null)
        {
            var bounds = A1Reference.ParseRangeBounds(oldLocationRef);
            long count = (long)(bounds.LastRow - bounds.FirstRow + 1) * (bounds.LastColumn - bounds.FirstColumn + 1);
            if (count > 1_000_000)
                throw new InvalidDataException($"XlsxUpdater: pivot location '{oldLocationRef}' is too large to clear.");
            for (int r = bounds.FirstRow; r <= bounds.LastRow; r++)
            {
                for (int c = bounds.FirstColumn; c <= bounds.LastColumn; c++)
                    cells[$"{UpdaterXmlUtils.ColumnToLetters(c)}{r + 1}"] = null;
            }
        }
        foreach ((int row, int column, object? value) in render.Cells)
            cells[$"{UpdaterXmlUtils.ColumnToLetters(column)}{row + 1}"] = value;
        UpdateCells(hostSheet, cells);
    }

    /// <summary>
    /// Surgical pivot value patch: rewrites the data fields (function,
    /// caption, number format) of an existing pivot table definition and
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
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(doc, "pivotTableDefinition");
            if (root is not null && string.Equals(UpdaterXmlUtils.GetAttribute(root, "name"), pivotName, StringComparison.Ordinal))
            {
                pivotPart = part;
                var dataFields = UpdaterXmlUtils.Descendants(root, "dataField").ToList();
                if (dataFields.Count != values.Count)
                    throw new InvalidDataException($"XlsxUpdater: pivot '{pivotName}' data field count changed; surgical patching requires the same count.");
                (XmlDocument stylesDoc, XmlElement stylesRoot) = LoadStylesDocument();
                bool stylesChanged = false;
                for (int i = 0; i < values.Count; i++)
                {
                    XmlElement dataField = dataFields[i];
                    if (values[i].Function == "sum")
                        dataField.RemoveAttribute("subtotal");
                    else
                        UpdaterXmlUtils.SetAttribute(dataField, "subtotal", values[i].Function);
                    if (values[i].Caption is not null)
                        UpdaterXmlUtils.SetAttribute(dataField, "name", values[i].Caption);
                    if (values[i].NumberFormat is { } format)
                    {
                        int id = RegisterStylesNumberFormat(stylesDoc, stylesRoot, format);
                        UpdaterXmlUtils.SetAttribute(dataField, "numFmtId", id.ToString(CultureInfo.InvariantCulture));
                        stylesChanged = true;
                    }
                    else
                    {
                        dataField.RemoveAttribute("numFmtId");
                    }
                }
                if (stylesChanged)
                    _package.SetPart(_stylesPath!, UpdaterXmlUtils.SaveDocument(stylesDoc));
                _package.SetPart(part, UpdaterXmlUtils.SaveDocument(doc));
                break;
            }
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsxUpdater: pivot table '{pivotName}' was not found.");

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
                if (string.Equals(NormalizePartTarget(directory, target), pivotPart, StringComparison.Ordinal))
                {
                    hostSheet = sheetName;
                    break;
                }
            }
            if (hostSheet is not null)
                break;
        }
        if (hostSheet is null)
            throw new InvalidDataException($"XlsxUpdater: pivot table '{pivotName}' has no host worksheet.");
        UpdateCells(hostSheet, cells);
    }

    /// <summary>
    /// Renames a pivot table everywhere it is referenced by name: the table
    /// definition and the pivot slicer/timeline cache definitions.
    /// </summary>
    public void RenamePivotTable(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        ArgumentException.ThrowIfNullOrWhiteSpace(newName);

        string? pivotPart = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(doc, "pivotTableDefinition");
            if (root is null)
                continue;
            string name = UpdaterXmlUtils.GetAttribute(root, "name");
            if (string.Equals(name, newName, StringComparison.Ordinal))
                throw new ArgumentException($"A pivot table named '{newName}' already exists.", nameof(newName));
            if (string.Equals(name, oldName, StringComparison.Ordinal))
                pivotPart = part;
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsxUpdater: pivot table '{oldName}' was not found.");

        var pivotDoc = UpdaterXmlUtils.LoadDocument(_package.GetPart(pivotPart));
        XmlElement pivotRoot = UpdaterXmlUtils.FirstDescendant(pivotDoc, "pivotTableDefinition")!;
        UpdaterXmlUtils.SetAttribute(pivotRoot, "name", newName);
        _package.SetPart(pivotPart, UpdaterXmlUtils.SaveDocument(pivotDoc));

        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/(slicerCaches|timelineCaches)/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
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

    /// <summary>
    /// Removes a pivot table: its part (and its cache part and workbook entry
    /// when no other pivot uses the cache), the sheet/workbook relationships
    /// and content-type overrides, and clears the rendered pivot range.
    /// Pivots referenced by slicer caches are refused.
    /// </summary>
    public void RemovePivotTable(string pivotName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(pivotName);

        string? pivotPart = null;
        int cacheId = -1;
        string? locationRef = null;
        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(doc, "pivotTableDefinition");
            if (root is not null && string.Equals(UpdaterXmlUtils.GetAttribute(root, "name"), pivotName, StringComparison.Ordinal))
            {
                pivotPart = part;
                cacheId = int.TryParse(UpdaterXmlUtils.GetAttribute(root, "cacheId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : -1;
                locationRef = UpdaterXmlUtils.FirstDescendant(root, "location") is { } loc
                    ? UpdaterXmlUtils.GetAttribute(loc, "ref")
                    : null;
                break;
            }
        }
        if (pivotPart is null)
            throw new KeyNotFoundException($"XlsxUpdater: pivot table '{pivotName}' was not found.");

        foreach (string part in _package.PartNames)
        {
            if (!Regex.IsMatch(part, @"^xl/slicerCaches/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            string xml = Encoding.UTF8.GetString(_package.GetPart(part));
            if (xml.Contains($"name=\"{pivotName}\"", StringComparison.Ordinal))
            {
                throw new UnsupportedFeatureException(
                    $"XlsxUpdater: pivot table '{pivotName}' is referenced by a slicer cache; removing it is not supported yet");
            }
        }

        string? hostSheet = null;
        string? hostRelsPath = null;
        string? hostRelId = null;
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
                if (string.Equals(NormalizePartTarget(directory, target), pivotPart, StringComparison.Ordinal))
                {
                    hostSheet = sheetName;
                    hostRelsPath = relsPath;
                    hostRelId = rel.Attribute("Id")?.Value;
                    rel.Remove();
                    _package.SetPart(relsPath, UpdaterXmlUtils.SaveXDocument(relsDoc));
                    break;
                }
            }
            if (hostSheet is not null)
                break;
        }

        bool cacheStillUsed = false;
        foreach (string part in _package.PartNames)
        {
            if (part == pivotPart || !Regex.IsMatch(part, @"^xl/pivotTables/[^/]+\.xml$", RegexOptions.CultureInvariant))
                continue;
            var doc = UpdaterXmlUtils.LoadDocument(_package.GetPart(part));
            XmlElement? root = UpdaterXmlUtils.FirstDescendant(doc, "pivotTableDefinition");
            if (root is not null
                && int.TryParse(UpdaterXmlUtils.GetAttribute(root, "cacheId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int otherId)
                && otherId == cacheId)
            {
                cacheStillUsed = true;
                break;
            }
        }

        var removedParts = new List<string> { pivotPart };
        string pivotRelsPath = CommentPartEditing.RelationshipsPathFor(pivotPart);
        if (_package.Contains(pivotRelsPath))
            removedParts.Add(pivotRelsPath);
        var updates = new Dictionary<string, byte[]>();
        if (!cacheStillUsed && cacheId >= 0)
        {
            var workbookDoc = UpdaterXmlUtils.LoadDocument(_package.GetPart("xl/workbook.xml"));
            XmlElement? pivotCaches = UpdaterXmlUtils.FirstDescendant(workbookDoc, "pivotCaches");
            XmlElement? cacheElement = null;
            string? cacheRelId = null;
            if (pivotCaches is not null)
            {
                foreach (XmlElement element in UpdaterXmlUtils.Descendants(pivotCaches, "pivotCache"))
                {
                    if (int.TryParse(UpdaterXmlUtils.GetAttribute(element, "cacheId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) && id == cacheId)
                    {
                        cacheElement = element;
                        cacheRelId = UpdaterXmlUtils.GetAttribute(element, "r:id");
                        if (string.IsNullOrEmpty(cacheRelId))
                        {
                            foreach (XmlAttribute attr in element.Attributes)
                            {
                                if (attr.LocalName == "id")
                                    cacheRelId = attr.Value;
                            }
                        }
                        break;
                    }
                }
            }
            if (cacheElement is not null)
            {
                cacheElement.ParentNode?.RemoveChild(cacheElement);
                if (pivotCaches is not null && !UpdaterXmlUtils.Descendants(pivotCaches, "pivotCache").Any())
                    pivotCaches.ParentNode?.RemoveChild(pivotCaches);
                updates["xl/workbook.xml"] = UpdaterXmlUtils.SaveDocument(workbookDoc);

                const string wbRelsPath = "xl/_rels/workbook.xml.rels";
                XDocument wbRels = CommentPartEditing.LoadRelationships(_package.GetPart(wbRelsPath));
                XElement wbRelsRoot = wbRels.Root!;
                XNamespace wbRelsNs = wbRelsRoot.Name.Namespace;
                string? cachePartPath = null;
                foreach (XElement rel in wbRelsRoot.Elements(wbRelsNs + "Relationship").ToList())
                {
                    if (string.Equals(rel.Attribute("Id")?.Value, cacheRelId, StringComparison.Ordinal))
                    {
                        string target = rel.Attribute("Target")?.Value ?? string.Empty;
                        cachePartPath = NormalizePartTarget("xl", target);
                        rel.Remove();
                    }
                }
                updates[wbRelsPath] = UpdaterXmlUtils.SaveXDocument(wbRels);
                if (cachePartPath is not null && _package.Contains(cachePartPath))
                {
                    removedParts.Add(cachePartPath);
                    _pivotCachePaths.Remove(cachePartPath);
                    if (cacheRelId is not null)
                        _relationshipTargets.Remove(cacheRelId);
                }
            }
        }

        XDocument types = CommentPartEditing.LoadContentTypes(_package.GetPart("[Content_Types].xml"));
        RemovePartOverrides(types, removedParts);
        updates["[Content_Types].xml"] = UpdaterXmlUtils.SaveXDocument(types);

        RecalculateXlsx(updates, removedParts);
        ApplyParts(updates, removedParts);

        if (hostSheet is not null && locationRef is not null)
        {
            var bounds = A1Reference.ParseRangeBounds(locationRef);
            long cellCount = (long)(bounds.LastRow - bounds.FirstRow + 1) * (bounds.LastColumn - bounds.FirstColumn + 1);
            if (cellCount > 1_000_000)
                throw new InvalidDataException($"XlsxUpdater: pivot location '{locationRef}' is too large to clear.");
            var cleared = new Dictionary<string, object?>();
            for (int r = bounds.FirstRow; r <= bounds.LastRow; r++)
            {
                for (int c = bounds.FirstColumn; c <= bounds.LastColumn; c++)
                    cleared[$"{UpdaterXmlUtils.ColumnToLetters(c)}{r + 1}"] = null;
            }
            UpdateCells(hostSheet, cleared);
        }
        _ = hostRelId;
        _ = hostRelsPath;
    }

    internal static string NormalizePartTarget(string baseDirectory, string target)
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

    /// <summary>Renames a sheet and rewrites references to it in formulas, defined names, hyperlinks and charts.</summary>
    public void RenameSheet(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        if (!_sheetNameToPath.ContainsKey(oldName))
            throw new KeyNotFoundException($"Worksheet not found: {oldName}");
        if (string.Equals(oldName, newName, StringComparison.Ordinal))
            return;
        CheckSheetName(newName, _sheetNames.Where(sheet => !string.Equals(sheet, oldName, StringComparison.Ordinal)));
        string xml = WorkbookXmlText();
        (string updated, bool found) = RenameSheetEntry(xml, oldName, newName);
        if (!found)
            throw new KeyNotFoundException($"Worksheet not found: {oldName}");
        updated = RenameDefinedNames(updated, oldName, newName);
        var updates = new Dictionary<string, byte[]>
        {
            ["xl/workbook.xml"] = Encoding.UTF8.GetBytes(updated),
        };
        foreach ((string part, byte[] bytes) in RenamedReferenceParts(oldName, newName))
            updates[part] = bytes;
        foreach ((string part, byte[] bytes) in RenamedChartParts(oldName, newName))
            updates[part] = bytes;
        ApplyParts(updates, []);
        _sheetNameToPath[newName] = _sheetNameToPath[oldName];
        _sheetNameToPath.Remove(oldName);
        List<string> order = _sheetNames
            .Select(sheet => string.Equals(sheet, oldName, StringComparison.Ordinal) ? newName : sheet)
            .ToList();
        if (_chartsheetNames.Remove(oldName))
            _chartsheetNames.Add(newName);
        RebuildSheetIndex(order, null);
    }

    /// <summary>Puts the sheets in <paramref name="order"/> (every sheet name, once).</summary>
    public void ReorderSheets(IEnumerable<string> order)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(order);
        List<string> newOrder = order.ToList();
        List<string> current = _sheetNames.ToList();
        if (!newOrder.OrderBy(name => name, StringComparer.Ordinal)
                .SequenceEqual(current.OrderBy(name => name, StringComparer.Ordinal)))
        {
            throw new ArgumentException("order must list every sheet exactly once");
        }
        if (newOrder.SequenceEqual(current))
            return;

        string xml = WorkbookXmlText();
        Match container = UpdaterXmlUtils.ElementPattern("sheets").Match(xml);
        if (!container.Success)
            throw new InvalidDataException("workbook.xml sheets element was not found");
        string body = container.Value;
        var byName = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (Match match in UpdaterXmlUtils.ElementPattern("sheet").Matches(body))
        {
            string? entryName = GetTagAttribute(match.Value, "name");
            if (entryName is not null)
                byName[entryName] = match.Value;
        }
        if (newOrder.Any(sheet => !byName.ContainsKey(sheet)))
            throw new ArgumentException("order must list every sheet exactly once");
        int openingEnd = body.IndexOf('>');
        int closingStart = body.LastIndexOf("</", StringComparison.Ordinal);
        if (openingEnd < 0 || closingStart < 0)
            throw new InvalidDataException("workbook.xml sheets element was not found");
        openingEnd++;
        string reorderedBody = body[..openingEnd]
            + string.Concat(newOrder.Select(sheet => byName[sheet]))
            + body[closingStart..];
        xml = xml[..container.Index] + reorderedBody + xml[(container.Index + container.Length)..];

        var mapping = new Dictionary<int, int>();
        for (int newIndex = 0; newIndex < newOrder.Count; newIndex++)
            mapping[current.IndexOf(newOrder[newIndex])] = newIndex;
        xml = UpdaterXmlUtils.ElementPattern("definedName").Replace(xml, match =>
            RemapLocalSheetId(match.Value, mapping));
        int active = GetActiveSheet();
        active = mapping.TryGetValue(active, out int mapped) ? mapped : active;
        IReadOnlyDictionary<string, string> states = GetSheetStates();
        xml = RemapActiveAndFirst(xml, mapping, newOrder, states, active);

        var updates = new Dictionary<string, byte[]> { ["xl/workbook.xml"] = Encoding.UTF8.GetBytes(xml) };
        var removedParts = new List<string>();
        RecalculateXlsx(updates, removedParts);
        ApplyParts(updates, removedParts);
        RebuildSheetIndex(newOrder, null);
    }

    private void RebuildSheetIndex(List<string> order, (string Name, string Path)? added)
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

    private static int? ParseIntAttribute(string? value)
        => int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : null;

    private static string OpeningTagOf(string fragment)
    {
        Match match = Regex.Match(fragment, "<[^>]+>", RegexOptions.CultureInvariant);
        if (!match.Success)
            throw new InvalidDataException("XML opening tag was not found.");
        return match.Value;
    }

    internal static void CheckSheetState(string state)
    {
        ArgumentNullException.ThrowIfNull(state);
        if (!SheetStates.Contains(state))
            throw new ArgumentException($"invalid sheet state '{state}'", nameof(state));
    }

    internal static void CheckSheetName(string name, IEnumerable<string> existing)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (name.Length is < 1 or > 31)
            throw new ArgumentException($"sheet name must be 1 to 31 characters, got '{name}'", nameof(name));
        string forbidden = new(name.Where(c => ":\\/?*[]".Contains(c)).Distinct().ToArray());
        if (forbidden.Length > 0)
        {
            throw new ArgumentException(
                $"sheet name '{name}' contains '{forbidden}', which Excel forbids", nameof(name));
        }
        if (name.Any(c => c < 0x20 || c is '\uFFFE' or '\uFFFF'))
            throw new ArgumentException($"sheet name '{name}' contains control characters", nameof(name));
        if (name[0] == '\'' || name[^1] == '\'')
            throw new ArgumentException($"sheet name '{name}' must not start or end with an apostrophe", nameof(name));
        if (string.Equals(name, "History", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("'History' is a sheet name Excel reserves", nameof(name));
        if (existing.Any(other => string.Equals(other, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"duplicate sheet name '{name}' (Excel ignores case)", nameof(name));
    }

    private string NextSheetPart()
    {
        int highest = 0;
        foreach (string part in _package.PartNames)
        {
            Match match = Regex.Match(part, @"^xl/worksheets/sheet(\d+)\.xml$", RegexOptions.CultureInvariant);
            if (match.Success && int.TryParse(match.Groups[1].Value, out int number))
                highest = Math.Max(highest, number);
        }
        return $"xl/worksheets/sheet{highest + 1}.xml";
    }

    private static int NextRelationshipNumber(XDocument relationships)
    {
        XElement root = relationships.Root!;
        XNamespace ns = root.Name.Namespace;
        int highest = 0;
        foreach (XElement relationship in root.Elements(ns + "Relationship"))
        {
            string? id = relationship.Attribute("Id")?.Value;
            if (id is not null && Regex.IsMatch(id, @"^rId\d+$", RegexOptions.CultureInvariant)
                && int.TryParse(id[3..], out int number))
            {
                highest = Math.Max(highest, number);
            }
        }
        return highest + 1;
    }

    private static string WriteWorkbookView(string xml, int active, int? first)
    {
        Match view = UpdaterXmlUtils.ElementPattern("workbookView").Match(xml);
        if (!view.Success)
        {
            string firstAttribute = first is null ? string.Empty : $" firstSheet=\"{Math.Min(first.Value, active)}\"";
            string fragment = $"<bookViews xmlns=\"{UpdaterXmlUtils.SpreadsheetNamespace}\">"
                + $"<workbookView activeTab=\"{active}\"{firstAttribute}/></bookViews>";
            return UpdaterXmlUtils.ReplaceElement(xml, "bookViews", fragment, WorkbookViewSuccessors);
        }
        string opening = OpeningTagOf(view.Value);
        string updatedOpening = SetViewAttributes(opening, active, first);
        return xml[..view.Index] + updatedOpening + xml[(view.Index + opening.Length)..];
    }

    private static string SetViewAttributes(string opening, int active, int? first)
    {
        string updated = UpdaterXmlUtils.ReplaceTagAttribute(
            opening, "activeTab", active.ToString(CultureInfo.InvariantCulture));
        if (first is not null)
        {
            updated = UpdaterXmlUtils.ReplaceTagAttribute(
                updated, "firstSheet", Math.Min(first.Value, active).ToString(CultureInfo.InvariantCulture));
        }
        return updated;
    }

    private static string RemapActiveAndFirst(
        string xml,
        Dictionary<int, int> mapping,
        List<string> order,
        IReadOnlyDictionary<string, string> states,
        int active)
    {
        if (active < 0 || active >= order.Count
            || !string.Equals(states.GetValueOrDefault(order[active], "visible"), "visible", StringComparison.Ordinal))
        {
            active = 0;
            for (int place = 0; place < order.Count; place++)
            {
                if (string.Equals(states.GetValueOrDefault(order[place], "visible"), "visible", StringComparison.Ordinal))
                {
                    active = place;
                    break;
                }
            }
        }
        int? first = null;
        Match view = UpdaterXmlUtils.ElementPattern("workbookView").Match(xml);
        if (view.Success)
        {
            first = ParseIntAttribute(GetTagAttribute(OpeningTagOf(view.Value), "firstSheet"));
            if (first is not null)
                first = Math.Min(mapping.GetValueOrDefault(first.Value, 0), active);
        }
        return WriteWorkbookView(xml, active, first);
    }

    private static string SpliceSheetEntry(string xml, string fragment, int index)
    {
        Match container = UpdaterXmlUtils.ElementPattern("sheets").Match(xml);
        if (!container.Success)
            throw new InvalidDataException("workbook.xml sheets element was not found");
        string body = container.Value;
        MatchCollection rows = UpdaterXmlUtils.ElementPattern("sheet").Matches(body);
        int position;
        if (rows.Count == 0)
        {
            position = body.LastIndexOf("</", StringComparison.Ordinal);
            if (position < 0)
                position = body.Length;
        }
        else if (index < rows.Count)
        {
            position = rows[index].Index;
        }
        else
        {
            position = body.LastIndexOf("</", StringComparison.Ordinal);
            if (position < 0)
                position = body.Length;
        }
        string newBody = body[..position] + fragment + body[position..];
        return xml[..container.Index] + newBody + xml[(container.Index + container.Length)..];
    }

    private static (string Xml, string? RelationshipId) RemoveSheetEntry(string xml, string name)
    {
        foreach (Match match in UpdaterXmlUtils.ElementPattern("sheet").Matches(xml))
        {
            if (!string.Equals(GetTagAttribute(match.Value, "name"), name, StringComparison.Ordinal))
                continue;
            string? rid = null;
            foreach (var (attrName, attrValue) in ParseTagAttributes(match.Value))
            {
                string local = attrName[(attrName.LastIndexOf(':') + 1)..];
                if (local == "id")
                    rid = attrValue;
            }
            return (xml[..match.Index] + xml[(match.Index + match.Length)..], rid);
        }
        return (xml, null);
    }

    private static string StripLocalSheetNames(string xml, int removedIndex)
    {
        return UpdaterXmlUtils.ElementPattern("definedName").Replace(xml, match =>
        {
            string opening = OpeningTagOf(match.Value);
            int? localSheetId = ParseIntAttribute(GetTagAttribute(opening, "localSheetId"));
            if (localSheetId is null)
                return match.Value;
            if (localSheetId.Value == removedIndex)
                return string.Empty;
            if (localSheetId.Value > removedIndex)
            {
                return UpdaterXmlUtils.ReplaceTagAttribute(
                    opening, "localSheetId", (localSheetId.Value - 1).ToString(CultureInfo.InvariantCulture))
                    + match.Value[opening.Length..];
            }
            return match.Value;
        });
    }

    private static string RemapLocalSheetId(string elementXml, Dictionary<int, int> mapping)
    {
        string opening = OpeningTagOf(elementXml);
        int? old = ParseIntAttribute(GetTagAttribute(opening, "localSheetId"));
        if (old is null || !mapping.TryGetValue(old.Value, out int mapped))
            return elementXml;
        return UpdaterXmlUtils.ReplaceTagAttribute(
            opening, "localSheetId", mapped.ToString(CultureInfo.InvariantCulture))
            + elementXml[opening.Length..];
    }

    private static string SheetPartTarget(string sourcePart, string target)
    {
        if (target.StartsWith('/'))
            return NormalizePackagePath(target[1..]);
        string directory = UpdaterXmlUtils.GetDirectoryName(sourcePart);
        return NormalizePackagePath(directory.Length == 0 ? target : $"{directory}/{target}");
    }

    private static string NormalizePackagePath(string path)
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

    private bool SheetPartReferenced(string part, HashSet<string> skip)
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
                if (target is not null && string.Equals(SheetPartTarget(source, target), part, StringComparison.Ordinal))
                    return true;
            }
        }
        return false;
    }

    private void DropSheetPartTree(string part, List<string> removed, HashSet<string> skip)
    {
        if (removed.Contains(part) || !_package.Contains(part))
            return;
        removed.Add(part);
        string relsName = CommentPartEditing.RelationshipsPathFor(part);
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
                    targets.Add(SheetPartTarget(part, target));
            }
            removed.Add(relsName);
        }
        foreach (string target in targets)
        {
            if (!removed.Contains(target) && !SheetPartReferenced(target, skip))
                DropSheetPartTree(target, removed, skip);
        }
    }

    private static void RemovePartOverrides(XDocument types, IEnumerable<string> parts)
    {
        var names = new HashSet<string>(parts.Select(part => "/" + part), StringComparer.Ordinal);
        XElement root = types.Root!;
        XNamespace ns = root.Name.Namespace;
        foreach (XElement element in root.Elements(ns + "Override").ToList())
        {
            if (names.Contains(element.Attribute("PartName")?.Value ?? string.Empty))
                element.Remove();
        }
    }

    private static (string Xml, bool Found) RenameSheetEntry(string xml, string oldName, string newName)
    {
        foreach (Match match in UpdaterXmlUtils.ElementPattern("sheet").Matches(xml))
        {
            if (!string.Equals(GetTagAttribute(match.Value, "name"), oldName, StringComparison.Ordinal))
                continue;
            string opening = OpeningTagOf(match.Value);
            string renamed = UpdaterXmlUtils.ReplaceTagAttribute(opening, "name", newName);
            return (xml[..match.Index] + renamed + match.Value[opening.Length..]
                + xml[(match.Index + match.Length)..], true);
        }
        return (xml, false);
    }

    private static string RenameDefinedNames(string xml, string oldName, string newName)
    {
        return DefinedNameElementRegex.Replace(xml, match =>
            match.Groups[1].Value + RenameFormulaText(match.Groups[2].Value, oldName, newName) + match.Groups[3].Value);
    }

    private Dictionary<string, byte[]> RenamedReferenceParts(string oldName, string newName)
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (string name in _package.PartNames)
        {
            if (!Regex.IsMatch(name, @"^xl/(?:worksheets|chartsheets|tables)/[^/]+\.xml$",
                RegexOptions.CultureInvariant))
            {
                continue;
            }
            string xml = Encoding.UTF8.GetString(_package.GetPart(name));
            string updated = FormulaElementRegex.Replace(xml, match =>
                match.Groups[1].Value + RenameFormulaText(match.Groups[2].Value, oldName, newName) + match.Groups[3].Value);
            updated = HyperlinkLocationRegex.Replace(updated, match =>
            {
                string quoted = match.Groups[2].Value;
                string decoded = UnescapeXmlText(quoted[1..^1]);
                string renamed = RenameSheetReferences(decoded, oldName, newName);
                return string.Equals(renamed, decoded, StringComparison.Ordinal)
                    ? match.Value
                    : match.Groups[1].Value + "\"" + EscapeXmlAttributeValue(renamed) + "\"";
            });
            if (!string.Equals(updated, xml, StringComparison.Ordinal))
                parts[name] = Encoding.UTF8.GetBytes(updated);
        }
        return parts;
    }

    private Dictionary<string, byte[]> RenamedChartParts(string oldName, string newName)
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (string name in _package.PartNames)
        {
            if (!Regex.IsMatch(name, @"^xl/charts/chart[^/]*\.xml$", RegexOptions.CultureInvariant))
                continue;
            string xml = Encoding.UTF8.GetString(_package.GetPart(name));
            string updated = RenameChartXml(xml, oldName, newName);
            if (!string.Equals(updated, xml, StringComparison.Ordinal))
                parts[name] = Encoding.UTF8.GetBytes(updated);
        }
        return parts;
    }

    internal static string RenameChartXml(string xml, string oldName, string newName)
    {
        return ChartFormulaRegex.Replace(xml, match =>
        {
            string decoded = UnescapeXmlText(match.Groups[2].Value);
            string renamed = RenameSheetReferences(decoded, oldName, newName);
            return string.Equals(renamed, decoded, StringComparison.Ordinal)
                ? match.Value
                : match.Groups[1].Value + EscapeFormulaText(renamed) + match.Groups[3].Value;
        });
    }

    private static readonly Regex DefinedNameElementRegex = new(
        @"(<(?:[A-Za-z_][\w.-]*:)?definedName\b[^>]*>)(.*?)(</(?:[A-Za-z_][\w.-]*:)?definedName\s*>)",
        RegexOptions.CultureInvariant | RegexOptions.Singleline);

    private static readonly Regex FormulaElementRegex = new(
        @"(<(?:[A-Za-z_][\w.-]*:)?(?:f|formula|formula1|formula2|calculatedColumnFormula)\b[^>]*?(?<!/)>)"
        + @"(.*?)(</(?:[A-Za-z_][\w.-]*:)?(?:f|formula|formula1|formula2|calculatedColumnFormula)\s*>)",
        RegexOptions.CultureInvariant | RegexOptions.Singleline);

    private static readonly Regex HyperlinkLocationRegex = new(
        @"(<(?:[A-Za-z_][\w.-]*:)?hyperlink\b[^>]*?\blocation\s*=\s*)(""[^""]*""|'[^']*')",
        RegexOptions.CultureInvariant);

    private static readonly Regex ChartFormulaRegex = new(
        @"(<(?:\w+:)?f(?:\s[^>]*)?>)([^<]*)(</(?:\w+:)?f>)",
        RegexOptions.CultureInvariant);

    private static string RenameFormulaText(string text, string oldName, string newName)
    {
        string decoded = UnescapeXmlText(text);
        string renamed = RenameSheetReferences(decoded, oldName, newName);
        return string.Equals(renamed, decoded, StringComparison.Ordinal) ? text : EscapeFormulaText(renamed);
    }

    internal static string UnescapeXmlText(string text)
    {
        var builder = new StringBuilder(text.Length);
        int index = 0;
        while (index < text.Length)
        {
            if (text[index] == '&')
            {
                int semi = text.IndexOf(';', index);
                if (semi > index && semi - index <= 10)
                {
                    string entity = text[(index + 1)..semi];
                    string? decoded = entity switch
                    {
                        "amp" => "&",
                        "lt" => "<",
                        "gt" => ">",
                        "quot" => "\"",
                        "apos" => "'",
                        _ => null,
                    };
                    if (decoded is null && entity.StartsWith('#'))
                    {
                        bool hex = entity.Length > 1 && entity[1] == 'x';
                        if (TryCodePoint(hex ? entity[2..] : entity[1..], hex ? 16 : 10, out int codePoint))
                            decoded = char.ConvertFromUtf32(codePoint);
                    }
                    if (decoded is not null)
                    {
                        builder.Append(decoded);
                        index = semi + 1;
                        continue;
                    }
                }
            }
            builder.Append(text[index]);
            index++;
        }
        return builder.ToString();
    }

    private static bool TryCodePoint(string digits, int radix, out int codePoint)
    {
        codePoint = 0;
        if (digits.Length == 0)
            return false;
        if (!int.TryParse(digits, radix == 16 ? NumberStyles.HexNumber : NumberStyles.Integer,
            CultureInfo.InvariantCulture, out codePoint))
        {
            return false;
        }
        return codePoint is >= 0 and <= 0x10FFFF;
    }

    private static readonly Regex SheetReferenceRegex = new(
        @"(""(?:[^""]|"")*"")|('(?:[^']|'')+'|(?<![\w.\]])[^\s'!""()+\-*/^&=<>,;:{}%\[\]]+(?::[^\s'!""()+\-*/^&=<>,;:{}%\[\]]+)?)!",
        RegexOptions.CultureInvariant);

    private static readonly Regex PlainSheetNameRegex = new(@"^[A-Za-z_À-￿][\w.]*$",
        RegexOptions.CultureInvariant);

    private static readonly Regex CellLikeNameRegex = new(@"^(?:[A-Za-z]{1,3}\d+|[RrCc]\d*|[Rr]\d*[Cc]\d*)$",
        RegexOptions.CultureInvariant);

    private static string SheetPrefix(string name)
        => PlainSheetNameRegex.IsMatch(name) && !CellLikeNameRegex.IsMatch(name)
            ? name
            : "'" + name.Replace("'", "''", StringComparison.Ordinal) + "'";

    internal static string RenameSheetReferences(string formula, string oldName, string newName)
    {
        string folded = oldName.ToLowerInvariant();
        return SheetReferenceRegex.Replace(formula, match =>
        {
            if (match.Groups[1].Success)
                return match.Value;
            string prefix = match.Groups[2].Value;
            bool quoted = prefix.StartsWith('\'');
            string[] names = (quoted
                ? prefix[1..^1].Replace("''", "'", StringComparison.Ordinal)
                : prefix).Split(':');
            string lead = string.Empty;
            if (!quoted && names.Length == 2 && !string.Equals(SheetPrefix(names[0]), names[0], StringComparison.Ordinal))
            {
                lead = names[0] + ":";
                names = names[1..];
            }
            if (!names.Any(name => string.Equals(name.ToLowerInvariant(), folded, StringComparison.Ordinal)))
                return match.Value;
            string[] renamed = names
                .Select(name => string.Equals(name.ToLowerInvariant(), folded, StringComparison.Ordinal) ? newName : name)
                .ToArray();
            if (renamed.All(name => string.Equals(SheetPrefix(name), name, StringComparison.Ordinal)))
                return lead + string.Join(":", renamed) + "!";
            return lead + "'" + string.Join(":", renamed).Replace("'", "''", StringComparison.Ordinal) + "'!";
        });
    }

    private void RecalculateXlsx(Dictionary<string, byte[]> updates, List<string> removed)
    {
        const string workbookPath = "xl/workbook.xml";
        string xml = updates.TryGetValue(workbookPath, out byte[]? pending)
            ? Encoding.UTF8.GetString(pending)
            : Encoding.UTF8.GetString(_package.GetPart(workbookPath));
        xml = PatchCalcPr(xml);
        updates[workbookPath] = Encoding.UTF8.GetBytes(xml);

        const string relsPath = "xl/_rels/workbook.xml.rels";
        byte[]? relsBytes = updates.TryGetValue(relsPath, out byte[]? pendingRels)
            ? pendingRels
            : _package.TryGetPart(relsPath);
        if (relsBytes is null)
            return;
        XDocument rels;
        using (var relsStream = new MemoryStream(relsBytes))
            rels = XDocument.Load(relsStream);
        XElement root = rels.Root!;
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
                partPath = UpdaterXmlUtils.ResolvePartPath("xl", target);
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
                XDocument types;
                using (var typesStream = new MemoryStream(contentTypes))
                    types = XDocument.Load(typesStream);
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

    private static string PatchCalcPr(string xml)
    {
        var calcPrMatch = Regex.Match(xml, "<(?<prefix>[A-Za-z_][A-Za-z0-9_.-]*:)?calcPr\\b[^>]*>",
            RegexOptions.CultureInvariant | RegexOptions.Singleline);
        var attrs = new List<(string Name, string Value)>();
        if (calcPrMatch.Success)
        {
            foreach (var (name, value) in ParseTagAttributes(calcPrMatch.Value))
            {
                if (!name.StartsWith("xmlns", StringComparison.Ordinal))
                    attrs.Add((name, value));
            }
        }
        void SetAttr(string name, string value)
        {
            int existing = attrs.FindIndex(attr => attr.Name == name);
            if (existing >= 0)
                attrs[existing] = (name, value);
            else
                attrs.Add((name, value));
        }
        SetAttr("fullCalcOnLoad", "1");
        SetAttr("forceFullCalc", "1");
        SetAttr("calcMode", "auto");
        string fragment = "<calcPr xmlns=\"" + UpdaterXmlUtils.SpreadsheetNamespace + "\""
            + string.Concat(attrs.Select(attr => $" {attr.Name}=\"{EscapeXmlAttributeValue(attr.Value)}\""))
            + "/>";

        if (calcPrMatch.Success)
        {
            int elementEnd = calcPrMatch.Index + calcPrMatch.Length;
            if (!calcPrMatch.Value.EndsWith("/>", StringComparison.Ordinal))
            {
                string closeTag = $"</{calcPrMatch.Groups["prefix"].Value}calcPr>";
                int closeIndex = xml.IndexOf(closeTag, elementEnd, StringComparison.Ordinal);
                if (closeIndex >= 0)
                    elementEnd = closeIndex + closeTag.Length;
            }
            return xml[..calcPrMatch.Index] + fragment + xml[elementEnd..];
        }

        string[] anchors = ["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
            "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];
        foreach (string anchor in anchors)
        {
            var anchorMatch = Regex.Match(xml, $"<(?<prefix>[A-Za-z_][A-Za-z0-9_.-]*:)?{anchor}\\b",
                RegexOptions.CultureInvariant);
            if (anchorMatch.Success)
                return xml[..anchorMatch.Index] + fragment + xml[anchorMatch.Index..];
        }
        var workbookClose = Regex.Match(xml, "</(?<prefix>[A-Za-z_][A-Za-z0-9_.-]*:)?workbook\\s*>",
            RegexOptions.CultureInvariant);
        if (workbookClose.Success)
            return xml[..workbookClose.Index] + fragment + xml[workbookClose.Index..];
        throw new InvalidDataException("XLSX workbook.xml has no closing workbook element.");
    }

    private sealed record XlsxSheetScan(
        List<(int FirstRow, int LastRow, int FirstColumn, int LastColumn)> Merges,
        List<((int FirstRow, int LastRow, int FirstColumn, int LastColumn) Bounds, int Order)> Arrays,
        int? SharedHitOrder,
        List<(string Reference, string? Kind, bool HasFormula)> Edited);

    private static XlsxSheetScan ScanSheetCells(string xml, IEnumerable<string> targetReferences)
    {
        var targets = new HashSet<string>(targetReferences, StringComparer.Ordinal);
        var merges = new List<(int, int, int, int)>();
        foreach (Match match in Regex.Matches(xml, "<(?:[A-Za-z_][A-Za-z0-9_.-]*:)?mergeCell\\b[^>]*>",
            RegexOptions.CultureInvariant | RegexOptions.Singleline))
        {
            string? reference = GetTagAttribute(match.Value, "ref");
            if (reference is not null)
            {
                var bounds = A1Reference.ParseRangeBounds(reference);
                merges.Add((bounds.FirstRow, bounds.LastRow, bounds.FirstColumn, bounds.LastColumn));
            }
        }

        Match sheetDataOpen = UpdaterXmlUtils.FindStartTag(xml, "sheetData");
        string prefix = UpdaterXmlUtils.PrefixFromTag(sheetDataOpen);
        int contentStart = sheetDataOpen.Index + sheetDataOpen.Length;
        int contentEnd = sheetDataOpen.Value.EndsWith("/>", StringComparison.Ordinal)
            ? contentStart
            : xml.IndexOf($"</{prefix}sheetData>", contentStart, StringComparison.Ordinal);
        if (contentEnd < 0)
            throw new InvalidDataException("XLSX worksheet sheetData element was not found.");

        var arrays = new List<((int, int, int, int), int)>();
        int? sharedHitOrder = null;
        var edited = new List<(string, string?, bool)>();
        int order = 0;
        int sequentialRow = 1;
        foreach (var row in FindXmlElements(xml, contentStart, contentEnd, prefix, "row"))
        {
            string? rowRefText = GetTagAttribute(row.OpeningTag, "r");
            int rowNumber = rowRefText is not null
                && int.TryParse(rowRefText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedRow)
                ? parsedRow
                : sequentialRow;
            sequentialRow = rowNumber + 1;
            int nextColumn = 0;
            foreach (var cell in FindXmlElements(xml, row.OpenTagEnd, row.InnerEnd, prefix, "c"))
            {
                string? cellRefText = GetTagAttribute(cell.OpeningTag, "r");
                int column;
                int cellRow;
                string canonical;
                if (cellRefText is not null && UpdaterXmlUtils.TryParseCellReference(cellRefText, out int parsedCol, out int parsedRowNumber))
                {
                    column = parsedCol;
                    cellRow = parsedRowNumber - 1;
                    canonical = UpdaterXmlUtils.ColumnToLetters(column) + parsedRowNumber.ToString(CultureInfo.InvariantCulture);
                }
                else
                {
                    column = nextColumn;
                    cellRow = rowNumber - 1;
                    canonical = UpdaterXmlUtils.ColumnToLetters(column) + rowNumber.ToString(CultureInfo.InvariantCulture);
                }
                nextColumn = column + 1;

                string inner = xml[cell.OpenTagEnd..cell.InnerEnd];
                string? formulaTag = FindChildElementOpeningTag(inner, prefix, "f");
                bool hasFormula = formulaTag is not null;
                if (hasFormula)
                {
                    string? formulaType = GetTagAttribute(formulaTag, "t");
                    if (formulaType == "array" || formulaType == "dataTable")
                    {
                        string? rangeRef = GetTagAttribute(formulaTag, "ref");
                        if (rangeRef is not null)
                        {
                            var bounds = A1Reference.ParseRangeBounds(rangeRef);
                            arrays.Add(((bounds.FirstRow, bounds.LastRow, bounds.FirstColumn, bounds.LastColumn), order));
                        }
                    }
                    else if (formulaType == "shared")
                    {
                        sharedHitOrder ??= order;
                    }
                }
                if (targets.Contains(canonical))
                    edited.Add((canonical, GetTagAttribute(cell.OpeningTag, "t"), hasFormula));
                order++;
            }
        }
        return new XlsxSheetScan(merges, arrays, sharedHitOrder, edited);
    }

    private static void RefuseFormulaGroupEdits(
        XlsxSheetScan scan,
        Dictionary<string, object?> values,
        Dictionary<string, (int Column, int Row)> coords)
    {
        var replacements = new Dictionary<(int, int), (int, int, int, int)>();
        foreach (var (reference, value) in values)
        {
            var bounds = value switch
            {
                ArrayFormula arrayFormula => A1Reference.ParseRangeBounds(arrayFormula.Ref),
                DataTableFormula dataTable => A1Reference.ParseRangeBounds(dataTable.Ref),
                _ => default,
            };
            if (value is ArrayFormula or DataTableFormula)
                replacements[coords[reference]] = (bounds.FirstRow, bounds.LastRow, bounds.FirstColumn, bounds.LastColumn);
        }

        foreach (var (bounds, order) in scan.Arrays)
        {
            if (scan.SharedHitOrder is int sharedHit && sharedHit < order)
                break;
            foreach (var (reference, _) in values)
            {
                var (col, row) = coords[reference];
                if (bounds.FirstColumn <= col && col <= bounds.LastColumn
                    && bounds.FirstRow <= row && row <= bounds.LastRow)
                {
                    if (replacements.TryGetValue((col, row), out var replacement) && replacement == bounds)
                        continue;
                    throw new ArgumentException("editing members of array/data-table formulas is unsupported");
                }
            }
        }
        if (scan.SharedHitOrder is not null)
            throw new ArgumentException("editing members of shared formula groups is unsupported");
    }

    private string RebuildSheetDataInner(
        string xml,
        int contentStart,
        int contentEnd,
        bool sheetDataSelfClosing,
        XlsxSheetScan scan,
        Dictionary<string, UpdaterRows.CellEdit> targets,
        Dictionary<string, (int Column, int Row)> coords,
        Dictionary<string, (string? Kind, string Content)> encoded,
        string prefix)
    {
        var byRow = new Dictionary<int, SortedDictionary<int, (string Reference, UpdaterRows.CellEdit Edit)>>();
        foreach (var (reference, edit) in targets)
        {
            var (col, row) = coords[reference];
            int rowNumber = row + 1;
            if (!byRow.TryGetValue(rowNumber, out var cells))
            {
                cells = new SortedDictionary<int, (string Reference, UpdaterRows.CellEdit Edit)>();
                byRow[rowNumber] = cells;
            }
            cells[col] = (reference, edit);
        }

        var existingRows = sheetDataSelfClosing
            ? new List<XmlElementSpan>()
            : FindXmlElements(xml, contentStart, contentEnd, prefix, "row");
        var rowNumbers = new List<int>(existingRows.Count);
        int sequentialRow = 1;
        foreach (var row in existingRows)
        {
            string? rowRefText = GetTagAttribute(row.OpeningTag, "r");
            int rowNumber = rowRefText is not null
                && int.TryParse(rowRefText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed)
                ? parsed
                : sequentialRow;
            sequentialRow = rowNumber + 1;
            rowNumbers.Add(rowNumber);
        }
        var existingRowNumbers = new HashSet<int>(rowNumbers);

        var builder = new StringBuilder();
        int cursor = contentStart;
        var pendingNewRows = byRow.Keys.Where(rowNumber => !existingRowNumbers.Contains(rowNumber))
            .OrderBy(rowNumber => rowNumber).ToList();
        int nextNewRow = 0;
        for (int rowIndex = 0; rowIndex < existingRows.Count; rowIndex++)
        {
            var row = existingRows[rowIndex];
            int rowNumber = rowNumbers[rowIndex];
            builder.Append(xml, cursor, row.Start - cursor);
            while (nextNewRow < pendingNewRows.Count && pendingNewRows[nextNewRow] < rowNumber)
            {
                int newRowNumber = pendingNewRows[nextNewRow++];
                builder.Append(BuildNewRowXml(newRowNumber, byRow[newRowNumber], encoded, prefix));
            }
            if (byRow.TryGetValue(rowNumber, out var rowTargets))
            {
                builder.Append(PatchXlsxRow(xml, row, rowNumber, rowTargets, encoded, prefix));
            }
            else
            {
                builder.Append(xml, row.Start, row.End - row.Start);
            }
            cursor = row.End;
        }
        builder.Append(xml, cursor, contentEnd - cursor);
        while (nextNewRow < pendingNewRows.Count)
        {
            int newRowNumber = pendingNewRows[nextNewRow++];
            builder.Append(BuildNewRowXml(newRowNumber, byRow[newRowNumber], encoded, prefix));
        }
        return builder.ToString();
    }

    private string PatchXlsxRow(
        string xml,
        XmlElementSpan row,
        int rowNumber,
        SortedDictionary<int, (string Reference, UpdaterRows.CellEdit Edit)> rowTargets,
        Dictionary<string, (string? Kind, string Content)> encoded,
        string prefix)
    {
        var pending = new SortedDictionary<int, (string Reference, UpdaterRows.CellEdit Edit)>(rowTargets);
        string openingTag = Regex.Replace(row.OpeningTag, "\\s+spans\\s*=\\s*(\"[^\"]*\"|'[^']*')", string.Empty);
        bool selfClosing = row.SelfClosing;
        if (selfClosing)
            openingTag = openingTag[..^2] + ">";
        var builder = new StringBuilder(openingTag);
        int nextColumn = 0;
        if (!selfClosing)
        {
            foreach (var cell in FindXmlElements(xml, row.OpenTagEnd, row.InnerEnd, prefix, "c"))
            {
                string? cellRefText = GetTagAttribute(cell.OpeningTag, "r");
                int column;
                string canonical;
                if (cellRefText is not null && UpdaterXmlUtils.TryParseCellReference(cellRefText, out int parsedCol, out int parsedRow))
                {
                    column = parsedCol;
                    canonical = UpdaterXmlUtils.ColumnToLetters(column) + parsedRow.ToString(CultureInfo.InvariantCulture);
                }
                else
                {
                    column = nextColumn;
                    canonical = UpdaterXmlUtils.ColumnToLetters(column) + rowNumber.ToString(CultureInfo.InvariantCulture);
                }
                nextColumn = column + 1;

                foreach (int newColumn in pending.Keys.Where(candidate => candidate < column).ToList())
                {
                    var (newRef, newEdit) = pending[newColumn];
                    builder.Append(BuildXlsxCellXml(newRef, newEdit, encoded, prefix, null));
                    pending.Remove(newColumn);
                }

                if (pending.TryGetValue(column, out var target))
                {
                    pending.Remove(column);
                    string oldCellXml = xml[cell.Start..cell.End];
                    builder.Append(BuildXlsxCellXml(target.Reference, target.Edit, encoded, prefix, oldCellXml));
                }
                else
                {
                    builder.Append(xml, cell.Start, cell.End - cell.Start);
                }
            }
        }
        foreach (var (column, (reference, edit)) in pending)
        {
            _ = column;
            builder.Append(BuildXlsxCellXml(reference, edit, encoded, prefix, null));
        }
        builder.Append($"</{prefix}row>");
        return builder.ToString();
    }

    private string BuildNewRowXml(
        int rowNumber,
        SortedDictionary<int, (string Reference, UpdaterRows.CellEdit Edit)> cells,
        Dictionary<string, (string? Kind, string Content)> encoded,
        string prefix)
    {
        var builder = new StringBuilder();
        builder.Append($"<{prefix}row r=\"{rowNumber.ToString(CultureInfo.InvariantCulture)}\">");
        foreach (var (_, (reference, edit)) in cells)
            builder.Append(BuildXlsxCellXml(reference, edit, encoded, prefix, null));
        builder.Append($"</{prefix}row>");
        return builder.ToString();
    }

    private static string BuildXlsxCellXml(
        string reference,
        UpdaterRows.CellEdit edit,
        Dictionary<string, (string? Kind, string Content)> encodedValues,
        string prefix,
        string? oldCellXml)
    {
        if (edit.Keep)
        {
            if (oldCellXml is null)
            {
                string styleAttr = edit.Style is { } style ? $" s=\"{style}\"" : string.Empty;
                return $"<{prefix}c r=\"{reference}\"{styleAttr}/>";
            }
            int openingEnd = oldCellXml.IndexOf('>');
            string opening = oldCellXml[..(openingEnd + 1)];
            if (edit.Style is { } keepStyle)
                opening = UpdaterXmlUtils.ReplaceTagAttribute(opening, "s", keepStyle.ToString(CultureInfo.InvariantCulture));
            return opening + oldCellXml[(openingEnd + 1)..];
        }

        var (kind, content) = encodedValues[reference];
        var attrs = new List<(string Name, string Value)>();
        if (oldCellXml is not null)
        {
            int openingEnd = oldCellXml.IndexOf('>');
            foreach (var (name, value) in ParseTagAttributes(oldCellXml[..(openingEnd + 1)]))
                attrs.Add((name, value));
        }
        void SetAttr(string name, string value)
        {
            int existing = attrs.FindIndex(attr => attr.Name == name);
            if (existing >= 0)
                attrs[existing] = (name, value);
            else
                attrs.Add((name, value));
        }
        SetAttr("r", reference);
        attrs.RemoveAll(attr => attr.Name is "t" or "cm");
        if (edit.Style is { } cellStyle)
            SetAttr("s", cellStyle.ToString(CultureInfo.InvariantCulture));
        if (kind is not null)
            SetAttr("t", kind);

        string openingTag = $"<{prefix}c"
            + string.Concat(attrs.Select(attr => $" {attr.Name}=\"{EscapeXmlAttributeValue(attr.Value)}\""))
            + ">";
        string preservedInner = string.Empty;
        if (oldCellXml is not null && !oldCellXml.EndsWith("/>", StringComparison.Ordinal))
        {
            int openingEnd = oldCellXml.IndexOf('>');
            int closeIndex = oldCellXml.LastIndexOf("</", StringComparison.Ordinal);
            if (closeIndex > openingEnd)
            {
                preservedInner = oldCellXml[(openingEnd + 1)..closeIndex];
                foreach (string tag in new[] { "f", "v", "is" })
                {
                    preservedInner = Regex.Replace(
                        preservedInner,
                        $"<{Regex.Escape(prefix)}{tag}(\\s[^>]*)?(?:/>|>[\\s\\S]*?</{Regex.Escape(prefix)}{tag}>)",
                        string.Empty);
                }
            }
        }
        return openingTag + content + preservedInner + $"</{prefix}c>";
    }

    private static string EscapeXmlAttributeValue(string value)
        => value.Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal)
            .Replace("\"", "&quot;", StringComparison.Ordinal);

    private static string EscapeFormulaText(string value)
        => value.Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal);

    private static void CheckCellFormulaText(string text)
    {
        XmlTextRules.CheckXmlText(text, "formula");
        if (text.Length > 8192)
            throw new ArgumentException("formula exceeds Excel's 8192-character limit");
    }

    private static void CheckCellTextLimit(string text)
    {
        XmlTextRules.CheckXmlText(text, "cell text");
        if (text.Length > 32767)
        {
            throw new ArgumentException(
                $"cell text exceeds Excel's 32767-character limit ({text.Length} UTF-16 code units)");
        }
    }

    private (string? Kind, string Content) EncodeCellXmlValue(object? value, string prefix)
    {
        if (value is null)
            return (null, string.Empty);
        if (value is ArrayFormula arrayFormula)
        {
            CheckCellFormulaText(arrayFormula.Text);
            return (null, $"<{prefix}f t=\"array\" ref=\"{EscapeXmlAttributeValue(arrayFormula.Ref)}\">{EscapeFormulaText(arrayFormula.Text)}</{prefix}f>");
        }
        if (value is DataTableFormula dataTable)
        {
            var attributes = new List<string> { "t=\"dataTable\"", $"ref=\"{EscapeXmlAttributeValue(dataTable.Ref)}\"" };
            if (dataTable.Dt2D) attributes.Add("dt2D=\"1\"");
            if (dataTable.Dtr) attributes.Add("dtr=\"1\"");
            if (dataTable.Del1) attributes.Add("del1=\"1\"");
            if (dataTable.Del2) attributes.Add("del2=\"1\"");
            if (dataTable.Ca) attributes.Add("ca=\"1\"");
            if (dataTable.R1 is not null) attributes.Add($"r1=\"{EscapeXmlAttributeValue(dataTable.R1)}\"");
            if (dataTable.R2 is not null) attributes.Add($"r2=\"{EscapeXmlAttributeValue(dataTable.R2)}\"");
            return (null, $"<{prefix}f {string.Join(" ", attributes)}/>");
        }
        if (value is Formula formula)
        {
            CheckCellFormulaText(formula.Text);
            object? cached = formula.Value;
            string? kind = cached is string ? "str" : null;
            if (cached is string cachedText)
                CheckCellTextLimit(cachedText);
            string content = $"<{prefix}f>{EscapeFormulaText(formula.Text)}</{prefix}f>";
            if (cached is not null)
            {
                string text = cached switch
                {
                    string s => UpdaterXmlUtils.EscapeXlsxText(s),
                    bool b => b ? "True" : "False",
                    DateTime dt => dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
                    DateTimeOffset dto => dto.DateTime.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
                    DateOnly d => d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                    float f => f.ToString("R", CultureInfo.InvariantCulture),
                    double dbl => dbl.ToString("R", CultureInfo.InvariantCulture),
                    decimal dec => dec.ToString(CultureInfo.InvariantCulture),
                    _ => Convert.ToString(cached, CultureInfo.InvariantCulture) ?? string.Empty,
                };
                content += $"<{prefix}v>{EscapeFormulaText(text)}</{prefix}v>";
            }
            return (kind, content);
        }
        if (value is bool boolean)
            return ("b", $"<{prefix}v>{(boolean ? 1 : 0)}</{prefix}v>");
        if (value is DateTime dateTime)
            return (null, $"<{prefix}v>{ToExcelDateSerial(dateTime).ToString("G17", CultureInfo.InvariantCulture)}</{prefix}v>");
        if (value is DateTimeOffset dateTimeOffset)
            return (null, $"<{prefix}v>{ToExcelDateSerial(dateTimeOffset.DateTime).ToString("G17", CultureInfo.InvariantCulture)}</{prefix}v>");
        if (value is DateOnly dateOnly)
            return (null, $"<{prefix}v>{ToExcelDateSerial(dateOnly.ToDateTime(TimeOnly.MinValue)).ToString("G17", CultureInfo.InvariantCulture)}</{prefix}v>");
        if (value is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal)
        {
            double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            if (!double.IsFinite(number))
                throw new ArgumentException("numeric cell values must be finite");
            string text = value switch
            {
                float f => f.ToString("R", CultureInfo.InvariantCulture),
                double dbl => dbl.ToString("R", CultureInfo.InvariantCulture),
                decimal dec => dec.ToString(CultureInfo.InvariantCulture),
                _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
            };
            return (null, $"<{prefix}v>{text}</{prefix}v>");
        }
        if (value is CellRichText richText)
            return ("inlineStr", $"<{prefix}is>{richText.RunsXml(prefix)}</{prefix}is>");
        if (value is string textValue)
        {
            CheckCellTextLimit(textValue);
            string escaped = EscapeFormulaText(EscapeXlsxTextValue(textValue));
            return ("inlineStr", $"<{prefix}is><{prefix}t xml:space=\"preserve\">{escaped}</{prefix}t></{prefix}is>");
        }
        throw new ArgumentException($"unsupported cell value: {value.GetType().Name}");
    }

    private static readonly Regex XstringPattern = new("_x([0-9A-Fa-f]{4})_", RegexOptions.CultureInvariant);

    private static string EscapeXlsxTextValue(string value)
        => value.IndexOf('_') < 0 ? value : XstringPattern.Replace(value, "_x005F_x$1_");

    private readonly record struct XmlElementSpan(int Start, int OpenTagEnd, int InnerEnd, int End, bool SelfClosing, string OpeningTag);

    private static int FindTagEnd(string xml, int start)
    {
        char quote = '\0';
        for (int i = start; i < xml.Length; i++)
        {
            char c = xml[i];
            if (quote != '\0')
            {
                if (c == quote)
                    quote = '\0';
            }
            else if (c is '"' or '\'')
            {
                quote = c;
            }
            else if (c == '>')
            {
                return i + 1;
            }
        }
        throw new InvalidDataException("Unterminated XML tag.");
    }

    private static List<XmlElementSpan> FindXmlElements(string xml, int start, int end, string prefix, string localName)
    {
        var result = new List<XmlElementSpan>();
        string openNeedle = "<" + prefix + localName;
        int position = start;
        while (position < end)
        {
            int tagStart = xml.IndexOf(openNeedle, position, StringComparison.Ordinal);
            if (tagStart < 0 || tagStart >= end)
                break;
            int afterName = tagStart + openNeedle.Length;
            if (afterName < xml.Length && xml[afterName] is not (' ' or '\t' or '\r' or '\n' or '/' or '>'))
            {
                position = afterName;
                continue;
            }
            int openTagEnd = FindTagEnd(xml, tagStart);
            string openingTag = xml[tagStart..openTagEnd];
            bool selfClosing = openingTag.EndsWith("/>", StringComparison.Ordinal);
            int innerEnd;
            int elementEnd;
            if (selfClosing)
            {
                innerEnd = openTagEnd;
                elementEnd = openTagEnd;
            }
            else
            {
                string closeTag = $"</{prefix}{localName}>";
                innerEnd = xml.IndexOf(closeTag, openTagEnd, StringComparison.Ordinal);
                if (innerEnd < 0 || innerEnd > end)
                    throw new InvalidDataException($"XML element '{localName}' is not closed.");
                elementEnd = innerEnd + closeTag.Length;
            }
            result.Add(new XmlElementSpan(tagStart, openTagEnd, innerEnd, elementEnd, selfClosing, openingTag));
            position = elementEnd;
        }
        return result;
    }

    private static string? FindChildElementOpeningTag(string innerXml, string prefix, string localName)
    {
        string needle = "<" + prefix + localName;
        int index = innerXml.IndexOf(needle, StringComparison.Ordinal);
        if (index < 0)
            return null;
        int afterName = index + needle.Length;
        if (afterName < innerXml.Length && innerXml[afterName] is not (' ' or '\t' or '\r' or '\n' or '/' or '>'))
            return null;
        int end = FindTagEnd(innerXml, index);
        return innerXml[index..end];
    }

    private static List<(string Name, string Value)> ParseTagAttributes(string tag)
    {
        var attrs = new List<(string, string)>();
        foreach (Match match in Regex.Matches(tag, "([\\w:.-]+)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')",
            RegexOptions.CultureInvariant))
        {
            attrs.Add((match.Groups[1].Value, match.Groups[2].Success ? match.Groups[2].Value : match.Groups[3].Value));
        }
        return attrs;
    }

    private static string? GetTagAttribute(string tag, string name)
    {
        foreach (Match match in Regex.Matches(tag, "([\\w:.-]+)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')",
            RegexOptions.CultureInvariant))
        {
            string attrName = match.Groups[1].Value;
            string local = attrName[(attrName.LastIndexOf(':') + 1)..];
            if (string.Equals(local, name, StringComparison.Ordinal))
                return match.Groups[2].Success ? match.Groups[2].Value : match.Groups[3].Value;
        }
        return null;
    }

    private StreamedSheetData WriteSheetDataFile(
        IDataReader reader,
        IReadOnlyList<object?[]> initialRows,
        IReadOnlyList<string>? headers,
        IReadOnlyDictionary<int, int> dataStyles,
        IReadOnlyDictionary<int, int> headerStyles,
        int? dateStyle,
        string prefix,
        string path)
    {
        using var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None,
            bufferSize: 1024 * 1024, FileOptions.SequentialScan);
        using var writer = new StreamWriter(output, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false), 65_536);

        int rowNumber = 1;
        int dataRowCount = 0;
        int totalRowCount = 0;
        int lastColumnIndex = -1;
        int pendingEmptyRows = 0;

        if (headers is not null)
        {
            WriteRowStart(writer, prefix, rowNumber);
            for (int column = 0; column < headers.Count; column++)
                writer.Write(BuildStringCell(headers[column], column, rowNumber, headerStyles.GetValueOrDefault(column), prefix));
            WriteRowEnd(writer, prefix);
            lastColumnIndex = headers.Count - 1;
            rowNumber++;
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
                WriteEmptyRow(writer, prefix, rowNumber++);
                pendingEmptyRows--;
                dataRowCount++;
                totalRowCount++;
                lastColumnIndex = Math.Max(lastColumnIndex, fieldCount - 1);
            }

            WriteRowStart(writer, prefix, rowNumber);
            for (int column = 0; column < fieldCount; column++)
            {
                object? value = UpdaterRows.Unwrap(rowValues[column]);
                if (UpdaterRows.IsEmpty(value))
                    continue;
                writer.Write(BuildValueCell(value!, column, rowNumber, dataStyles.GetValueOrDefault(column), dateStyle, prefix));
            }
            WriteRowEnd(writer, prefix);
            rowNumber++;
            dataRowCount++;
            totalRowCount++;
            lastColumnIndex = Math.Max(lastColumnIndex, fieldCount - 1);
        }

        foreach (object?[] initialRow in initialRows)
            WriteDataRow(initialRow);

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

        writer.Flush();
        return new StreamedSheetData(dataRowCount, totalRowCount, lastColumnIndex);
    }

    private static void WriteRowStart(TextWriter writer, string prefix, int rowNumber)
    {
        writer.Write('<');
        writer.Write(prefix);
        writer.Write("row r=\"");
        writer.Write(rowNumber.ToString(CultureInfo.InvariantCulture));
        writer.Write("\">");
    }

    private static void WriteRowEnd(TextWriter writer, string prefix)
    {
        writer.Write("</");
        writer.Write(prefix);
        writer.Write("row>");
    }

    private static void WriteEmptyRow(TextWriter writer, string prefix, int rowNumber)
    {
        WriteRowStart(writer, prefix, rowNumber);
        WriteRowEnd(writer, prefix);
    }

    private void PatchWorksheetXmlToFile(string xml, string sheetDataPath, string outputPath, StreamedSheetData data)
    {
        string dimension = data.TotalRowCount > 0 && data.LastColumnIndex >= 0
            ? $"A1:{UpdaterXmlUtils.ColumnToLetters(data.LastColumnIndex)}{data.TotalRowCount}"
            : "A1";
        Match root = UpdaterXmlUtils.FindStartTag(xml, "worksheet");
        Match? dimensionTag = FindOptionalStartTag(xml, "dimension");
        Match sheetDataOpen = UpdaterXmlUtils.FindStartTag(xml, "sheetData");
        string prefix = UpdaterXmlUtils.PrefixFromTag(sheetDataOpen);
        string closeTag = $"</{prefix}sheetData>";
        var replacements = new List<XmlReplacement>(3);

        if (dimensionTag is not null)
        {
            string replacement = UpdaterXmlUtils.ReplaceTagAttribute(dimensionTag.Value, "ref", dimension);
            replacements.Add(new XmlReplacement(dimensionTag.Index, dimensionTag.Length, replacement, null, null));
        }
        else
        {
            string rootPrefix = UpdaterXmlUtils.PrefixFromTag(root);
            string replacement = $"<{rootPrefix}dimension ref=\"{dimension}\"/>";
            replacements.Add(new XmlReplacement(root.Index + root.Length, 0, replacement, null, null));
        }

        string openTag = sheetDataOpen.Value;
        if (openTag.TrimEnd().EndsWith("/>", StringComparison.Ordinal))
        {
            string expandedOpenTag = openTag.TrimEnd()[..^2] + ">";
            replacements.Add(new XmlReplacement(
                sheetDataOpen.Index,
                sheetDataOpen.Length,
                expandedOpenTag,
                sheetDataPath,
                closeTag));
        }
        else
        {
            int contentStart = sheetDataOpen.Index + sheetDataOpen.Length;
            int contentEnd = xml.IndexOf(closeTag, contentStart, StringComparison.Ordinal);
            if (contentEnd < 0)
                throw new InvalidDataException("The XLSX worksheet sheetData element is not closed.");
            replacements.Add(new XmlReplacement(contentStart, contentEnd - contentStart, string.Empty, sheetDataPath, string.Empty));
        }

        Match? autoFilter = FindOptionalStartTag(xml, "autoFilter");
        if (autoFilter is not null)
        {
            string replacement = UpdaterXmlUtils.ReplaceTagAttribute(autoFilter.Value, "ref", dimension);
            replacements.Add(new XmlReplacement(autoFilter.Index, autoFilter.Length, replacement, null, null));
        }

        replacements.Sort(static (left, right) => left.Start.CompareTo(right.Start));
        using var destination = new FileStream(outputPath, FileMode.CreateNew, FileAccess.Write, FileShare.None,
            bufferSize: 1024 * 1024, FileOptions.SequentialScan);
        using var writer = new StreamWriter(destination, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false), 65_536);
        int position = 0;
        foreach (XmlReplacement replacement in replacements)
        {
            if (replacement.Start < position)
                throw new InvalidDataException("Overlapping worksheet XML replacements were detected.");

            writer.Write(xml.AsSpan(position, replacement.Start - position));
            if (replacement.PrefixText is not null)
                writer.Write(replacement.PrefixText);
            if (replacement.FilePath is not null)
            {
                writer.Flush();
                using var input = new FileStream(replacement.FilePath, FileMode.Open, FileAccess.Read, FileShare.Read,
                    bufferSize: 1024 * 1024, FileOptions.SequentialScan);
                input.CopyTo(destination, 1024 * 1024);
            }
            if (replacement.SuffixText is not null)
                writer.Write(replacement.SuffixText);
            position = replacement.Start + replacement.Length;
        }
        writer.Write(xml.AsSpan(position));
    }

    private SharedStringsCheckpoint CaptureSharedStringsCheckpoint()
    {
        if (_sharedStrings is null)
            return default;

        return new SharedStringsCheckpoint(
            _sharedStrings,
            _sharedStrings.Values.Count,
            _sharedStrings.TotalCount,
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

        SharedStringsState state = checkpoint.State;
        for (int i = state.Values.Count - 1; i >= checkpoint.ValueCount; i--)
            state.Index.Remove(state.Values[i]);
        if (state.Values.Count > checkpoint.ValueCount)
            state.Values.RemoveRange(checkpoint.ValueCount, state.Values.Count - checkpoint.ValueCount);
        state.TotalCount = checkpoint.TotalCount;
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
            // A failed staging operation may already have removed the file.
        }
    }

    private void LoadWorkbookStructure()
    {
        byte[]? relationships = _package.TryGetPart("xl/_rels/workbook.xml.rels");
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
            var targets = UpdaterXmlUtils.ReadRelationships(relationships, "xl/workbook.xml");
            foreach (var pair in targets)
            {
                _relationshipTargets[pair.Key] = pair.Value;
                if (pair.Value.EndsWith("sharedStrings.xml", StringComparison.OrdinalIgnoreCase))
                    _sharedStringsPath = pair.Value;
                else if (pair.Value.EndsWith("styles.xml", StringComparison.OrdinalIgnoreCase))
                    _stylesPath = pair.Value;
            }
        }

        var workbook = UpdaterXmlUtils.LoadDocument(_package.GetPart("xl/workbook.xml"));
        var workbookProperties = UpdaterXmlUtils.FirstDescendant(workbook, "workbookPr");
        string date1904 = workbookProperties is null ? string.Empty : UpdaterXmlUtils.GetAttribute(workbookProperties, "date1904");
        _uses1904DateSystem = string.Equals(date1904, "1", StringComparison.Ordinal) ||
            string.Equals(date1904, "true", StringComparison.OrdinalIgnoreCase);
        foreach (var sheet in UpdaterXmlUtils.Descendants(workbook, "sheet"))
        {
            string name = UpdaterXmlUtils.GetAttribute(sheet, "name");
            string relationshipId = UpdaterXmlUtils.GetAttribute(sheet, "id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
            if (string.IsNullOrEmpty(relationshipId))
                relationshipId = UpdaterXmlUtils.GetAttribute(sheet, "id");

            if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(relationshipId) ||
                !_relationshipTargets.TryGetValue(relationshipId, out string? location))
            {
                continue;
            }

            if (_sheetNameToPath.ContainsKey(name))
                throw new InvalidDataException($"The XLSX workbook contains duplicate worksheet name '{name}'.");
            _sheetNameToPath[name] = location;
            _sheetNames.Add(name);
            if (chartsheetRelIds.Contains(relationshipId))
                _chartsheetNames.Add(name);
        }

        foreach (string partName in _package.PartNames)
        {
            if (Regex.IsMatch(partName, @"^xl/pivotCache/pivotCacheDefinition\d*\.xml$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                _pivotCachePaths.Add(partName);
            else if (Regex.IsMatch(partName, @"^xl/pivotTables/pivotTable\d*\.xml$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                _pivotTablePaths.Add(partName);
        }

        if (_sheetNames.Count == 0)
            throw new InvalidDataException("The XLSX workbook contains no resolvable worksheets.");
    }

    private void EnsureSharedStringsLoaded()
    {
        if (_sharedStrings is not null || _sharedStringsPath is null)
            return;

        byte[]? bytes = _package.TryGetPart(_sharedStringsPath);
        if (bytes is null)
            return;

        var state = new SharedStringsState
        {
            Xml = Encoding.UTF8.GetString(bytes)
        };
        state.Values.AddRange(UpdaterXmlUtils.ParseSharedStringsXml(bytes));
        for (int i = 0; i < state.Values.Count; i++)
            state.Index.TryAdd(state.Values[i], i);

        var document = UpdaterXmlUtils.LoadDocument(bytes);
        var root = UpdaterXmlUtils.FirstDescendant(document, "sst");
        if (root is not null && int.TryParse(UpdaterXmlUtils.GetAttribute(root, "count"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int count))
            state.TotalCount = count;
        else
            state.TotalCount = 0;

        state.CommittedValueCount = state.Values.Count;
        _sharedStrings = state;
    }

    private int CountSharedStringReferences(string sheetXml)
    {
        if (_sharedStrings is null)
            return 0;

        var document = UpdaterXmlUtils.LoadDocument(Encoding.UTF8.GetBytes(sheetXml));
        var sheetData = UpdaterXmlUtils.FirstDescendant(document, "sheetData");
        if (sheetData is null)
            return 0;

        int count = 0;
        foreach (var cell in UpdaterXmlUtils.Descendants(sheetData, "c"))
        {
            if (UpdaterXmlUtils.GetAttribute(cell, "t") == "s")
                count++;
        }
        return count;
    }

    private void CommitSharedStrings()
    {
        if (_sharedStrings is null || !_sharedStrings.Dirty || _sharedStringsPath is null)
            return;

        string xml = _sharedStrings.Xml;
        Match rootMatch = UpdaterXmlUtils.FindStartTag(xml, "sst");
        string rootTag = rootMatch.Value;
        rootTag = UpdaterXmlUtils.ReplaceTagAttribute(rootTag, "count", _sharedStrings.TotalCount.ToString(CultureInfo.InvariantCulture));
        rootTag = UpdaterXmlUtils.ReplaceTagAttribute(rootTag, "uniqueCount", _sharedStrings.Values.Count.ToString(CultureInfo.InvariantCulture));
        xml = xml[..rootMatch.Index] + rootTag + xml[(rootMatch.Index + rootMatch.Length)..];

        Match updatedRoot = UpdaterXmlUtils.FindStartTag(xml, "sst");
        string prefix = UpdaterXmlUtils.PrefixFromTag(updatedRoot);
        string closing = $"</{prefix}sst>";
        int end = xml.LastIndexOf(closing, StringComparison.Ordinal);
        if (end < 0)
            throw new InvalidDataException("The XLSX Shared Strings part has no closing sst element.");

        var appended = new StringBuilder();
        for (int i = _sharedStrings.CommittedValueCount; i < _sharedStrings.Values.Count; i++)
        {
            string item = UpdaterXmlUtils.BuildSharedStringItem(_sharedStrings.Values[i]);
            if (!string.IsNullOrEmpty(prefix))
                item = item.Replace("<si>", $"<{prefix}si>", StringComparison.Ordinal)
                    .Replace("</si>", $"</{prefix}si>", StringComparison.Ordinal)
                    .Replace("<t", $"<{prefix}t", StringComparison.Ordinal)
                    .Replace("</t>", $"</{prefix}t>", StringComparison.Ordinal);
            appended.Append(item);
        }

        xml = xml[..end] + appended + xml[end..];
        _sharedStrings.Xml = xml;
        _sharedStrings.CommittedValueCount = _sharedStrings.Values.Count;
        _sharedStrings.Dirty = false;
        _package.SetPart(_sharedStringsPath, Encoding.UTF8.GetBytes(xml));
    }

    private (Dictionary<int, int> dataStyles, Dictionary<int, int> headerStyles) CollectExistingStyles(string sheetXml)
    {
        var dataCounts = new Dictionary<int, Dictionary<int, int>>();
        var headerStyles = new Dictionary<int, int>();
        var document = UpdaterXmlUtils.LoadDocument(Encoding.UTF8.GetBytes(sheetXml));
        var sheetData = UpdaterXmlUtils.FirstDescendant(document, "sheetData");
        if (sheetData is null)
            return ([], headerStyles);

        foreach (var cell in UpdaterXmlUtils.Descendants(sheetData, "c"))
        {
            string reference = UpdaterXmlUtils.GetAttribute(cell, "r");
            if (!UpdaterXmlUtils.TryParseCellReference(reference, out int column, out int row))
                continue;
            string styleText = UpdaterXmlUtils.GetAttribute(cell, "s");
            if (!int.TryParse(styleText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int style) || style < 0)
                style = 0;

            if (row == 1)
            {
                if (!headerStyles.ContainsKey(column))
                    headerStyles[column] = style;
                continue;
            }

            if (style <= 0)
                continue;
            if (!dataCounts.TryGetValue(column, out var styles))
            {
                styles = new Dictionary<int, int>();
                dataCounts[column] = styles;
            }
            styles[style] = styles.GetValueOrDefault(style) + 1;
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
        byte[]? bytes = _package.TryGetPart(_stylesPath);
        if (bytes is null)
            return null;

        var document = UpdaterXmlUtils.LoadDocument(bytes);
        var customDates = new HashSet<int>();
        var numberFormats = UpdaterXmlUtils.FirstDescendant(document, "numFmts");
        if (numberFormats is not null)
        {
            foreach (XmlNode child in numberFormats.ChildNodes)
            {
                if (child is not XmlElement format || format.LocalName != "numFmt")
                    continue;
                if (!int.TryParse(UpdaterXmlUtils.GetAttribute(format, "numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id))
                    continue;
                string code = UpdaterXmlUtils.GetAttribute(format, "formatCode").ToLowerInvariant();
                if (code.Contains("yy", StringComparison.Ordinal) || code.Contains("mm", StringComparison.Ordinal) ||
                    code.Contains("dd", StringComparison.Ordinal) || code.Contains("h:mm", StringComparison.Ordinal))
                {
                    customDates.Add(id);
                }
            }
        }

        var cellXfs = UpdaterXmlUtils.FirstDescendant(document, "cellXfs");
        if (cellXfs is null)
            return null;

        int index = 0;
        foreach (XmlNode child in cellXfs.ChildNodes)
        {
            if (child is not XmlElement xf || xf.LocalName != "xf")
                continue;
            _ = int.TryParse(UpdaterXmlUtils.GetAttribute(xf, "numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int numFmtId);
            bool isDate = (numFmtId >= 14 && numFmtId <= 22) ||
                          (numFmtId >= 45 && numFmtId <= 47) || customDates.Contains(numFmtId);
            if (isDate)
                return index;
            index++;
        }
        return null;
    }

    private string BuildSheetData(
        UpdaterRows data,
        IReadOnlyDictionary<int, int> dataStyles,
        IReadOnlyDictionary<int, int> headerStyles,
        int? dateStyle,
        out string elementPrefix)
    {
        // The caller supplies the prefix from the worksheet's sheetData tag. The
        // normal Open XML form uses the default namespace and therefore an empty prefix.
        elementPrefix = string.Empty;
        var builder = new StringBuilder();
        int rowNumber = 1;

        if (data.Headers is not null)
        {
            builder.Append("<row r=\"1\">");
            for (int column = 0; column < data.Headers.Count; column++)
                builder.Append(BuildStringCell(data.Headers[column], column, 1, headerStyles.GetValueOrDefault(column), string.Empty));
            builder.Append("</row>");
            rowNumber++;
        }

        foreach (var row in data.Rows)
        {
            builder.Append("<row r=\"").Append(rowNumber).Append("\">");
            for (int column = 0; column < row.Length; column++)
            {
                object? value = UpdaterRows.Unwrap(row[column]);
                if (UpdaterRows.IsEmpty(value))
                    continue;
                builder.Append(BuildValueCell(value!, column, rowNumber, dataStyles.GetValueOrDefault(column), dateStyle, string.Empty));
            }
            builder.Append("</row>");
            rowNumber++;
        }

        return builder.ToString();
    }

    private string BuildValueCell(object value, int column, int row, int style, int? dateStyle, string prefix)
    {
        string reference = $"{UpdaterXmlUtils.ColumnToLetters(column)}{row}";
        string styleAttribute = style > 0 ? $" s=\"{style}\"" : string.Empty;
        value = UpdaterRows.Unwrap(value)!;
        if (value is Formula or DataTableFormula or Hyperlink)
            throw new UnsupportedFeatureException("Writing formulas or hyperlinks through ReplaceSheetData is not supported; use UpdateCells for sparse edits or pass the cached value only.");

        if (value is DateTime dateTime)
        {
            try
            {
                double serial = ToExcelDateSerial(dateTime);
                if (double.IsFinite(serial))
                {
                    int dateCellStyle = style > 0 ? style : dateStyle ?? 0;
                    string dateStyleAttribute = dateCellStyle > 0 ? $" s=\"{dateCellStyle}\"" : string.Empty;
                    return $"<{prefix}c r=\"{reference}\"{dateStyleAttribute}><{prefix}v>{serial.ToString("R", CultureInfo.InvariantCulture)}</{prefix}v></{prefix}c>";
                }
            }
            catch (ArgumentException)
            {
                // Fall through and store an unrepresentable date as text.
            }
            return BuildStringCell(dateTime.ToString(CultureInfo.InvariantCulture), column, row, style, prefix);
        }

        if (value is DateTimeOffset dateTimeOffset)
            return BuildValueCell(dateTimeOffset.DateTime, column, row, style, dateStyle, prefix);

        if (value is bool boolean)
            return $"<{prefix}c r=\"{reference}\" t=\"b\"{styleAttribute}><{prefix}v>{(boolean ? 1 : 0)}</{prefix}v></{prefix}c>";

        if (TryConvertNumber(value, out double number))
        {
            if (double.IsFinite(number))
                return $"<{prefix}c r=\"{reference}\"{styleAttribute}><{prefix}v>{number.ToString("R", CultureInfo.InvariantCulture)}</{prefix}v></{prefix}c>";
            return BuildStringCell(number.ToString(CultureInfo.InvariantCulture), column, row, style, prefix);
        }

        string text = value switch
        {
            string stringValue => stringValue,
            char character => character.ToString(),
            byte[] bytes => Encoding.UTF8.GetString(bytes),
            Memory<byte> memory => Encoding.UTF8.GetString(memory.Span),
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty
        };
        return BuildStringCell(text, column, row, style, prefix);
    }

    private double ToExcelDateSerial(DateTime value)
    {
        const double DateSystemOffset = 1462d;
        return value.ToOADate() - (_uses1904DateSystem ? DateSystemOffset : 0d);
    }

    private string BuildStringCell(string value, int column, int row, int style, string prefix)
    {
        string reference = $"{UpdaterXmlUtils.ColumnToLetters(column)}{row}";
        string styleAttribute = style > 0 ? $" s=\"{style}\"" : string.Empty;
        string cellPrefix = prefix;
        if (_sharedStrings is null)
        {
            string preserve = UpdaterXmlUtils.ShouldPreserveWhitespace(value) ? " xml:space=\"preserve\"" : string.Empty;
            string escaped = UpdaterXmlUtils.EscapeXlsxText(value);
            return $"<{cellPrefix}c r=\"{reference}\" t=\"inlineStr\"{styleAttribute}><{cellPrefix}is><{cellPrefix}t{preserve}>{escaped}</{cellPrefix}t></{cellPrefix}is></{cellPrefix}c>";
        }

        if (!_sharedStrings.Index.TryGetValue(value, out int index))
        {
            index = _sharedStrings.Values.Count;
            _sharedStrings.Values.Add(value);
            _sharedStrings.Index[value] = index;
        }
        _sharedStrings.TotalCount++;
        _sharedStrings.Dirty = true;
        return $"<{cellPrefix}c r=\"{reference}\" t=\"s\"{styleAttribute}><{cellPrefix}v>{index}</{cellPrefix}v></{cellPrefix}c>";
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

    private string PatchWorksheetXml(string xml, string newSheetData, int totalRows, int lastColumn, string unusedPrefix)
    {
        string dimension = totalRows > 0 && lastColumn >= 0
            ? $"A1:{UpdaterXmlUtils.ColumnToLetters(lastColumn)}{totalRows}"
            : "A1";

        Match root = UpdaterXmlUtils.FindStartTag(xml, "worksheet");
        Match? dimensionTag = FindOptionalStartTag(xml, "dimension");
        if (dimensionTag is not null)
        {
            string replacement = UpdaterXmlUtils.ReplaceTagAttribute(dimensionTag.Value, "ref", dimension);
            xml = xml[..dimensionTag.Index] + replacement + xml[(dimensionTag.Index + dimensionTag.Length)..];
        }
        else
        {
            root = UpdaterXmlUtils.FindStartTag(xml, "worksheet");
            string prefix = UpdaterXmlUtils.PrefixFromTag(root);
            string dimensionElement = $"<{prefix}dimension ref=\"{dimension}\"/>";
            int insertion = root.Index + root.Length;
            xml = xml[..insertion] + dimensionElement + xml[insertion..];
        }

        Match sheetDataOpen = UpdaterXmlUtils.FindStartTag(xml, "sheetData");
        string prefixFromSheetData = UpdaterXmlUtils.PrefixFromTag(sheetDataOpen);
        string prefixedData = PrefixSheetData(newSheetData, prefixFromSheetData);
        if (sheetDataOpen.Value.TrimEnd().EndsWith("/>", StringComparison.Ordinal))
        {
            string openTag = sheetDataOpen.Value[..^2] + ">";
            string closeTag = $"</{prefixFromSheetData}sheetData>";
            xml = xml[..sheetDataOpen.Index] + openTag + prefixedData + closeTag + xml[(sheetDataOpen.Index + sheetDataOpen.Length)..];
        }
        else
        {
            string closeTag = $"</{prefixFromSheetData}sheetData>";
            int contentStart = sheetDataOpen.Index + sheetDataOpen.Length;
            int contentEnd = xml.IndexOf(closeTag, contentStart, StringComparison.Ordinal);
            if (contentEnd < 0)
                throw new InvalidDataException("The XLSX worksheet sheetData element is not closed.");
            xml = xml[..contentStart] + prefixedData + xml[contentEnd..];
        }

        Match? autoFilter = FindOptionalStartTag(xml, "autoFilter");
        if (autoFilter is not null)
        {
            string replacement = UpdaterXmlUtils.ReplaceTagAttribute(autoFilter.Value, "ref", dimension);
            xml = xml[..autoFilter.Index] + replacement + xml[(autoFilter.Index + autoFilter.Length)..];
        }
        return xml;
    }

    private static string PrefixSheetData(string sheetData, string prefix)
    {
        if (string.IsNullOrEmpty(prefix) || sheetData.Length == 0)
            return sheetData;
        return sheetData.Replace("<row ", $"<{prefix}row ", StringComparison.Ordinal)
            .Replace("</row>", $"</{prefix}row>", StringComparison.Ordinal)
            .Replace("<c ", $"<{prefix}c ", StringComparison.Ordinal)
            .Replace("</c>", $"</{prefix}c>", StringComparison.Ordinal)
            .Replace("><v>", $"><{prefix}v>", StringComparison.Ordinal)
            .Replace("</v>", $"</{prefix}v>", StringComparison.Ordinal)
            .Replace("><is>", $"><{prefix}is>", StringComparison.Ordinal)
            .Replace("</is>", $"</{prefix}is>", StringComparison.Ordinal)
            .Replace("><t", $"><{prefix}t", StringComparison.Ordinal)
            .Replace("</t>", $"</{prefix}t>", StringComparison.Ordinal);
    }

    private static Match? FindOptionalStartTag(string xml, string localName)
    {
        var regex = new Regex($"<(?<prefix>[A-Za-z_][A-Za-z0-9_.-]*:)?{Regex.Escape(localName)}\\b[^>]*>",
            RegexOptions.CultureInvariant | RegexOptions.Singleline);
        Match match = regex.Match(xml);
        return match.Success ? match : null;
    }

    private HashSet<string> UpdatePivotCaches(string sheetName, string dimension, int recordCount)
    {
        var affectedCacheIds = new HashSet<string>(StringComparer.Ordinal);
        bool affectedWithoutId = false;

        foreach (string path in _pivotCachePaths)
        {
            byte[] bytes = _package.GetPart(path);
            var document = UpdaterXmlUtils.LoadDocument(bytes);
            var root = UpdaterXmlUtils.FirstDescendant(document, "pivotCacheDefinition");
            if (root is null)
                continue;

            bool affected = false;
            foreach (var source in UpdaterXmlUtils.Descendants(document, "worksheetSource"))
            {
                if (!string.Equals(UpdaterXmlUtils.GetAttribute(source, "sheet"), sheetName, StringComparison.Ordinal))
                    continue;
                UpdaterXmlUtils.SetAttribute(source, "ref", dimension);
                affected = true;
            }
            if (!affected)
                continue;

            UpdaterXmlUtils.SetAttribute(root, "recordCount", recordCount.ToString(CultureInfo.InvariantCulture));
            UpdaterXmlUtils.SetAttribute(root, "refreshOnLoad", "1");
            string cacheId = UpdaterXmlUtils.GetAttribute(root, "cacheId");
            if (!string.IsNullOrEmpty(cacheId))
                affectedCacheIds.Add(cacheId);
            else
                affectedWithoutId = true;
            _package.SetPart(path, UpdaterXmlUtils.SaveDocument(document));
        }

        if (affectedWithoutId)
            affectedCacheIds.Add(string.Empty);
        return affectedCacheIds;
    }

    private void UpdatePivotTables(HashSet<string> affectedCacheIds)
    {
        if (affectedCacheIds.Count == 0)
            return;

        bool refreshAll = affectedCacheIds.Contains(string.Empty);
        foreach (string path in _pivotTablePaths)
        {
            byte[] bytes = _package.GetPart(path);
            var document = UpdaterXmlUtils.LoadDocument(bytes);
            var root = UpdaterXmlUtils.FirstDescendant(document, "pivotTableDefinition");
            if (root is null)
                continue;
            string cacheId = UpdaterXmlUtils.GetAttribute(root, "cacheId");
            if (!refreshAll && !affectedCacheIds.Contains(cacheId))
                continue;
            UpdaterXmlUtils.SetAttribute(root, "refreshOnLoad", "1");
            _package.SetPart(path, UpdaterXmlUtils.SaveDocument(document));
        }
    }

    private (XmlDocument Document, XmlElement Root) LoadStylesDocument()
    {
        if (_stylesPath is null || _package.TryGetPart(_stylesPath) is null)
            throw new InvalidDataException("XlsxUpdater: the workbook has no styles part.");
        XmlDocument document = UpdaterXmlUtils.LoadDocument(_package.GetPart(_stylesPath));
        XmlElement root = document.DocumentElement
            ?? throw new InvalidDataException("XlsxUpdater: the styles part has no root element.");
        return (document, root);
    }

    private static XmlElement EnsureStylesContainer(XmlDocument document, XmlElement root, string name, string? beforeName)
    {
        XmlElement? container = UpdaterXmlUtils.FirstDescendant(root, name);
        if (container is not null)
            return container;
        XmlElement created = document.CreateElement(name, root.NamespaceURI);
        XmlElement? before = beforeName is null ? null : UpdaterXmlUtils.FirstDescendant(root, beforeName);
        before ??= UpdaterXmlUtils.FirstDescendant(root, "tableStyles");
        if (before is not null)
            root.InsertBefore(created, before);
        else
            root.AppendChild(created);
        return created;
    }

    private static void AppendStylesXml(XmlDocument document, XmlElement root, XmlElement container, string xml)
    {
        if (!string.IsNullOrEmpty(root.NamespaceURI))
        {
            int gt = xml.IndexOf('>');
            if (gt >= 0)
            {
                int insert = gt;
                if (gt > 0 && xml[gt - 1] == '/')
                    insert = gt - 1;
                else
                {
                    int space = xml.IndexOf(' ');
                    if (space > 0 && space < gt)
                        insert = space;
                }
                xml = xml[..insert] + $" xmlns=\"{root.NamespaceURI}\"" + xml[insert..];
            }
        }
        var fragment = document.CreateDocumentFragment();
        fragment.InnerXml = xml;
        container.AppendChild(fragment);
    }

    private static void BumpStylesCount(XmlElement container)
    {
        int count = 0;
        foreach (XmlNode child in container.ChildNodes)
        {
            if (child is XmlElement)
                count++;
        }
        UpdaterXmlUtils.SetAttribute(container, "count", count.ToString(CultureInfo.InvariantCulture));
    }

    private static string NormalizeStylesXml(string xml)
        => Regex.Replace(xml.Trim(), @">\s+<", "><", RegexOptions.CultureInvariant);

    private static int RegisterStylesComponent(XmlDocument document, XmlElement root, string containerName, string childName, string beforeName, string xml)
    {
        XmlElement container = EnsureStylesContainer(document, root, containerName, beforeName);
        string wanted = NormalizeStylesXml(xml);
        int index = 0;
        foreach (XmlNode child in container.ChildNodes)
        {
            if (child is not XmlElement element || element.LocalName != childName)
                continue;
            if (NormalizeStylesXml(element.OuterXml) == wanted)
                return index;
            index++;
        }
        AppendStylesXml(document, root, container, xml);
        BumpStylesCount(container);
        return index;
    }

    private static int RegisterStylesNumberFormat(XmlDocument document, XmlElement root, string? format)
    {
        if (string.IsNullOrEmpty(format) || string.Equals(format, "General", StringComparison.OrdinalIgnoreCase))
            return 0;
        XmlElement numFmts = EnsureStylesContainer(document, root, "numFmts", "fonts");
        int nextId = 164;
        int? found = null;
        foreach (XmlElement existing in UpdaterXmlUtils.Descendants(numFmts, "numFmt"))
        {
            int id = int.TryParse(UpdaterXmlUtils.GetAttribute(existing, "numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : 0;
            nextId = Math.Max(nextId, id + 1);
            if (string.Equals(UpdaterXmlUtils.GetAttribute(existing, "formatCode"), format, StringComparison.Ordinal))
                found = id;
        }
        if (found is { } existingId)
            return existingId;
        AppendStylesXml(document, root, numFmts,
            $"<numFmt numFmtId=\"{nextId}\" formatCode=\"{StyleXml.EscapeAttribute(format)}\"/>");
        BumpStylesCount(numFmts);
        return nextId;
    }

    /// <summary>
    /// Appends a named style definition (<c>cellStyleXfs</c> + <c>cellStyles</c>)
    /// to the styles part, registering its font, fill, border and number format
    /// components first. Returns the new style XF index.
    /// </summary>
    public int AddNamedStyle(NamedStyle style)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(style);
        (XmlDocument document, XmlElement root) = LoadStylesDocument();

        XmlElement cellStyles = EnsureStylesContainer(document, root, "cellStyles", "dxfs");
        foreach (XmlElement existing in UpdaterXmlUtils.Descendants(cellStyles, "cellStyle"))
        {
            if (string.Equals(UpdaterXmlUtils.GetAttribute(existing, "name"), style.Name, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException($"A named style '{style.Name}' already exists.", nameof(style));
        }

        int fontId = style.Font is null
            ? 0
            : RegisterStylesComponent(document, root, "fonts", "font", "fills", StyleXml.FontXml(style.Font));
        int fillId = style.Fill is null
            ? 0
            : RegisterStylesComponent(document, root, "fills", "fill", "borders", StyleXml.FillXml(style.Fill));
        int borderId = style.Border is null
            ? 0
            : RegisterStylesComponent(document, root, "borders", "border", "cellStyleXfs", StyleXml.BorderXml(style.Border));
        int numFmtId = RegisterStylesNumberFormat(document, root, style.NumberFormat);

        XmlElement cellStyleXfs = EnsureStylesContainer(document, root, "cellStyleXfs", "cellXfs");
        int xfIndex = 0;
        foreach (XmlNode child in cellStyleXfs.ChildNodes)
        {
            if (child is XmlElement)
                xfIndex++;
        }
        Alignment? alignment = style.Alignment is { IsEmpty: false } ? style.Alignment : null;
        Protection? protection = style.Protection is { IsEmpty: false } ? style.Protection : null;
        var xf = new StringBuilder("<xf ");
        xf.Append($"numFmtId=\"{numFmtId}\" fontId=\"{fontId}\" fillId=\"{fillId}\" borderId=\"{borderId}\"");
        if (numFmtId != 0) xf.Append(" applyNumberFormat=\"1\"");
        if (fontId != 0) xf.Append(" applyFont=\"1\"");
        if (fillId != 0) xf.Append(" applyFill=\"1\"");
        if (borderId != 0) xf.Append(" applyBorder=\"1\"");
        if (alignment is not null) xf.Append(" applyAlignment=\"1\"");
        if (protection is not null) xf.Append(" applyProtection=\"1\"");
        xf.Append('>');
        xf.Append(StyleXml.AlignmentXml(alignment));
        xf.Append(StyleXml.ProtectionXml(protection));
        xf.Append("</xf>");
        AppendStylesXml(document, root, cellStyleXfs, xf.ToString());
        BumpStylesCount(cellStyleXfs);

        var cellStyle = new StringBuilder("<cellStyle ");
        cellStyle.Append($"name=\"{StyleXml.EscapeAttribute(style.Name)}\" xfId=\"{xfIndex}\"");
        if (style.BuiltinId is { } builtinId)
            cellStyle.Append($" builtinId=\"{builtinId}\"");
        if (style.Hidden)
            cellStyle.Append(" hidden=\"1\"");
        cellStyle.Append("/>");
        AppendStylesXml(document, root, cellStyles, cellStyle.ToString());
        BumpStylesCount(cellStyles);

        _package.SetPart(_stylesPath!, UpdaterXmlUtils.SaveDocument(document));
        return xfIndex;
    }

    private static int RegisterCellXfFromCellStyle(XmlDocument document, XmlElement root, CellStyle style)
    {
        int fontId = 0;
        if (StyleResolver.ResolveFont(style) is { } font)
            fontId = RegisterStylesComponent(document, root, "fonts", "font", "fills", StyleXml.FontXml(font));
        int fillId = 0;
        if (StyleResolver.ResolveFill(style) is { } fill)
            fillId = RegisterStylesComponent(document, root, "fills", "fill", "borders", StyleXml.FillXml(fill));
        int borderId = 0;
        if (StyleResolver.ResolveBorder(style) is { } border)
            borderId = RegisterStylesComponent(document, root, "borders", "border", "cellStyleXfs", StyleXml.BorderXml(border));
        int numFmtId = RegisterStylesNumberFormat(document, root, style.NumberFormat);
        Alignment? alignment = StyleResolver.ResolveAlignment(style);
        Protection? protection = StyleResolver.ResolveProtection(style);

        var xf = new StringBuilder("<xf ");
        xf.Append($"numFmtId=\"{numFmtId}\" fontId=\"{fontId}\" fillId=\"{fillId}\" borderId=\"{borderId}\" xfId=\"0\"");
        if (numFmtId != 0) xf.Append(" applyNumberFormat=\"1\"");
        if (fontId != 0) xf.Append(" applyFont=\"1\"");
        if (fillId != 0) xf.Append(" applyFill=\"1\"");
        if (borderId != 0) xf.Append(" applyBorder=\"1\"");
        if (alignment is not null) xf.Append(" applyAlignment=\"1\"");
        if (protection is not null) xf.Append(" applyProtection=\"1\"");
        if (style.QuotePrefix == true) xf.Append(" quotePrefix=\"1\"");
        if (style.PivotButton == true) xf.Append(" pivotButton=\"1\"");
        xf.Append('>');
        xf.Append(StyleXml.AlignmentXml(alignment));
        xf.Append(StyleXml.ProtectionXml(protection));
        xf.Append("</xf>");
        string xml = xf.ToString();

        XmlElement cellXfs = EnsureStylesContainer(document, root, "cellXfs", "cellStyles");
        string wanted = NormalizeStylesXml(xml);
        int index = 0;
        foreach (XmlNode child in cellXfs.ChildNodes)
        {
            if (child is not XmlElement element || element.LocalName != "xf")
                continue;
            if (NormalizeStylesXml(element.OuterXml) == wanted)
                return index;
            index++;
        }
        AppendStylesXml(document, root, cellXfs, xml);
        BumpStylesCount(cellXfs);
        return index;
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
        (XmlDocument document, XmlElement root) = LoadStylesDocument();
        var xfStyles = new Dictionary<string, int>(styles.Count, StringComparer.OrdinalIgnoreCase);
        foreach (var (reference, style) in styles)
        {
            ArgumentNullException.ThrowIfNull(style);
            xfStyles[reference] = RegisterCellXfFromCellStyle(document, root, style);
        }
        _package.SetPart(_stylesPath!, UpdaterXmlUtils.SaveDocument(document));
        UpdateCells(sheetName, cells, xfStyles);
    }

    private void ThrowIfDisposed()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
    }
}
