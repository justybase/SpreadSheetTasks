using SpreadSheetTasks.Helpers;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;

namespace SpreadSheetTasks
{
    public abstract class ExcelWriter : IDisposable
    {
        internal static readonly HashSet<string> _stringDb = ["nvarchar", "varchar", "char"];
        internal static readonly HashSet<Type> _stringTypes = [typeof(String), typeof(Char), typeof(Boolean)];

        internal Dictionary<string, int> _formatRegistry = new();
        internal Dictionary<string, int> _formatXfMap = new();
        internal int _nextNumFmtId = 165;
        internal int _nextXfIndex = 4;

        /// <summary>Custom fonts keyed by their resolved definition. Id 1 is the built-in bold font.</summary>
        internal Dictionary<Font, int> _fontRegistry = new() { [new Font(bold: true)] = 1 };
        /// <summary>Custom fills keyed by their resolved definition; ids start at 2 because 0 and 1 are built in.</summary>
        internal Dictionary<IFill, int> _fillRegistry = new();
        /// <summary>Custom borders keyed by their resolved definition; id 0 is the built-in empty border.</summary>
        internal Dictionary<Border, int> _borderRegistry = new();
        internal int _nextFontId = 2;
        private int _nextFillId = 2;
        private int _nextBorderId = 1;

        /// <summary>Cell style definitions, keyed by style and an optional built-in number-format id.</summary>
        internal Dictionary<(CellStyle Style, int NumFmtIdOverride), int> _styleXfMap = new();
        /// <summary>Components of every style XF, keyed by the XF index.</summary>
        internal Dictionary<int, StyleComponent> _styleComponents = new();

        internal List<StyleRange>? _styleRanges;
        internal CellStyle? _headerStyle;
        internal ResolvedSheetOptions? _activeSheetOptions;
        internal readonly Dictionary<int, PrintSettings> _sheetPrintSettings = new();
        internal readonly List<DefinedName> _definedNames = new();
        internal WorkbookProtection? _workbookProtection;
        internal int _nextTableId = 1;
        internal readonly HashSet<string> _tableNames = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<int> _seenCfPriorities = new();
        private readonly HashSet<int> _reservedCfPriorities = new();
        internal int _nextCfPriority = 1;
        internal bool _aborted;

        internal void MarkAborted() => _aborted = true;

        /// <summary>Number of leading rows treated as the header for the sheet being written.</summary>
        internal int CurrentHeaderRows => _activeSheetOptions?.Source.HeaderRows ?? 1;

        /// <summary>Checks the resolved options against what this writer's format can represent.</summary>
        internal virtual void EnsureSheetOptionsSupported(ResolvedSheetOptions options)
        {
        }
        /// <summary>Reused by <see cref="GetRowStyles"/>; only valid until the next call.</summary>
        private readonly Dictionary<int, CellStyle> _rowStylesScratch = new();

        internal bool _hasCustomFormats => _formatRegistry.Count > 0 || _styleComponents.Count > 0
            || _fontRegistry.Count > 1 || _fillRegistry.Count > 0 || _borderRegistry.Count > 0;

        internal int RegisterFormat(string formatString)
        {
            if (_formatXfMap.TryGetValue(formatString, out int xfIndex))
                return xfIndex;
            // A style may already have registered this format; reuse its id so both
            // XFs keep referencing a number format that is actually emitted.
            if (!_formatRegistry.TryGetValue(formatString, out int numFmtId))
            {
                numFmtId = _nextNumFmtId++;
                _formatRegistry[formatString] = numFmtId;
            }
            xfIndex = _nextXfIndex++;
            _formatXfMap[formatString] = xfIndex;
            return xfIndex;
        }

        /// <summary>Registers a number format string and returns its format id (without creating an XF).</summary>
        internal int RegisterNumberFormatId(string formatString)
        {
            if (!_formatRegistry.TryGetValue(formatString, out int numFmtId))
            {
                numFmtId = _nextNumFmtId++;
                _formatRegistry[formatString] = numFmtId;
            }
            return numFmtId;
        }

        /// <summary>Validates a style against what this writer's format can represent.</summary>
        internal virtual void ValidateStyle(CellStyle style)
        {
        }

        /// <summary>
        /// Registers a cell style and returns its cellXfs index. Fonts, fills, borders and
        /// number formats are deduplicated, so cells sharing a style share one Excel style record.
        /// </summary>
        /// <param name="style">The style to register.</param>
        /// <param name="numFmtIdOverride">
        /// Built-in number-format id (for example 14 for a date) used when the style does not
        /// set <see cref="CellStyle.NumberFormat"/> itself, so a styled date keeps looking like a date.
        /// </param>
        internal int RegisterStyle(CellStyle style, int numFmtIdOverride = 0)
        {
            ArgumentNullException.ThrowIfNull(style);
            ValidateStyle(style);
            int effectiveOverride = style.NumberFormat is null ? numFmtIdOverride : 0;
            var key = (style, effectiveOverride);
            if (_styleXfMap.TryGetValue(key, out int xfIndex))
                return xfIndex;

            int fontId = 0;
            Font? font = StyleResolver.ResolveFont(style);
            if (font is not null && !_fontRegistry.TryGetValue(font, out fontId))
            {
                fontId = _nextFontId++;
                _fontRegistry[font] = fontId;
            }

            int fillId = 0;
            IFill? fill = StyleResolver.ResolveFill(style);
            if (fill is not null && !_fillRegistry.TryGetValue(fill, out fillId))
            {
                fillId = _nextFillId++;
                _fillRegistry[fill] = fillId;
            }

            int borderId = 0;
            Border? border = StyleResolver.ResolveBorder(style);
            if (border is not null && !_borderRegistry.TryGetValue(border, out borderId))
            {
                borderId = _nextBorderId++;
                _borderRegistry[border] = borderId;
            }

            int numFmtId = 0;
            if (style.NumberFormat is not null)
            {
                if (!_formatRegistry.TryGetValue(style.NumberFormat, out numFmtId))
                {
                    numFmtId = _nextNumFmtId++;
                    _formatRegistry[style.NumberFormat] = numFmtId;
                }
            }
            else if (numFmtIdOverride != 0)
            {
                numFmtId = numFmtIdOverride;
            }

            xfIndex = _nextXfIndex++;
            _styleXfMap[key] = xfIndex;
            _styleComponents[xfIndex] = new StyleComponent(fontId, fillId, numFmtId, borderId, style);
            return xfIndex;
        }

        private readonly List<(NamedStyle Style, int XfIndex)> _namedStyleRegistrations = [];

        internal IReadOnlyList<(NamedStyle Style, int XfIndex)> NamedStyleRegistrations => _namedStyleRegistrations;

        /// <summary>
        /// Registers a named cell style, replacing any style with the same name.
        /// The definition is emitted in the styles part; cells carry the style's
        /// direct formatting (see <c>NamedStyle.ToCellStyle</c> via <see cref="StyledCell"/>).
        /// A style named "Normal" replaces the built-in Normal definition.
        /// </summary>
        public virtual void AddNamedStyle(NamedStyle style)
        {
            ArgumentNullException.ThrowIfNull(style);
            CellStyle cellStyle = style.ToCellStyle();
            ValidateStyle(cellStyle);
            int xfIndex = RegisterStyle(cellStyle);
            int existing = _namedStyleRegistrations.FindIndex(entry =>
                string.Equals(entry.Style.Name, style.Name, StringComparison.OrdinalIgnoreCase));
            if (existing >= 0)
                _namedStyleRegistrations[existing] = (style, xfIndex);
            else
                _namedStyleRegistrations.Add((style, xfIndex));
        }

        /// <summary>Stores the per-sheet header style and range styles selected by the caller.</summary>
        internal void SetStyles(CellStyle? headerStyle, IReadOnlyDictionary<string, CellStyle>? styles)
        {
            List<StyleRange>? parsedRanges = A1Reference.ParseStyleRanges(styles);
            if (headerStyle is not null)
            {
                ValidateStyle(headerStyle);
            }
            if (parsedRanges is not null)
            {
                foreach (StyleRange range in parsedRanges)
                {
                    ValidateStyle(range.Style);
                }
            }
            _headerStyle = headerStyle;
            _styleRanges = parsedRanges;
        }

        /// <summary>
        /// Validates sheet options and makes them active for the next sheet write.
        /// Runs before any row is written, so a rejected call leaves the writer usable.
        /// </summary>
        internal void SetSheetOptions(SheetOptions options)
        {
            var resolved = ResolvedSheetOptions.Resolve(options);
            ValidateTableNames(resolved.Tables);
            ValidateConditionalFormatPriorities(resolved.ConditionalFormats);
            EnsureSheetOptionsSupported(resolved);
            ReserveConditionalFormatPriorities(resolved.ConditionalFormats);
            _activeSheetOptions = resolved;
            SetStyles(options.HeaderStyle, options.Styles);
        }

        /// <summary>Checks whether this writer's format can emit user-defined names.</summary>
        internal virtual void EnsureDefinedNamesSupported()
        {
        }

        internal virtual void OnDefinedNameSet(DefinedName definition)
        {
        }

        internal virtual void OnDefinedNameRemoved(string name, string? scope)
        {
        }

        /// <summary>
        /// Adds a global or sheet-scoped defined name, replacing an existing name
        /// with the same name (ignoring case) and scope. A name scoped by
        /// <see cref="DefinedName.Scope"/> is checked against the sheet titles when
        /// the workbook is saved. Supported by both the XLSX and XLSB writers.
        /// </summary>
        public void SetDefinedName(DefinedName definition)
        {
            ArgumentNullException.ThrowIfNull(definition);
            EnsureDefinedNamesSupported();
            for (int i = 0; i < _definedNames.Count; i++)
            {
                DefinedName existing = _definedNames[i];
                if (existing.Name.Equals(definition.Name, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(existing.Scope, definition.Scope, StringComparison.Ordinal))
                {
                    _definedNames[i] = definition;
                    OnDefinedNameSet(definition);
                    return;
                }
            }
            _definedNames.Add(definition);
            OnDefinedNameSet(definition);
        }

        /// <summary>The defined names set on this writer so far, in insertion order.</summary>
        public IReadOnlyList<DefinedName> GetDefinedNames() => _definedNames.ToArray();

        /// <summary>
        /// Removes a defined name; with <paramref name="scope"/>, only the name local
        /// to that worksheet. Does nothing when no matching name is present.
        /// </summary>
        public void RemoveDefinedName(string name, string? scope = null)
        {
            _ = new DefinedName(name, "0", scope);
            EnsureDefinedNamesSupported();
            for (int i = 0; i < _definedNames.Count; i++)
            {
                DefinedName existing = _definedNames[i];
                if (existing.Name.Equals(name, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(existing.Scope, scope, StringComparison.Ordinal))
                {
                    _definedNames.RemoveAt(i);
                    OnDefinedNameRemoved(name, scope);
                    return;
                }
            }
            // A formula may already have referenced (but not defined) this name;
            // the XLSB writer still tombstones its placeholder slot.
            OnDefinedNameRemoved(name, scope);
        }

        /// <summary>
        /// Locks the workbook structure (with an optional legacy password hash).
        /// Use <c>new WorkbookProtection(lockStructure: false)</c> to leave it unlocked.
        /// </summary>
        public void SetWorkbookProtection(WorkbookProtection protection)
        {
            ArgumentNullException.ThrowIfNull(protection);
            _workbookProtection = protection;
        }

        private void ValidateConditionalFormatPriorities(ConditionalFormatRule[] rules)
        {
            if (rules.Length == 0)
            {
                return;
            }
            var local = new HashSet<int>();
            foreach (ConditionalFormatRule rule in rules)
            {
                if (rule.Priority is not int priority)
                {
                    continue;
                }
                if (!local.Add(priority) || _seenCfPriorities.Contains(priority) || _reservedCfPriorities.Contains(priority))
                {
                    throw new ArgumentException(
                        $"duplicate conditional formatting priority {priority}.",
                        nameof(SheetOptions.ConditionalFormats));
                }
            }
        }

        private void ReserveConditionalFormatPriorities(ConditionalFormatRule[] rules)
        {
            foreach (ConditionalFormatRule rule in rules)
            {
                if (rule.Priority is int priority)
                {
                    _reservedCfPriorities.Add(priority);
                    _nextCfPriority = Math.Max(_nextCfPriority, priority + 1);
                }
            }
        }

        /// <summary>Claims the priority of a conditional-formatting rule in emission order.</summary>
        internal int ClaimConditionalFormatPriority(ConditionalFormatRule rule)
        {
            int priority;
            if (rule.Priority is int explicitPriority)
            {
                priority = explicitPriority;
                if (_seenCfPriorities.Contains(priority))
                {
                    throw new ArgumentException(
                        $"duplicate conditional formatting priority {priority}.",
                        nameof(SheetOptions.ConditionalFormats));
                }
            }
            else
            {
                while (_seenCfPriorities.Contains(_nextCfPriority) || _reservedCfPriorities.Contains(_nextCfPriority))
                {
                    _nextCfPriority++;
                }
                priority = _nextCfPriority;
                _nextCfPriority++;
            }
            if (priority <= 0)
            {
                throw new ArgumentException("conditional formatting priority must be positive.", nameof(rule));
            }
            _seenCfPriorities.Add(priority);
            _nextCfPriority = Math.Max(_nextCfPriority, priority + 1);
            return priority;
        }

        private void ValidateTableNames(ExcelTable[] tables)
        {
            if (tables.Length == 0)
            {
                return;
            }
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelTable table in tables)
            {
                if (!seen.Add(table.DisplayName) || _tableNames.Contains(table.DisplayName))
                {
                    throw new ArgumentException(
                        $"Table name '{table.DisplayName}' already exists in this workbook; Excel ignores case.",
                        nameof(SheetOptions.Tables));
                }
            }
        }

        internal void ClearSheetOptions()
        {
            _activeSheetOptions = null;
            SetStyles(null, null);
        }

        /// <summary>Fixed width configured for an absolute worksheet column, when one was configured.</summary>
        internal bool TryGetFixedColumnWidth(int absoluteColumn, out double width)
        {
            if (_activeSheetOptions is not null && _activeSheetOptions.TryGetColumnWidth(absoluteColumn, out width))
            {
                return true;
            }

            width = 0;
            return false;
        }

        /// <summary>
        /// Returns the sparse column-to-style map for one written row, or null when the row
        /// has no styles. Range keys are absolute worksheet coordinates; the returned map is
        /// keyed by column index relative to <paramref name="startingColumn"/>. The returned
        /// dictionary is only valid until the next call.
        /// </summary>
        internal Dictionary<int, CellStyle>? GetRowStyles(int rowNum, int startingRow, int startingColumn, int columnCount)
        {
            if (_headerStyle is null && _styleRanges is null)
            {
                return null;
            }

            _rowStylesScratch.Clear();
            bool anyStyle = false;
            int headerRowCount = CurrentHeaderRows;
            if (rowNum < headerRowCount && _headerStyle is not null)
            {
                CellStyle effectiveHeader = CellStyle.Merge(new CellStyle { Bold = true }, _headerStyle);
                for (int column = 0; column < columnCount; column++)
                {
                    _rowStylesScratch[column] = effectiveHeader;
                }
                anyStyle = true;
            }

            if (_styleRanges is not null)
            {
                // In a headed write a range style on the first row is merged on top of the
                // same bold default that header strings receive, so styling a header cell
                // does not silently drop the bold.
                bool defaultBoldHeaderRow = rowNum < headerRowCount && _areHeaders && _headerStyle is null;
                int absoluteRow = rowNum + startingRow;
                foreach (StyleRange range in _styleRanges)
                {
                    if (range.FirstRow > absoluteRow || absoluteRow > range.LastRow)
                    {
                        continue;
                    }
                    int firstAbsoluteColumn = Math.Max(range.FirstColumn, startingColumn);
                    int lastAbsoluteColumn = Math.Min(range.LastColumn, startingColumn + columnCount - 1);
                    if (firstAbsoluteColumn > lastAbsoluteColumn)
                    {
                        continue;
                    }
                    for (int absoluteColumn = firstAbsoluteColumn; absoluteColumn <= lastAbsoluteColumn; absoluteColumn++)
                    {
                        int column = absoluteColumn - startingColumn;
                        _rowStylesScratch.TryGetValue(column, out CellStyle? existing);
                        if (existing is null && defaultBoldHeaderRow)
                        {
                            existing = new CellStyle { Bold = true };
                        }
                        _rowStylesScratch[column] = CellStyle.Merge(existing, range.Style);
                        anyStyle = true;
                    }
                }
            }

            return anyStyle ? _rowStylesScratch : null;
        }

        internal static readonly HashSet<Type> _numberTypes =
        [
            typeof(sbyte), typeof(byte)
            , typeof(Int16), typeof(UInt16)
            , typeof(Int32), typeof(UInt32)
            , typeof(Int64), typeof(UInt64)
            , typeof(Single), typeof(Double)
            , typeof(Decimal)
        ];

        private static readonly HashSet<string> _DbNumbers =
        [
            "integer", "bigint"
            , "numeric", "Decimal"
            , "Double", "Single"
            , "Sbyte", "Byte"
            , "Int16", "Int32"
            , "Int64", "UInt16"
            , "UInt32", "UInt64"
        ];

        /// <summary>
        /// Application name written to the document's extended properties (docProps/app.xml) and
        /// core properties (docProps/core.xml). When set, the output file will include
        /// <c>docProps/app.xml</c> and <c>docProps/core.xml</c> parts referencing this name.
        /// Leave null/empty to omit the docProps parts entirely.
        /// </summary>
        public string? DocPropertyProgramName { get; set; }

        private DocumentProperties? _documentProperties;

        /// <summary>
        /// Full document properties (title, author, company, custom properties, …).
        /// When set, the docProps parts are written even without
        /// <see cref="DocPropertyProgramName"/>; values here win over the legacy
        /// program name where both describe the same field.
        /// </summary>
        public DocumentProperties? DocumentProperties
        {
            get => _documentProperties;
            set
            {
                value?.Validate();
                _documentProperties = value;
            }
        }

        internal bool HasDocumentProperties =>
            _documentProperties is not null || !string.IsNullOrWhiteSpace(DocPropertyProgramName);

        internal bool HasCustomProperties => _documentProperties?.Custom is { Count: > 0 };

        internal string? EffectiveApplicationName =>
            _documentProperties is null
                ? DocPropertyProgramName
                : _documentProperties.Application
                    ?? (string.IsNullOrWhiteSpace(DocPropertyProgramName) ? "Microsoft Excel" : DocPropertyProgramName);

        internal static string EscapeXmlText(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;");

        internal static string EscapeXmlAttributeValue(string value) => EscapeXmlText(value).Replace("\"", "&quot;");

        internal static string FormatW3CDtf(DateTime value)
        {
            DateTime utc = value.Kind == DateTimeKind.Local ? value.ToUniversalTime() : value;
            return utc.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
        }

        /// <summary>Writes the core-properties root element for <see cref="DocumentProperties"/>.</summary>
        internal void WriteCorePropertiesElement(TextWriter writer)
        {
            var props = _documentProperties!;
            DateTime created = props.Created ?? DateTime.UtcNow;
            DateTime modified = props.Modified ?? created;
            string? creator = props.Author ?? EffectiveApplicationName;

            writer.Write("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" "
                + "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" "
                + "xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" "
                + "xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">");
            if (props.Category is not null) writer.Write($"<cp:category>{EscapeXmlText(props.Category)}</cp:category>");
            if (props.Status is not null) writer.Write($"<cp:contentStatus>{EscapeXmlText(props.Status)}</cp:contentStatus>");
            writer.Write($"<dcterms:created xsi:type=\"dcterms:W3CDTF\">{FormatW3CDtf(created)}</dcterms:created>");
            if (creator is not null) writer.Write($"<dc:creator>{EscapeXmlText(creator)}</dc:creator>");
            if (props.Comments is not null) writer.Write($"<dc:description>{EscapeXmlText(props.Comments)}</dc:description>");
            if (props.Keywords is not null) writer.Write($"<cp:keywords>{EscapeXmlText(props.Keywords)}</cp:keywords>");
            if (creator is not null) writer.Write($"<cp:lastModifiedBy>{EscapeXmlText(creator)}</cp:lastModifiedBy>");
            writer.Write($"<dcterms:modified xsi:type=\"dcterms:W3CDTF\">{FormatW3CDtf(modified)}</dcterms:modified>");
            if (props.Subject is not null) writer.Write($"<dc:subject>{EscapeXmlText(props.Subject)}</dc:subject>");
            if (props.Title is not null) writer.Write($"<dc:title>{EscapeXmlText(props.Title)}</dc:title>");
            writer.Write("</cp:coreProperties>");
        }

        /// <summary>Writes the complete <c>docProps/custom.xml</c> part (declaration included).</summary>
        internal void WriteCustomPropertiesPart(TextWriter writer)
        {
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" "
                + "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">");
            int pid = 2;
            foreach (var (name, value) in _documentProperties!.Custom!)
            {
                // D5CDD505 is Office's UserDefinedProperties format id.
                writer.Write($"<property fmtid=\"{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}\" pid=\"{pid.ToString(CultureInfo.InvariantCulture)}\" name=\"{EscapeXmlAttributeValue(name)}\">");
                pid++;
                switch (value)
                {
                    case string text:
                        writer.Write($"<vt:lpwstr>{EscapeXmlText(text)}</vt:lpwstr>");
                        break;
                    case bool flag:
                        writer.Write(flag ? "<vt:bool>true</vt:bool>" : "<vt:bool>false</vt:bool>");
                        break;
                    case sbyte or byte or short or ushort or int or uint:
                        writer.Write($"<vt:i4>{Convert.ToInt64(value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture)}</vt:i4>");
                        break;
                    case long or ulong:
                        long wide = Convert.ToInt64(value, CultureInfo.InvariantCulture);
                        writer.Write(wide is >= int.MinValue and <= int.MaxValue
                            ? $"<vt:i4>{wide.ToString(CultureInfo.InvariantCulture)}</vt:i4>"
                            : $"<vt:i8>{wide.ToString(CultureInfo.InvariantCulture)}</vt:i8>");
                        break;
                    case float or double or decimal:
                        writer.Write($"<vt:r8>{Convert.ToDouble(value, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture)}</vt:r8>");
                        break;
                    case DateTime dateTime:
                        writer.Write($"<vt:filetime>{FormatW3CDtf(dateTime)}</vt:filetime>");
                        break;
                    case DateTimeOffset dateOffset:
                        writer.Write($"<vt:filetime>{FormatW3CDtf(dateOffset.UtcDateTime)}</vt:filetime>");
                        break;
                    default:
                        throw new ArgumentException($"Custom document property '{name}' has unsupported type '{value?.GetType().Name}'.", nameof(value));
                }

                writer.Write("</property>");
            }

            writer.Write("</Properties>");
        }

        /// <summary>
        /// Obsolete. Use <see cref="DocPropertyProgramName"/> instead.
        /// </summary>
        [Obsolete("Use DocPropertyProgramName instead. This misspelled member will be removed in a future release.")]
        public string? DocPopertyProgramName
        {
            get => DocPropertyProgramName;
            set => DocPropertyProgramName = value;
        }

        internal static void SetTypes(DataColReader _dataColReader, int[] typesArray, TypeCode[] newTypes, int ColumnCount, bool detectBooleanType = false)
        {
            if (_dataColReader._dataReader != null)
            {
                var rdr = _dataColReader._dataReader;
                for (int j = 0; j < ColumnCount; j++)
                {
                    var tempType = rdr.GetFieldType(j);
                    newTypes[j] = Type.GetTypeCode(tempType);
                    if (detectBooleanType && tempType == typeof(Boolean))
                    {
                        typesArray[j] = 4;
                    }
                    else if (_stringTypes.Contains(tempType))
                    {
                        typesArray[j] = 0;
                    }
                    else if (_numberTypes.Contains(tempType))
                    {
                        typesArray[j] = 1;
                    }
                    else if (tempType == typeof(System.DateTime) && _dataColReader._databaseTypes[j].EndsWith("Date", StringComparison.OrdinalIgnoreCase))
                    {
                        typesArray[j] = 2;
                    }
                    else if (tempType == typeof(System.DateTime)
                        && (_dataColReader._databaseTypes[j].Equals("timestamp", StringComparison.OrdinalIgnoreCase) ||
                        _dataColReader._databaseTypes[j].EndsWith("DateTime", StringComparison.OrdinalIgnoreCase) ||
                         _dataColReader._databaseTypes[j].EndsWith("abstime", StringComparison.OrdinalIgnoreCase)
                        ))
                    {
                        typesArray[j] = 3;
                    }
                    else if (tempType == typeof(System.TimeSpan))
{
                        typesArray[j] = 3;
                    }
                    else if (tempType == typeof(Memory<byte>))
                    {
                        typesArray[j] = 5;
                    }
                    else // String, other -> as String
                    {
                        typesArray[j] = 0;
                        //throw new Exception("Excel type problem !");
                        //typesArray[j] = -1;
                    }
                }
            }
            else if (_dataColReader._dataTable != null)
            {
                var dt = _dataColReader._dataTable;
                for (int j = 0; j < ColumnCount; j++)
                {
                    newTypes[j] = Type.GetTypeCode(dt.Columns[j].DataType);
                    if (detectBooleanType && dt.Columns[j].DataType == typeof(Boolean))
                    {
                        typesArray[j] = 4;
                    }
                    else if (_stringTypes.Contains(dt.Columns[j].DataType))
                    {
                        typesArray[j] = 0;
                    }
                    else if (_numberTypes.Contains(dt.Columns[j].DataType))
                    {
                        typesArray[j] = 1;
                    }
                    else if (dt.Columns[j].DataType == typeof(System.DateTime))
                    {
                        typesArray[j] = 3;
                    }
                    else if (dt.Columns[j].DataType == typeof(System.TimeSpan))
{
                        typesArray[j] = 3;
                    }
                    else if (dt.Columns[j].DataType == typeof(Memory<byte>))
                    {
                        typesArray[j] = 5;
                    }
                    else // Boolean, String, other -> as String
                    {
                        typesArray[j] = 0;
                        //throw new Exception("Excel type problem !");
                        //typesArray[j] = -1;
                    }
                }
            }
            else
            {
                for (int j = 0; j < ColumnCount; j++)
                {
                    newTypes[j] = Type.GetTypeCode(_dataColReader.GetValue(j).GetType());
                    if (detectBooleanType && _dataColReader.GetValue(j).GetType() == typeof(Boolean))
                    {
                        typesArray[j] = 4;
                    }
                    else if (_stringTypes.Contains(_dataColReader.GetValue(j).GetType()) || _stringDb.Contains(_dataColReader._databaseTypes[j]))
                    {
                        typesArray[j] = 0;
                    }
                    else if (_numberTypes.Contains(_dataColReader.GetValue(j).GetType()) || _DbNumbers.Contains(_dataColReader._databaseTypes[j]))
                    {
                        typesArray[j] = 1;
                    }
                    else if (_dataColReader._databaseTypes[j].Equals("Date", StringComparison.OrdinalIgnoreCase))
                    {
                        typesArray[j] = 2;
                    }
                    else if (_dataColReader.GetValue(j).GetType() == typeof(System.DateTime) || _dataColReader._databaseTypes[j] == "timestamp" || _dataColReader._databaseTypes[j] == "DateTime" /*|| kolekcjaDanych.typyBazy[j] == "TimeSpan"*/)
                    {
                        typesArray[j] = 3;
                    }
                    else if (_dataColReader.GetValue(j).GetType() == typeof(System.TimeSpan))
                    {
                        typesArray[j] = 3;
                    }
                    else if (_dataColReader.GetValue(j).GetType() == typeof(Memory<byte>))
                    {
                        typesArray[j] = 5;
                    }
                    else // other
                    {
                        throw new Exception("Excel type problem !");
                        //typesArray[j] = -1;
                    }
                }
            }
        }

        internal Stream _newExcelFileStream;
        internal ExcelZipWriter _excelArchiveFile;
        internal List<(string name, string pathInArchive, string pathOnDisc, bool isHidden, string nameInArchive, int sheetId, string filterHeaderRange)> _sheetList = new();

        internal const int _MAX_WIDTH = 80;
        internal SharedStringTable _sharedStrings = new();
        internal int sheetCnt = -1;
        internal DataColReader _dataColReader;
        internal bool _areHeaders = false;
        internal double[] _colWidthsArray;
        internal int[]? typesArray;
        internal TypeCode[] _newTypes;

        protected int _rowsCount;
        public int RowsCount { get => _rowsCount; }

        protected bool _autofilterIsOn = false;

        internal abstract void FinalizeFile();
        public abstract void AddSheet(string sheetName, bool hidden = false);

        /// <summary>
        /// Writes the rows of an <see cref="IDataReader"/> to the current sheet.
        /// </summary>
        /// <param name="dataReader">Source rows.</param>
        /// <param name="headers">If true, the first row is treated as a header row (bold).</param>
        /// <param name="maxRows">Maximum number of columns to write; -1 writes all.</param>
        /// <param name="startingRow">Zero-based row index where writing begins.</param>
        /// <param name="startingColumn">Zero-based column index where writing begins.</param>
        /// <param name="doAutofilter">If true, add an autofilter on the written range.</param>
        public abstract void WriteSheet(IDataReader dataReader, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false);

        /// <summary>
        /// Writes rows with a style for the first written row and/or A1 cell ranges.
        /// The header style is merged with the default bold header style; set
        /// <see cref="CellStyle.Bold"/> to false to disable bold.
        /// </summary>
        /// <param name="dataReader">Source rows.</param>
        /// <param name="headerStyle">Optional style applied to the first written row.</param>
        /// <param name="styles">Optional mapping of absolute worksheet A1 cell/range references to styles.</param>
        /// <param name="headers">If true, the first row is treated as a header row.</param>
        /// <param name="maxRows">Maximum number of columns to write; -1 writes all.</param>
        /// <param name="startingRow">Zero-based row index where writing begins.</param>
        /// <param name="startingColumn">Zero-based column index where writing begins.</param>
        /// <param name="doAutofilter">If true, add an autofilter on the written range.</param>
        public void WriteSheet(IDataReader dataReader, CellStyle? headerStyle, IReadOnlyDictionary<string, CellStyle>? styles = null,
            Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            SetStyles(headerStyle, styles);
            try
            {
                WriteSheet(dataReader, headers, maxRows, startingRow, startingColumn, doAutofilter);
            }
            finally
            {
                SetStyles(null, null);
            }
        }

        /// <summary>
        /// Obsolete. Use <see cref="WriteSheet(IDataReader, bool, int, int, int, bool)"/> with the
        /// <c>maxRows</c> parameter instead.
        /// </summary>
        [Obsolete("Use the maxRows parameter instead. This wrapper will be removed in a future release.")]
        public void WriteSheet(IDataReader dataReader, bool headers, int overLimit, int startingRow, int startingColumn, bool doAutofilter, bool _overLimitRenameMarker)
            => WriteSheet(dataReader, headers, overLimit, startingRow, startingColumn, doAutofilter);

        /// <summary>
        /// Writes the rows of a <see cref="DataTable"/> to the current sheet.
        /// </summary>
        public virtual void WriteSheet(DataTable dataTable, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            WriteSheet(dataTable.CreateDataReader(), headers, maxRows, startingRow, startingColumn, doAutofilter);
        }

        /// <summary>Writes a table with a style for the first written row and/or A1 cell ranges.</summary>
        public void WriteSheet(DataTable dataTable, CellStyle? headerStyle, IReadOnlyDictionary<string, CellStyle>? styles = null,
            Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            SetStyles(headerStyle, styles);
            try
            {
                WriteSheet(dataTable, headers, maxRows, startingRow, startingColumn, doAutofilter);
            }
            finally
            {
                SetStyles(null, null);
            }
        }

        /// <summary>
        /// Obsolete. Use <see cref="WriteSheet(DataTable, bool, int, int, int, bool)"/> with the
        /// <c>maxRows</c> parameter instead.
        /// </summary>
        [Obsolete("Use the maxRows parameter instead. This wrapper will be removed in a future release.")]
        public void WriteSheet(DataTable dataTable, bool headers, int overLimit, int startingRow, int startingColumn, bool doAutofilter, bool _overLimitRenameMarker)
            => WriteSheet(dataTable, headers, overLimit, startingRow, startingColumn, doAutofilter);

        /// <summary>
        /// Writes typed rows to the current sheet.
        /// </summary>
        public void WriteSheet(List<string> headersList, List<TypeCode> typeCodes, List<object?[]> rows, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            ArgumentNullException.ThrowIfNull(headersList);
            ArgumentNullException.ThrowIfNull(typeCodes);
            ArgumentNullException.ThrowIfNull(rows);

            using var reader = new ReaderFromList(rows, headersList, typeCodes);
            WriteSheet(reader, headers, maxRows, startingRow, startingColumn, doAutofilter);
        }

        /// <summary>Writes typed rows with a style for the first written row and/or A1 cell ranges.</summary>
        public void WriteSheet(List<string> headersList, List<TypeCode> typeCodes, List<object?[]> rows, CellStyle? headerStyle,
            IReadOnlyDictionary<string, CellStyle>? styles = null, Boolean headers = true, int maxRows = -1,
            int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            ArgumentNullException.ThrowIfNull(headersList);
            ArgumentNullException.ThrowIfNull(typeCodes);
            ArgumentNullException.ThrowIfNull(rows);
            using var reader = new ReaderFromList(rows, headersList, typeCodes);
            WriteSheet(reader, headerStyle, styles, headers, maxRows, startingRow, startingColumn, doAutofilter);
        }

        /// <summary>
        /// Obsolete. Use <see cref="WriteSheet(List{string}, List{TypeCode}, List{object?[]}, bool, int, int, int, bool)"/>
        /// with the <c>maxRows</c> parameter instead.
        /// </summary>
        [Obsolete("Use the maxRows parameter instead. This wrapper will be removed in a future release.")]
        public void WriteSheet(List<string> headersList, List<TypeCode> typeCodes, List<object?[]> rows, bool headers, int overLimit, int startingRow, int startingColumn, bool doAutofilter, bool _overLimitRenameMarker)
            => WriteSheet(headersList, typeCodes, rows, headers, overLimit, startingRow, startingColumn, doAutofilter);

        /// <summary>
        /// Writes a 2D jagged array of raw values to a new sheet. Each inner array is one row.
        /// Use <see cref="FormattedCell"/> items to apply a per-cell Excel number format.
        /// When <paramref name="headers"/> is true, the first row receives bold formatting and
        /// column names are auto-generated (<c>C0, C1, …</c>). For custom header names use
        /// the <see cref="WriteSheet(object?[][], string[], int, int, bool)"/> overload.
        /// </summary>
        /// <param name="rows">Rows of values. <c>null</c> cells are written as empty cells.</param>
        /// <param name="startingRow">Zero-based row index where writing begins.</param>
        /// <param name="startingColumn">Zero-based column index where writing begins.</param>
        /// <param name="doAutofilter">If true, add an autofilter on the written range.</param>
        /// <param name="headers">If true, the first row is treated as a header row (bold).</param>
        public virtual void WriteSheet(object?[][] rows, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false, bool headers = true)
        {
            ArgumentNullException.ThrowIfNull(rows);
            using var dt = new DataTable();
            int columnCount = rows.Length == 0 ? 0 : (rows[0]?.Length ?? 0);
            for (int c = 0; c < columnCount; c++)
            {
                dt.Columns.Add($"C{c}", typeof(object));
            }
            foreach (var row in rows)
            {
                if (row == null) { dt.Rows.Add(dt.NewRow()); continue; }
                var dataRow = dt.NewRow();
                for (int c = 0; c < columnCount; c++)
                {
                    dataRow[c] = c < row.Length && row[c] != null ? row[c] : DBNull.Value;
                }
                dt.Rows.Add(dataRow);
            }
            WriteSheet(dt, headers: headers, startingRow: startingRow, startingColumn: startingColumn, doAutofilter: doAutofilter);
        }

        /// <summary>Writes raw rows with a style for the first written row and/or A1 cell ranges.</summary>
        public void WriteSheet(object?[][] rows, CellStyle? headerStyle, IReadOnlyDictionary<string, CellStyle>? styles = null,
            int startingRow = 0, int startingColumn = 0, bool doAutofilter = false, bool headers = true)
        {
            SetStyles(headerStyle, styles);
            try
            {
                WriteSheet(rows, startingRow, startingColumn, doAutofilter, headers);
            }
            finally
            {
                SetStyles(null, null);
            }
        }

        /// <summary>
        /// Writes a 2D jagged array of raw values with custom column header names.
        /// The first row of <paramref name="rows"/> is data (not headers); column names are
        /// taken from <paramref name="headers"/>. The header row receives bold formatting.
        /// </summary>
        /// <param name="rows">Rows of data values.</param>
        /// <param name="headers">Column header names. Must match the column count of the first data row.</param>
        /// <param name="startingRow">Zero-based row index where writing begins.</param>
        /// <param name="startingColumn">Zero-based column index where writing begins.</param>
        /// <param name="doAutofilter">If true, add an autofilter on the written range.</param>
        public virtual void WriteSheet(object?[][] rows, string[] headers, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            ArgumentNullException.ThrowIfNull(rows);
            ArgumentNullException.ThrowIfNull(headers);
            using var dt = new DataTable();
            int columnCount = rows.Length == 0 ? 0 : (rows[0]?.Length ?? 0);
            for (int c = 0; c < columnCount; c++)
            {
                dt.Columns.Add(c < headers.Length ? headers[c] : $"C{c}", typeof(object));
            }
            foreach (var row in rows)
            {
                if (row == null) { dt.Rows.Add(dt.NewRow()); continue; }
                var dataRow = dt.NewRow();
                for (int c = 0; c < columnCount; c++)
                {
                    dataRow[c] = c < row.Length && row[c] != null ? row[c] : DBNull.Value;
                }
                dt.Rows.Add(dataRow);
            }
            WriteSheet(dt, headers: true, startingRow: startingRow, startingColumn: startingColumn, doAutofilter: doAutofilter);
        }

        /// <summary>Writes raw rows with named columns and a style for the first written row and/or A1 ranges.</summary>
        public void WriteSheet(object?[][] rows, string[] headers, CellStyle? headerStyle,
            IReadOnlyDictionary<string, CellStyle>? styles = null, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            SetStyles(headerStyle, styles);
            try
            {
                WriteSheet(rows, headers, startingRow, startingColumn, doAutofilter);
            }
            finally
            {
                SetStyles(null, null);
            }
        }

        /// <summary>
        /// Writes a 2D jagged array of <see cref="FormattedCell"/> values to a new sheet.
        /// The <see cref="FormattedCell.Format"/> of each cell controls the Excel number format used.
        /// When <paramref name="headers"/> is true, the first row receives bold formatting and
        /// column names are auto-generated (<c>C0, C1, …</c>). For custom header names use
        /// the <see cref="WriteSheet(FormattedCell?[][], string[], int, int, bool)"/> overload.
        /// </summary>
        /// <param name="rows">Rows of formatted cells.</param>
        /// <param name="startingRow">Zero-based row index where writing begins.</param>
        /// <param name="startingColumn">Zero-based column index where writing begins.</param>
        /// <param name="doAutofilter">If true, add an autofilter on the written range.</param>
        /// <param name="headers">If true, the first row is treated as a header row (bold).</param>
        public virtual void WriteSheet(FormattedCell?[][] rows, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false, bool headers = true)
        {
            ArgumentNullException.ThrowIfNull(rows);
            using var dt = new DataTable();
            int columnCount = rows.Length == 0 ? 0 : (rows[0]?.Length ?? 0);
            for (int c = 0; c < columnCount; c++)
            {
                dt.Columns.Add($"C{c}", typeof(object));
            }
            foreach (var row in rows)
            {
                if (row == null) { dt.Rows.Add(dt.NewRow()); continue; }
                var dataRow = dt.NewRow();
                for (int c = 0; c < columnCount; c++)
                {
                    dataRow[c] = (row[c].HasValue && row[c]!.Value.Value != null) ? row[c]!.Value : (object)DBNull.Value;
                }
                dt.Rows.Add(dataRow);
            }
            WriteSheet(dt, headers: headers, startingRow: startingRow, startingColumn: startingColumn, doAutofilter: doAutofilter);
        }

        /// <summary>Writes formatted rows with a style for the first written row and/or A1 cell ranges.</summary>
        public void WriteSheet(FormattedCell?[][] rows, CellStyle? headerStyle, IReadOnlyDictionary<string, CellStyle>? styles = null,
            int startingRow = 0, int startingColumn = 0, bool doAutofilter = false, bool headers = true)
        {
            SetStyles(headerStyle, styles);
            try
            {
                WriteSheet(rows, startingRow, startingColumn, doAutofilter, headers);
            }
            finally
            {
                SetStyles(null, null);
            }
        }

        /// <summary>
        /// Writes a 2D jagged array of <see cref="FormattedCell"/> values with custom column header names.
        /// The first row of <paramref name="rows"/> is data (not headers); column names are taken from
        /// <paramref name="headers"/>. The header row receives bold formatting.
        /// Each <see cref="FormattedCell.Format"/> controls the Excel number format used for that cell.
        /// </summary>
        /// <param name="rows">Rows of formatted cell data.</param>
        /// <param name="headers">Column header names. Must match the column count of the first data row.</param>
        /// <param name="startingRow">Zero-based row index where writing begins.</param>
        /// <param name="startingColumn">Zero-based column index where writing begins.</param>
        /// <param name="doAutofilter">If true, add an autofilter on the written range.</param>
        public virtual void WriteSheet(FormattedCell?[][] rows, string[] headers, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            ArgumentNullException.ThrowIfNull(rows);
            ArgumentNullException.ThrowIfNull(headers);
            using var dt = new DataTable();
            int columnCount = rows.Length == 0 ? 0 : (rows[0]?.Length ?? 0);
            for (int c = 0; c < columnCount; c++)
            {
                dt.Columns.Add(c < headers.Length ? headers[c] : $"C{c}", typeof(object));
            }
            foreach (var row in rows)
            {
                if (row == null) { dt.Rows.Add(dt.NewRow()); continue; }
                var dataRow = dt.NewRow();
                for (int c = 0; c < columnCount; c++)
                {
                    dataRow[c] = (row[c].HasValue && row[c]!.Value.Value != null) ? row[c]!.Value : (object)DBNull.Value;
                }
                dt.Rows.Add(dataRow);
            }
            WriteSheet(dt, headers: true, startingRow: startingRow, startingColumn: startingColumn, doAutofilter: doAutofilter);
        }

        /// <summary>Writes formatted rows with named columns and a style for the first row and/or A1 ranges.</summary>
        public void WriteSheet(FormattedCell?[][] rows, string[] headers, CellStyle? headerStyle,
            IReadOnlyDictionary<string, CellStyle>? styles = null, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            SetStyles(headerStyle, styles);
            try
            {
                WriteSheet(rows, headers, startingRow, startingColumn, doAutofilter);
            }
            finally
            {
                SetStyles(null, null);
            }
        }

        /// <summary>Writes rows from an <see cref="IDataReader"/> applying the given sheet options.</summary>
        public void WriteSheet(IDataReader dataReader, SheetOptions options, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0)
        {
            ArgumentNullException.ThrowIfNull(dataReader);
            SetSheetOptions(options);
            try
            {
                WriteSheet(dataReader, headers, maxRows, startingRow, startingColumn, options.AutoFilter);
            }
            finally
            {
                ClearSheetOptions();
            }
        }

        /// <summary>Writes a <see cref="DataTable"/> applying the given sheet options.</summary>
        public void WriteSheet(DataTable dataTable, SheetOptions options, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0)
        {
            ArgumentNullException.ThrowIfNull(dataTable);
            SetSheetOptions(options);
            try
            {
                WriteSheet(dataTable, headers, maxRows, startingRow, startingColumn, options.AutoFilter);
            }
            finally
            {
                ClearSheetOptions();
            }
        }

        /// <summary>Writes typed rows applying the given sheet options.</summary>
        public void WriteSheet(List<string> headersList, List<TypeCode> typeCodes, List<object?[]> rows, SheetOptions options, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0)
        {
            ArgumentNullException.ThrowIfNull(rows);
            SetSheetOptions(options);
            try
            {
                WriteSheet(headersList, typeCodes, rows, headers, maxRows, startingRow, startingColumn, options.AutoFilter);
            }
            finally
            {
                ClearSheetOptions();
            }
        }

        /// <summary>Writes raw rows applying the given sheet options.</summary>
        public void WriteSheet(object?[][] rows, SheetOptions options, int startingRow = 0, int startingColumn = 0, bool headers = true)
        {
            ArgumentNullException.ThrowIfNull(rows);
            SetSheetOptions(options);
            try
            {
                WriteSheet(rows, startingRow, startingColumn, options.AutoFilter, headers);
            }
            finally
            {
                ClearSheetOptions();
            }
        }

        /// <summary>Writes formatted rows applying the given sheet options.</summary>
        public void WriteSheet(FormattedCell?[][] rows, SheetOptions options, int startingRow = 0, int startingColumn = 0, bool headers = true)
        {
            ArgumentNullException.ThrowIfNull(rows);
            SetSheetOptions(options);
            try
            {
                WriteSheet(rows, startingRow, startingColumn, options.AutoFilter, headers);
            }
            finally
            {
                ClearSheetOptions();
            }
        }

        public abstract void WriteSheet(string[] oneColumn);

        internal bool _excelStreamWasProvided = false;
        internal bool _disposed = false;

        private string? _stagedFilePath;
        private string? _publishTargetPath;

        /// <summary>
        /// Points a path-based writer at a staging file next to the target, so the
        /// existing target file stays untouched until <see cref="Save"/> completes.
        /// Returns the staging path to open. The directory is created if needed.
        /// </summary>
        internal string ConfigureStagedOutput(string targetPath)
        {
            string fullTarget = Path.GetFullPath(targetPath);
            string? directory = Path.GetDirectoryName(fullTarget);
            if (string.IsNullOrEmpty(directory))
                throw new InvalidOperationException("The output path has no directory.");
            Directory.CreateDirectory(directory);
            _publishTargetPath = fullTarget;
            _stagedFilePath = Path.Combine(directory, $".{Path.GetFileName(fullTarget)}.{Guid.NewGuid():N}.tmp");
            return _stagedFilePath;
        }

        private void PublishStagedFile()
        {
            if (_stagedFilePath is null || _publishTargetPath is null)
                return;
            string staged = _stagedFilePath;
            string target = _publishTargetPath;
            _stagedFilePath = null;
            _publishTargetPath = null;
            File.Move(staged, target, overwrite: true);
        }

        private void DiscardStagedFile()
        {
            if (_stagedFilePath is not null && File.Exists(_stagedFilePath))
                File.Delete(_stagedFilePath);
            _stagedFilePath = null;
            _publishTargetPath = null;
        }

        private Stream? _spoolTarget;
        private FileStream? _spoolFile;
        private string? _spoolPath;
        private bool _spoolLeaveTargetOpen = true;

        /// <summary>
        /// Points a stream-based writer at a temporary spool file instead of the
        /// caller's stream, so a failed write leaves the target stream untouched.
        /// The workbook is copied to the target stream only when saving succeeds.
        /// Returns the spool stream to write the ZIP archive to.
        /// </summary>
        internal Stream BeginStreamSpool(Stream target, bool leaveTargetOpen)
        {
            _spoolTarget = target;
            _spoolLeaveTargetOpen = leaveTargetOpen;
            _spoolPath = Path.Combine(Path.GetTempPath(), $"sst-{Guid.NewGuid():N}.tmp");
            _spoolFile = new FileStream(_spoolPath, FileMode.CreateNew, FileAccess.Write, FileShare.None, 65536);
            return _spoolFile;
        }

        private void PublishStreamSpool()
        {
            if (_spoolTarget is null || _spoolPath is null)
                return;
            Stream target = _spoolTarget;
            string path = _spoolPath;
            _spoolTarget = null;
            _spoolPath = null;
            _spoolFile?.Dispose();
            _spoolFile = null;
            try
            {
                using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 65536);
                source.CopyTo(target);
                target.Flush();
            }
            finally
            {
                if (!_spoolLeaveTargetOpen)
                    target.Dispose();
                _spoolLeaveTargetOpen = true;
                try { File.Delete(path); } catch { }
            }
        }

        private void DiscardStreamSpool()
        {
            _spoolFile?.Dispose();
            _spoolFile = null;
            if (_spoolPath is not null)
            {
                try { File.Delete(_spoolPath); } catch { }
                _spoolPath = null;
            }
            if (_spoolTarget is not null && !_spoolLeaveTargetOpen)
            {
                try { _spoolTarget.Dispose(); } catch { }
            }
            _spoolTarget = null;
            _spoolLeaveTargetOpen = true;
        }

        /// <summary>Releases archive/stream resources of a failed writer without publishing anything.</summary>
        internal void CleanupAbortedWriter()
        {
            try { _excelArchiveFile?.Dispose(); } catch { }
            if (!_excelStreamWasProvided)
            {
                try { _newExcelFileStream?.Dispose(); } catch { }
            }
            DiscardStagedFile();
            DiscardStreamSpool();
            _disposed = true;
        }

        /// <summary>
        /// Finalizes the workbook and writes it to the underlying stream/path.
        /// Throws <see cref="ObjectDisposedException"/> if called after a previous successful <see cref="Save"/>.
        /// </summary>
        /// <exception cref="ObjectDisposedException">Thrown when called a second time after a successful first call.</exception>
        public virtual void Save()
        {
            if (_disposed) throw new ObjectDisposedException(nameof(ExcelWriter));
            if (_aborted)
            {
                CleanupAbortedWriter();
                throw new InvalidOperationException("The workbook cannot be saved because an earlier write failed.");
            }
            try
            {
                FinalizeFile();
                _excelArchiveFile.Dispose();
                if (!_excelStreamWasProvided)
                {
                    _newExcelFileStream.Dispose();
                }
            }
            catch
            {
                try { _excelArchiveFile?.Dispose(); } catch { }
                if (!_excelStreamWasProvided)
                {
                    try { _newExcelFileStream?.Dispose(); } catch { }
                }
                DiscardStagedFile();
                DiscardStreamSpool();
                throw;
            }
            _disposed = true;
            PublishStreamSpool();
            PublishStagedFile();
        }

        public event Action? OnCompress;
        internal void DoOnCompress()
        {
            OnCompress?.Invoke();
        }
        public event Action<int>? On10k;
        internal void DoOn10k(int arg)
        {
            On10k?.Invoke(arg);
        }
        public abstract void Dispose();

        /// <summary>
        /// If true, <c>DateTime</c> values with year 1000 (commonly used as a "no date" placeholder)
        /// are suppressed (skipped) when writing DateTime cells.
        /// </summary>
        public bool SuppressYear1000Dates { get; set; }

        /// <summary>
        /// Input coercion, off by default (matching xlspy): plain strings stay
        /// text unless one of these flags converts them. A plain decimal
        /// literal (<c>"42"</c>, <c>"-1.5e3"</c>) is written as a number.
        /// </summary>
        public bool StringsToNumbers { get; set; }

        /// <summary>
        /// Input coercion, off by default: a string starting with <c>=</c> is
        /// written as a formula instead of text.
        /// </summary>
        public bool StringsToFormulas { get; set; }

        /// <summary>
        /// Input coercion, off by default: an <c>http://</c> or <c>https://</c>
        /// string is written as a hyperlink cell.
        /// </summary>
        public bool StringsToUrls { get; set; }

        /// <summary>
        /// When true, NaN is written as <c>#NUM!</c> and positive/negative
        /// infinity as <c>#DIV/0!</c> error cells. When false (the default),
        /// a non-finite number raises <see cref="ArgumentException"/> instead
        /// of being written as an invalid numeric cell.
        /// </summary>
        public bool NaNInfToErrors { get; set; }

        /// <summary>
        /// When true, cell text longer than Excel's 32 767-character limit is
        /// refused with <see cref="ArgumentException"/> instead of being written
        /// (xlspy always refuses; Excel itself will not open over-limit cells).
        /// Defaults to false for compatibility: SpreadSheetTasks has historically
        /// written oversized cells that its own reader can round-trip.
        /// </summary>
        public bool EnforceMaxCellTextLength { get; set; }

        /// <summary>Excel's cell text limit in UTF-16 code units (<see cref="string.Length"/> counts the same units).</summary>
        internal const int MaxCellTextLength = 32_767;

        internal void ValidateCellText(string value)
        {
            if (EnforceMaxCellTextLength && value.Length > MaxCellTextLength)
            {
                throw new ArgumentException(
                    $"Cell text exceeds Excel's limit of {MaxCellTextLength} characters (got {value.Length}). Nothing was truncated.");
            }
        }

        internal static string NonFiniteErrorLiteral(double value)
            => double.IsNaN(value) ? "#NUM!" : "#DIV/0!";

        internal void ThrowIfNonFinite(double value)
        {
            if (!double.IsFinite(value) && !NaNInfToErrors)
            {
                throw new ArgumentException(
                    $"Non-finite number '{value}' cannot be written to Excel. Set NaNInfToErrors to write it as an error cell instead.");
            }
        }

        internal static bool TryParsePlainDecimal(string text, out object number)
        {
            number = null!;
            if (!IsPlainDecimalLiteral(text))
                return false;
            if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long integral))
            {
                number = integral;
                return true;
            }

            if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double real) && double.IsFinite(real))
            {
                number = real;
                return true;
            }

            return false;
        }

        internal static bool IsPlainDecimalLiteral(string text)
        {
            int i = 0;
            if (i < text.Length && (text[i] is '+' or '-')) i++;
            int digitsStart = i;
            while (i < text.Length && char.IsAsciiDigit(text[i])) i++;
            if (i == digitsStart) return false;
            if (i < text.Length && text[i] == '.')
            {
                i++;
                int fractionStart = i;
                while (i < text.Length && char.IsAsciiDigit(text[i])) i++;
                if (i == fractionStart) return false;
            }

            if (i < text.Length && text[i] is 'e' or 'E')
            {
                i++;
                if (i < text.Length && text[i] is '+' or '-') i++;
                int exponentStart = i;
                while (i < text.Length && char.IsAsciiDigit(text[i])) i++;
                if (i == exponentStart) return false;
            }

            return i == text.Length;
        }

        internal static bool IsCoercibleUrl(string text)
            => Uri.TryCreate(text, UriKind.Absolute, out Uri? uri)
                && (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps);

        /// <summary>
        /// Obsolete. Use <see cref="SuppressYear1000Dates"/> instead.
        /// </summary>
        [Obsolete("Use SuppressYear1000Dates instead. This misspelled member will be removed in a future release.")]
        public bool SuppressSomeDate
        {
            get => SuppressYear1000Dates;
            set => SuppressYear1000Dates = value;
        }

        internal void SetColsLength(int ColumnCount, object[] arr)
        {
            for (int l = 1; l <= ColumnCount; l++)
            {
                if (arr[l - 1] != null)
                {
                    var itm = arr[l - 1];
                    double width;
                    if (itm is Memory<byte> mem)
                    {
                        width = 1.25 * mem.Length + 2;
                    }
                    else
                    {
                        width = TextWidths.MeasureValue(itm, bold: false);
                    }
                    if (_colWidthsArray[l - 1] < width)
                    {
                        _colWidthsArray[l - 1] = width;
                    }
                }
            }
        }

        public static ExcelWriter CreateWriter(string path)
        {
            ArgumentNullException.ThrowIfNull(path);
            ArgumentException.ThrowIfNullOrWhiteSpace(path);

            if (path.EndsWith(".xlsb", StringComparison.OrdinalIgnoreCase))
            {
                return new XlsbWriter(path);
            }
            else if (path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                return new XlsxWriter(path);
            }
            else
            {
                throw new Exception("Unknown file type !");
            }
        }
    }

    /// <summary>Font, fill, border and number-format ids of one cellXfs entry together with its style.</summary>
    internal readonly record struct StyleComponent(int FontId, int FillId, int NumFmtId, int BorderId, CellStyle Style);

}
