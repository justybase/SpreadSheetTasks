using System;
using System.Buffers;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;


namespace SpreadSheetTasks
{
    public class XlsxWriter : ExcelWriter, IDisposable
    {
        private readonly bool _inMemoryMode;
        private readonly int _bufferSize;
        internal static readonly string[] _letters;
        private readonly bool _useScharedStrings;
        private readonly Dictionary<int, List<(string Reference, Hyperlink Link)>> _sheetHyperlinks = [];
        private readonly Dictionary<int, string> _tablesXml = [];
        private readonly Dictionary<int, List<int>> _sheetTableIds = [];
        internal readonly MediaParts _mediaParts = new();
        private readonly Dictionary<int, List<Image>> _sheetImages = [];
        private readonly Dictionary<int, List<string>> _sheetImageMedia = [];
        private readonly Dictionary<int, List<Chart>> _sheetCharts = [];
        private readonly Dictionary<int, List<Shape>> _sheetShapes = [];
        private readonly Dictionary<int, List<(Slicer Slicer, int PartNo)>> _sheetSlicers = [];
        private readonly Dictionary<int, List<(PivotSlicer Slicer, int PartNo)>> _sheetPivotSlicers = [];
        private readonly Dictionary<int, List<(Timeline Timeline, int PartNo)>> _sheetTimelines = [];
        private readonly Dictionary<int, uint> _pivotSlicerCacheIds = [];
        private readonly List<string> _timelineCacheNames = [];
        private readonly List<int> _timelineCachePartNos = [];
        private List<PivotSlicer>? _pendingPivotSlicers;
        private List<Timeline>? _pendingTimelines;
        private int _nextTimelinePart = 1;
        private readonly List<string> _slicerCacheNames = [];
        private readonly List<int> _slicerCachePartNos = [];
        private readonly HashSet<string> _slicerNames = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _slicerCacheNamesSet = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _slicerTargets = new(StringComparer.Ordinal);
        private readonly List<(string Path, string Xml, string ContentType)> _slicerPartFiles = [];
        private readonly Dictionary<string, (int Id, string[] Names)> _tableInfoByName = new(StringComparer.OrdinalIgnoreCase);
        private int _nextSlicerPart = 1;
        private readonly Dictionary<int, List<PivotRender>> _sheetPivots = [];
        private readonly Dictionary<string, List<PivotRender>> _pendingPivots = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<PivotRender> _pivotRenders = [];
        private readonly HashSet<string> _pivotNames = new(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<int> _writtenSheets = [];
        private int _nextPivotId = 1;
        private List<PivotFeeder>? _activePivotFeeders;
        private Dictionary<(int Row, int Column), object?>? _pivotOverlay;
        private string _currentPivotSheetName = string.Empty;
        private readonly Dictionary<int, List<int>> _sheetChartIds = [];
        private readonly Dictionary<int, List<SheetComment>> _sheetComments = [];
        private readonly Dictionary<int, List<SheetThreadedComment>> _sheetThreadedComments = [];
        private readonly Dictionary<int, string> _threadedXmlBySheet = [];
        private string? _personsXml;
        private byte[]? _vbaProject;
        private string? _vbaName;
        private bool _threadedPrepared;
        private bool HasDrawings => _sheetImages.Count > 0 || _sheetCharts.Count > 0 || _sheetShapes.Count > 0
            || _sheetSlicers.Count > 0 || _sheetPivotSlicers.Count > 0 || _sheetTimelines.Count > 0;

        private SortedSet<int> DrawingSheetIndexes()
        {
            var indexes = new SortedSet<int>();
            foreach (int sheetIndex in _sheetImages.Keys)
            {
                indexes.Add(sheetIndex);
            }
            foreach (int sheetIndex in _sheetCharts.Keys)
            {
                indexes.Add(sheetIndex);
            }
            foreach (int sheetIndex in _sheetShapes.Keys)
            {
                indexes.Add(sheetIndex);
            }
            foreach (int sheetIndex in _sheetSlicers.Keys)
            {
                indexes.Add(sheetIndex);
            }
            foreach (int sheetIndex in _sheetPivotSlicers.Keys)
            {
                indexes.Add(sheetIndex);
            }
            foreach (int sheetIndex in _sheetTimelines.Keys)
            {
                indexes.Add(sheetIndex);
            }
            return indexes;
        }

        private bool HasSheetDrawing(int sheetIndex)
        {
            bool hasImages = _sheetImages.TryGetValue(sheetIndex, out List<Image>? images) && images.Count > 0;
            bool hasCharts = _sheetCharts.TryGetValue(sheetIndex, out List<Chart>? charts) && charts.Count > 0;
            bool hasShapes = _sheetShapes.TryGetValue(sheetIndex, out List<Shape>? shapes) && shapes.Count > 0;
            bool hasSlicers = _sheetSlicers.TryGetValue(sheetIndex, out var slicers) && slicers.Count > 0;
            bool hasPivotSlicers = _sheetPivotSlicers.TryGetValue(sheetIndex, out var pivotSlicers) && pivotSlicers.Count > 0;
            bool hasTimelines = _sheetTimelines.TryGetValue(sheetIndex, out var timelines) && timelines.Count > 0;
            return hasImages || hasCharts || hasShapes || hasSlicers || hasPivotSlicers || hasTimelines;
        }

        private void AssignChartIds()
        {
            _sheetChartIds.Clear();
            int nextChartId = 1;
            foreach (int sheetIndex in DrawingSheetIndexes())
            {
                if (!_sheetCharts.TryGetValue(sheetIndex, out List<Chart>? charts) || charts.Count == 0)
                {
                    continue;
                }
                var ids = new List<int>(charts.Count);
                for (int i = 0; i < charts.Count; i++)
                {
                    ids.Add(nextChartId++);
                }
                _sheetChartIds[sheetIndex] = ids;
            }
        }
        private List<TableWriteState>? _activeTables;
        private int? _hyperlinkStyleXf;
        internal readonly List<DifferentialStyle> _dxfList = [];
        private readonly Dictionary<DifferentialStyle, int> _dxfIndex = new();

        private const double _dateTimeWidth = 16.0;
        private const double _dateWidth = 10.86;

        /// <summary>cellXfs index for date style (yyyy-mm-dd style numFmtId 14).</summary>
        internal const int XfStyleDate = 1;
        /// <summary>cellXfs index for datetime style (yyyy-mm-dd hh:mm:ss numFmtId 22).</summary>
        internal const int XfStyleDateTime = 2;
        /// <summary>cellXfs index for bold header (font 1).</summary>
        internal const int XfStyleBoldHeader = 3;

        /// <summary>Built-in number-format id for dates (numFmtId 14).</summary>
        private const int NumFmtIdDate = 14;
        /// <summary>Built-in number-format id for date-times (numFmtId 22).</summary>
        private const int NumFmtIdDateTime = 22;

        /// <summary>
        /// Creates a new XLSX writer that will write to a file at <paramref name="filePath"/>.
        /// The file is replaced atomically when the workbook is saved; a failed write
        /// leaves any existing file at <paramref name="filePath"/> unchanged.
        /// </summary>
        /// <param name="filePath">Path of the .xlsx file to create.</param>
        /// <param name="bufferSize">Size of the I/O write buffer.</param>
        /// <param name="InMemoryMode">If true, sheet content is written directly to the zip entry stream; if false, a temp file is used per sheet.</param>
        /// <param name="useScharedStrings">If true, string values are deduplicated via the sharedStrings part.</param>
        /// <param name="_clvl">
        /// Optional ZIP compression level. When omitted, a balanced zlib level 3 is used
        /// (matching xlspy and justybase_spreadsheet_tasks). Pass
        /// <see cref="CompressionLevel.Optimal"/> for the previous level-6 behaviour.
        /// </param>
        public XlsxWriter(string filePath, int bufferSize = 65536, bool InMemoryMode = true, bool useScharedStrings = true, CompressionLevel? _clvl = null)
        {
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);

            FileStream fs = null!;
            try
            {
                // Write to a staging file next to the target and publish it atomically
                // in ExcelWriter.Save, so a failed write leaves any existing file intact.
                fs = new FileStream(ConfigureStagedOutput(filePath), FileMode.CreateNew);
                _newExcelFileStream = fs;
                _bufferSize = bufferSize;
                _inMemoryMode = InMemoryMode;
                TryToSpecifyWidthForMemoryMode = InMemoryMode;
                _useScharedStrings = useScharedStrings;
                _excelArchiveFile = new ExcelZipWriter(_newExcelFileStream, _clvl, leaveOpen: false);
                _excelStreamWasProvided = false;
            }
            catch
            {
                fs?.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Creates a new XLSX writer that writes to the supplied <see cref="Stream"/>.
        /// </summary>
        /// <param name="stream">Destination stream. The writer takes ownership of the stream position but does not close it unless <paramref name="leaveExcelArchiveOpen"/> is false.</param>
        /// <param name="bufferSize">Size of the I/O write buffer.</param>
        /// <param name="InMemoryMode">If true, sheet content is written directly to the zip entry stream.</param>
        /// <param name="useScharedStrings">If true, string values are deduplicated via the sharedStrings part.</param>
        /// <param name="_clvl">
        /// Optional ZIP compression level. When omitted, a balanced zlib level 3 is used for
        /// seekable streams. Non-seekable streams fall back to <see cref="CompressionLevel.Optimal"/>.
        /// </param>
        /// <param name="leaveExcelArchiveOpen">If true, the underlying archive is left open when <see cref="Save"/> runs. Defaults to true for the stream ctor; the file-path ctor always sets it to false.</param>
        public XlsxWriter(Stream stream, int bufferSize = 65536, bool InMemoryMode = true, bool useScharedStrings = true, CompressionLevel? _clvl = null, bool leaveExcelArchiveOpen = true)
        {
            ArgumentNullException.ThrowIfNull(stream);
            _excelStreamWasProvided = true;
            _newExcelFileStream = BeginStreamSpool(stream, leaveExcelArchiveOpen);
            _bufferSize = bufferSize;
            _inMemoryMode = InMemoryMode;
            TryToSpecifyWidthForMemoryMode = InMemoryMode;
            _useScharedStrings = useScharedStrings;
            _excelArchiveFile = new ExcelZipWriter(_newExcelFileStream, _clvl, true);
        }


        static XlsxWriter()
        {
            var lettersX = new List<string>();

            for (int i = 65; i < 91; i++)
            {
                lettersX.Add(((char)i).ToString());
            }

            var tempList = new List<string>();
            foreach (var item in lettersX)
            {

                for (int i = 65; i < 91; i++)
                {
                    tempList.Add(item + ((char)i).ToString());
                }
            }

            var tempList2 = new List<string>();
            foreach (var item in tempList)
            {
                if (item.CompareTo("XY") > 0)
                {
                    break;
                }

                for (int i = 65; i < 91; i++)
                {
                    tempList2.Add(item + ((char)i).ToString());
                }
            }

            lettersX.AddRange(tempList);
            lettersX.AddRange(tempList2);
            _letters = lettersX.ToArray();
        }
        private static string GetTempFileFullPath()
        {
            return $"{Path.GetTempPath()}\\{Path.GetRandomFileName()}";
        }
        public override void Save()
        {
            if (_pendingPivots.Count > 0)
            {
                var missing = _pendingPivots.Keys
                    .Where(name => _sheetList.All(sheet => !string.Equals(sheet.name, name, StringComparison.OrdinalIgnoreCase)))
                    .ToList();
                if (missing.Count > 0)
                {
                    throw new ArgumentException(
                        $"pivot target sheet(s) {string.Join(", ", missing)} were never added to the workbook");
                }
                var unwritten = _pendingPivots.Keys
                    .Where(name =>
                    {
                        int index = _sheetList.FindIndex(sheet =>
                            string.Equals(sheet.name, name, StringComparison.OrdinalIgnoreCase));
                        return !_writtenSheets.Contains(index);
                    })
                    .ToList();
                if (unwritten.Count > 0)
                {
                    throw new UnsupportedFeatureException(
                        $"pivot target sheet(s) {string.Join(", ", unwritten)} were added but never written; " +
                        "write the sheet (possibly with no rows) after its source sheet");
                }
            }
            DoOnCompress();
            if (!_inMemoryMode)
            {
                for (int i = 0; i < sheetCnt + 1; i++)
                {
                    _excelArchiveFile.CreateEntryFromFile(_sheetList[i].pathOnDisc, _sheetList[i].pathInArchive);
                    File.Delete(_sheetList[i].pathOnDisc);
                }
            }
            base.Save();
        }
        public override void AddSheet(string sheetName, bool hidden = false)
        {
            string archveSheetName = "sheet" + (sheetCnt + 2);
            _sheetList.Add((sheetName, String.Format(@"xl/worksheets/{0}.xml", archveSheetName), XlsxWriter.GetTempFileFullPath(), hidden, archveSheetName, (sheetCnt + 2),null));
            //_sheetList.Add((sheetName, String.Format(@"xl/worksheets/{0}.xml", sheetName), getTempFileFullPath(), hidden, sheetName));
        }
        public override void WriteSheet(IDataReader dataReader, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            sheetCnt++;
            this._areHeaders = headers;
            _dataColReader = new DataColReader(dataReader, headers, maxRows);
            if (_inMemoryMode)
            {
                var e1 = _excelArchiveFile.CreateEntry(_sheetList[sheetCnt].pathInArchive);
                using StreamWriter daneZakladkiX = new FormattingStreamWriter(e1.Open(), Encoding.UTF8, bufferSize: _bufferSize, CultureInfo.InvariantCulture.NumberFormat);
                _rowsCount = WriteSheet(daneZakladkiX, startingRow, startingColumn, doAutofilter: doAutofilter) - 1;
            }
            else
            {
                using StreamWriter sheedData = new FormattingStreamWriter(_sheetList[sheetCnt].pathOnDisc, false, Encoding.UTF8, bufferSize: _bufferSize, CultureInfo.InvariantCulture.NumberFormat);
                _rowsCount = WriteSheet(sheedData, startingRow, startingColumn, doAutofilter: doAutofilter) - 1;
            }
        }
        public override void WriteSheet(DataTable dataTable, Boolean headers = true, int maxRows = -1, int startingRow = 0, int startingColumn = 0, bool doAutofilter = false)
        {
            sheetCnt++;
            this._areHeaders = headers;
            _dataColReader = new DataColReader(dataTable, headers, maxRows);
            if (_inMemoryMode)
            {
                var e1 = _excelArchiveFile.CreateEntry(_sheetList[sheetCnt].pathInArchive);
                using StreamWriter daneZakladkiX = new FormattingStreamWriter(e1.Open(), Encoding.UTF8, bufferSize: _bufferSize, CultureInfo.InvariantCulture.NumberFormat);
                _rowsCount = WriteSheet(daneZakladkiX, startingRow, startingColumn,doAutofilter: doAutofilter) - 1;
            }
            else
            {
                using StreamWriter daneZakladkiX = new FormattingStreamWriter(_sheetList[sheetCnt].pathOnDisc, false, Encoding.UTF8, bufferSize: _bufferSize, CultureInfo.InvariantCulture.NumberFormat);
                _rowsCount = WriteSheet(daneZakladkiX, startingRow, startingColumn, doAutofilter: doAutofilter) - 1;
            }
        }

        private static readonly CultureInfo _invariantCulture = CultureInfo.InvariantCulture;
        private const int BUFFER_SIZE = 65_536;
        private const int BUFFER_SIZE_HALF = BUFFER_SIZE / 2;
        private char[] _buffer = new char[BUFFER_SIZE];
        private int _currentBufferOffset = 0;
        private int _currentStartingColumn;
        private void WriteByteToBuffer(byte val)
        {
            val.TryFormat(_buffer.AsSpan(_currentBufferOffset), out int len, default, _invariantCulture);
            _currentBufferOffset += len;
        }
        private void WritesByteToBuffer(sbyte val)
        {
            val.TryFormat(_buffer.AsSpan(_currentBufferOffset), out int len, default, _invariantCulture);
            _currentBufferOffset += len;
        }

        private void WriteInt16ToBuffer(Int16 val)
        {
            val.TryFormat(_buffer.AsSpan(_currentBufferOffset), out int len, default, _invariantCulture);
            _currentBufferOffset += len;
        }

        private void WriteInt32ToBuffer(Int32 val)
        {
            val.TryFormat(_buffer.AsSpan(_currentBufferOffset), out int len, default, _invariantCulture);
            _currentBufferOffset += len;
        }
        private void WriteInt64ToBuffer(Int64 val)
        {
            val.TryFormat(_buffer.AsSpan(_currentBufferOffset), out int len, default, _invariantCulture);
            _currentBufferOffset += len;
        }
        private void WriteDoubleToBuffer(double val)
        {
            val.TryFormat(_buffer.AsSpan(_currentBufferOffset), out int len, default, _invariantCulture);
            _currentBufferOffset += len;
        }
        private void WriteFloatToBuffer(float val)
        {
            val.TryFormat(_buffer.AsSpan(_currentBufferOffset), out int len, default, _invariantCulture);
            _currentBufferOffset += len;
        }

        //private void writeStringToBuffer(string val)
        //{
        //    for (int i = 0; i < val.Length; i++)
        //    {
        //        char c = val[i];
        //        buffer[currentBufferOffset++] = c;
        //    }
        //}
        //[MethodImpl(MethodImplOptions.AggressiveOptimization)]
        private void WriteStringToBuffer(ReadOnlySpan<char> val)
        {
            EnsureBufferCapacity(_currentBufferOffset + val.Length);
            val.CopyTo(_buffer.AsSpan(_currentBufferOffset));
            _currentBufferOffset += val.Length;
        }

        /// <summary>
        /// Guarantees room for <paramref name="required"/> characters plus headroom. The headroom
        /// matters: numeric formatting uses <c>TryFormat</c> into the remaining span (which silently
        /// writes nothing when the span is empty) and several callers append a single character
        /// straight into <c>_buffer</c> after a <see cref="WriteStringToBuffer"/> call.
        /// </summary>
        private void EnsureBufferCapacity(int required)
        {
            const int headroom = 64;
            if (required + headroom <= _buffer.Length)
            {
                return;
            }

            int newSize = _buffer.Length;
            while (newSize < required + headroom)
            {
                newSize *= 2;
            }
            Array.Resize(ref _buffer, newSize);
        }

        /// <summary>True when <paramref name="val"/> has an ST_Xstring escape <c>_xHHHH_</c> starting at <paramref name="i"/>.</summary>
        private static bool IsXstringEscapeAt(ReadOnlySpan<char> val, int i)
        {
            if (i + 7 > val.Length || val[i + 1] != 'x' || val[i + 6] != '_')
            {
                return false;
            }
            for (int k = i + 2; k < i + 6; k++)
            {
                if (!Uri.IsHexDigit(val[k])) return false;
            }
            return true;
        }

        private void WriteXmlEscapedToBuffer(ReadOnlySpan<char> val)
        {
            int specialIdx = val.IndexOfAny(['&', '<', '>', '"', '\'', '\r', '_']);
            if (specialIdx < 0)
            {
                EnsureBufferCapacity(_currentBufferOffset + val.Length + 8);
                val.CopyTo(_buffer.AsSpan(_currentBufferOffset));
                _currentBufferOffset += val.Length;
                return;
            }

            // Worst case is 7 characters per input character ("_x005F_"). A single long cell can
            // be larger than the default row buffer, so grow it instead of dropping the value.
            EnsureBufferCapacity(_currentBufferOffset + (val.Length * 7) + 64);
            val[..specialIdx].CopyTo(_buffer.AsSpan(_currentBufferOffset));
            _currentBufferOffset += specialIdx;
            for (int i = specialIdx; i < val.Length; i++)
            {
                char c = val[i];
                switch (c)
                {
                    case '&':
                        "&amp;".CopyTo(_buffer.AsSpan(_currentBufferOffset));
                        _currentBufferOffset += 5;
                        break;
                    case '<':
                        "&lt;".CopyTo(_buffer.AsSpan(_currentBufferOffset));
                        _currentBufferOffset += 4;
                        break;
                    case '>':
                        "&gt;".CopyTo(_buffer.AsSpan(_currentBufferOffset));
                        _currentBufferOffset += 4;
                        break;
                    case '"':
                        "&quot;".CopyTo(_buffer.AsSpan(_currentBufferOffset));
                        _currentBufferOffset += 6;
                        break;
                    case '\'':
                        "&apos;".CopyTo(_buffer.AsSpan(_currentBufferOffset));
                        _currentBufferOffset += 6;
                        break;
                    case '\r':
                        "&#13;".CopyTo(_buffer.AsSpan(_currentBufferOffset));
                        _currentBufferOffset += 5;
                        break;
                    case '_' when IsXstringEscapeAt(val, i):
                        // Only the underscore changes: `_x0041_` becomes `_x005F_x0041_`.
                        "_x005F_".CopyTo(_buffer.AsSpan(_currentBufferOffset));
                        _currentBufferOffset += 7;
                        break;
                    default:
                        _buffer[_currentBufferOffset++] = c;
                        break;
                }
            }
        }

        public bool TryToSpecifyWidthForMemoryMode { get; set; }

        private bool HasFixedColumnWidths => _activeSheetOptions is { ColumnWidths.Count: > 0 };

        private string BuildSheetPrXml()
        {
            string content = _activeSheetOptions?.TabColorRgb is { } rgb
                ? $"<tabColor rgb=\"{rgb}\"/>"
                : string.Empty;
            content += PrintSettingsWriter.BuildXlsxSheetPrExtra(_activeSheetOptions?.PrintSettings);
            return content.Length > 0 ? $"<sheetPr>{content}</sheetPr>" : string.Empty;
        }

        private string BuildSheetViewsXml(bool doAutofilter)
        {
            string tabSelected = sheetCnt == 0 ? " tabSelected=\"1\"" : string.Empty;
            string viewAttributes = _activeSheetOptions?.SheetViewAttributes() ?? string.Empty;
            string pane;
            if (_activeSheetOptions?.Freeze is { } freeze)
            {
                string splits = string.Empty;
                if (freeze.XSplit > 0) splits += $" xSplit=\"{freeze.XSplit}\"";
                if (freeze.YSplit > 0) splits += $" ySplit=\"{freeze.YSplit}\"";
                pane = $"<pane{splits} topLeftCell=\"{freeze.TopLeftCell}\" activePane=\"{freeze.ActivePane}\" state=\"frozen\"/>"
                    + $"<selection pane=\"{freeze.ActivePane}\" activeCell=\"{freeze.TopLeftCell}\" sqref=\"{freeze.TopLeftCell}\"/>";
            }
            else if (doAutofilter)
            {
                // Legacy behaviour: an AutoFilter sheet also froze the header row.
                pane = "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\"/>";
            }
            else
            {
                pane = string.Empty;
            }

            string outlineAttributes = string.Empty;
            if (_activeSheetOptions?.RowOutline is { MaxLevel: > 0 } rowOutline)
                outlineAttributes += $" outlineLevelRow=\"{rowOutline.MaxLevel}\"";
            if (_activeSheetOptions?.ColumnOutline is { MaxLevel: > 0 } columnOutline)
                outlineAttributes += $" outlineLevelCol=\"{columnOutline.MaxLevel}\"";
            return $"<sheetViews><sheetView{tabSelected} workbookViewId=\"0\"{viewAttributes}>{pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight=\"15\"{outlineAttributes}/>";
        }

        private bool HasOutline => _activeSheetOptions?.RowOutline is not null || _activeSheetOptions?.ColumnOutline is not null;

        private string BuildRowAttributes(int absoluteRowIndex)
        {
            var options = _activeSheetOptions;
            if (options is null)
                return string.Empty;
            var builder = new StringBuilder();
            if (options.RowHeights.TryGetValue(absoluteRowIndex, out double height))
            {
                builder.Append(" ht=\"").Append(height.ToString(CultureInfo.InvariantCulture)).Append("\" customHeight=\"1\"");
            }
            bool outlineHidden = false;
            if (options.RowOutline is { } outline)
            {
                (int level, outlineHidden) = outline.StateAt(absoluteRowIndex);
                if (level > 0)
                {
                    builder.Append(" outlineLevel=\"").Append(level).Append('"');
                }
                if (outline.CollapsedAt(absoluteRowIndex))
                {
                    builder.Append(" collapsed=\"1\"");
                }
            }
            if (options.HiddenRows.Contains(absoluteRowIndex) || outlineHidden)
            {
                builder.Append(" hidden=\"1\"");
            }
            return builder.ToString();
        }

        private void WriteColsXml(StreamWriter sheetWritter, int columnCount, int startingColumn, bool inMemoryMode)
        {
            var options = _activeSheetOptions;
            var hiddenColumns = options?.HiddenColumns;
            var outline = options?.ColumnOutline;
            int dataLast = startingColumn + columnCount - 1;

            bool inMemoryWidths = inMemoryMode && TryToSpecifyWidthForMemoryMode
                && (_dataColReader._dataReader != null || _dataColReader._dataTable != null);
            bool anyDataCols = false;
            if (inMemoryMode)
            {
                anyDataCols = inMemoryWidths || HasFixedColumnWidths;
            }
            else if (_colWidthsArray is not null)
            {
                for (int i = 0; i < columnCount; i++)
                {
                    bool hasFixed = TryGetFixedColumnWidth(i + startingColumn, out _);
                    if (_colWidthsArray[i] != 1.0 || hasFixed)
                    {
                        anyDataCols = true;
                        break;
                    }
                }
                if (!anyDataCols && HasFixedColumnWidths)
                    anyDataCols = true;
            }

            var extraColumns = new SortedSet<int>();
            if (hiddenColumns is not null)
            {
                foreach (int column in hiddenColumns) extraColumns.Add(column);
            }
            if (outline is not null)
            {
                foreach (int column in outline.Indices()) extraColumns.Add(column);
            }
            if (options?.ColumnWidths is { } fixedWidths)
            {
                foreach (int column in fixedWidths.Keys) extraColumns.Add(column);
            }

            if (!anyDataCols && extraColumns.Count == 0)
                return;

            var columns = new SortedSet<int>();
            if (anyDataCols)
            {
                for (int i = 0; i < columnCount; i++)
                {
                    int absoluteColumn = i + startingColumn;
                    bool hasFixed = TryGetFixedColumnWidth(absoluteColumn, out _);
                    if (inMemoryMode)
                    {
                        if (inMemoryWidths || hasFixed)
                            columns.Add(absoluteColumn);
                    }
                    else if (_colWidthsArray is not null && (_colWidthsArray[i] != 1.0 || hasFixed))
                    {
                        columns.Add(absoluteColumn);
                    }
                }
            }
            columns.UnionWith(extraColumns);
            if (columns.Count == 0)
                return;

            sheetWritter.Write("<cols>");
            foreach (int absoluteColumn in columns)
            {
                if (absoluteColumn < 0 || absoluteColumn >= 16_384)
                    continue;
                bool hasFixed = TryGetFixedColumnWidth(absoluteColumn, out double fixedWidth);
                bool inData = absoluteColumn >= startingColumn && absoluteColumn <= dataLast;
                double autoWidth = inData && _colWidthsArray is not null && absoluteColumn - startingColumn < _colWidthsArray.Length
                    ? _colWidthsArray[absoluteColumn - startingColumn]
                    : 1.0;
                bool emitWithWidth;
                if (inData && anyDataCols)
                {
                    emitWithWidth = inMemoryMode
                        ? (inMemoryWidths || hasFixed)
                        : (hasFixed || autoWidth != 1.0);
                }
                else
                {
                    emitWithWidth = false;
                }

                if (emitWithWidth)
                {
                    double width = hasFixed ? fixedWidth : (inMemoryMode ? autoWidth : Math.Min(autoWidth, _MAX_WIDTH));
                    sheetWritter.Write(String.Format(CultureInfo.InvariantCulture.NumberFormat,
                        "<col min=\"{0}\" max=\"{0}\" width=\"{1}\" bestFit = \"1\" customWidth=\"1\"",
                        absoluteColumn + 1, width));
                }
                else if (hasFixed)
                {
                    sheetWritter.Write(String.Format(CultureInfo.InvariantCulture.NumberFormat,
                        "<col min=\"{0}\" max=\"{0}\" width=\"{1}\" bestFit = \"1\" customWidth=\"1\"",
                        absoluteColumn + 1, fixedWidth));
                }
                else
                {
                    sheetWritter.Write(String.Format(CultureInfo.InvariantCulture.NumberFormat,
                        "<col min=\"{0}\" max=\"{0}\" width=\"8.43\" customWidth=\"0\"",
                        absoluteColumn + 1));
                }
                if (hiddenColumns is not null && hiddenColumns.Contains(absoluteColumn))
                {
                    sheetWritter.Write(" hidden=\"1\"");
                }
                if (outline is not null)
                {
                    (int level, _) = outline.StateAt(absoluteColumn);
                    if (level > 0)
                    {
                        sheetWritter.Write(" outlineLevel=\"");
                        sheetWritter.Write(level);
                        sheetWritter.Write("\"");
                    }
                    if (outline.CollapsedAt(absoluteColumn))
                    {
                        sheetWritter.Write(" collapsed=\"1\"");
                    }
                }
                sheetWritter.Write("/>");
            }
            sheetWritter.Write("</cols>");
        }

        private int HyperlinkStyleXf(CellStyle? cellStyle)
            => cellStyle is not null
                ? RegisterStyle(cellStyle)
                : (_hyperlinkStyleXf ??= RegisterStyle(new CellStyle { FontColor = "0563C1", Underline = true }));

        private bool TryWriteCoercedFormattedString(string text, int xfIndex, int column, int rowNumber, bool hasGap)
        {
            if (StringsToFormulas && text.Length > 1 && text[0] == '=')
            {
                WriteFormulaCell(new Formula(text), hasGap, column, rowNumber, xfIndex);
                return true;
            }

            if (StringsToNumbers && TryParsePlainDecimal(text, out object number))
            {
                WriteFormattedCell(number, xfIndex, column, rowNumber, hasGap);
                return true;
            }

            if (StringsToUrls && IsCoercibleUrl(text))
            {
                WriteHyperlinkCell(new Hyperlink(text), hasGap, column, rowNumber, xfIndex);
                return true;
            }

            return false;
        }

        private void WriteHyperlinkCell(Hyperlink hyperlink, bool hasGap, int column, int rowNumber, int styleXf)
        {
            string reference = _letters[column + _currentStartingColumn] + rowNumber;
            if (!_sheetHyperlinks.TryGetValue(sheetCnt, out var links))
            {
                links = [];
                _sheetHyperlinks[sheetCnt] = links;
            }
            links.Add((reference, hyperlink));

            string label = hyperlink.Text;
            ValidateCellText(label);
            WriteCellStart(hasGap, column, rowNumber, styleXf);
            if (!_useScharedStrings)
            {
                if (ShouldPreserveWhitespace(label))
                    WriteStringToBuffer(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
                else
                    WriteStringToBuffer(" t=\"inlineStr\"><is><t>");
                WriteXmlEscapedToBuffer(label);
                WriteStringToBuffer("</t></is></c>");
            }
            else
            {
                int stringIndex = _sharedStrings.GetOrAddPlain(label);
                WriteStringToBuffer(" t=\"s\"><v>");
                WriteInt32ToBuffer(stringIndex);
                WriteStringToBuffer("</v></c>");
            }
        }

        private string BuildHyperlinksXml()
        {
            if (!_sheetHyperlinks.TryGetValue(sheetCnt, out var links) || links.Count == 0)
                return string.Empty;
            var builder = new StringBuilder();
            builder.Append("<hyperlinks>");
            int tableCount = _sheetTableIds.TryGetValue(sheetCnt, out var tableIds) ? tableIds.Count : 0;
            int relId = tableCount;
            foreach (var (reference, link) in links)
            {
                builder.Append("<hyperlink ref=\"").Append(reference).Append('"');
                if (link.IsInternal)
                {
                    builder.Append(" location=\"").Append(EscapeXmlAttribute(link.Location!)).Append('"');
                }
                else
                {
                    relId++;
                    builder.Append(" r:id=\"rId").Append(relId).Append('"');
                }

                if (link.Tooltip is not null)
                    builder.Append(" tooltip=\"").Append(EscapeXmlAttribute(link.Tooltip)).Append('"');
                builder.Append("/>");
            }
            builder.Append("</hyperlinks>");
            return builder.ToString();
        }

        internal static string EscapeXmlAttribute(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;")
            .Replace("\"", "&quot;");

        private int RegisterDxfStyle(DifferentialStyle dxf)
        {
            Font? font = dxf.Font is { } rawFont && !ConditionalFormattingValidation.IsEmptyFont(rawFont)
                ? rawFont
                : null;
            IFill? fill = dxf.Fill is PatternFill patternFill && patternFill.IsEmpty ? null : dxf.Fill;
            Border? border = dxf.Border is { } rawBorder && !rawBorder.IsEmpty ? rawBorder : null;
            Alignment? alignment = dxf.Alignment is { } rawAlignment && !rawAlignment.IsEmpty ? rawAlignment : null;
            Protection? protection = dxf.Protection is { } rawProtection && !rawProtection.IsEmpty ? rawProtection : null;
            if (dxf.NumberFormat is not null && !_formatRegistry.ContainsKey(dxf.NumberFormat))
            {
                _formatRegistry[dxf.NumberFormat] = _nextNumFmtId++;
            }
            var normalized = new DifferentialStyle(font, fill, border, dxf.NumberFormat, alignment, protection);
            if (_dxfIndex.TryGetValue(normalized, out int existing))
            {
                return existing;
            }
            int index = _dxfList.Count;
            _dxfList.Add(normalized);
            _dxfIndex[normalized] = index;
            return index;
        }

        private static string EscapeFormatCode(string value) => value
            .Replace("&", "&amp;")
            .Replace("\"", "&quot;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;");

        private string BuildDxfsXml()
        {
            if (_dxfList.Count == 0)
            {
                return "<dxfs count=\"0\"/>";
            }
            var builder = new StringBuilder();
            builder.Append("<dxfs count=\"").Append(_dxfList.Count).Append("\">");
            foreach (DifferentialStyle dxf in _dxfList)
            {
                builder.Append("<dxf>");
                if (dxf.Font is not null)
                {
                    builder.Append(StyleXml.FontXml(dxf.Font, forDxf: true));
                }
                if (dxf.NumberFormat is not null)
                {
                    int numFmtId = _formatRegistry[dxf.NumberFormat];
                    builder.Append("<numFmt numFmtId=\"").Append(numFmtId)
                        .Append("\" formatCode=\"").Append(EscapeFormatCode(dxf.NumberFormat)).Append("\"/>");
                }
                if (dxf.Fill is not null)
                {
                    builder.Append(StyleXml.FillXml(dxf.Fill, forDxf: true));
                }
                if (dxf.Alignment is not null)
                {
                    builder.Append(StyleXml.AlignmentXml(dxf.Alignment));
                }
                if (dxf.Border is not null)
                {
                    builder.Append(StyleXml.BorderXml(dxf.Border));
                }
                if (dxf.Protection is not null)
                {
                    builder.Append(StyleXml.ProtectionXml(dxf.Protection));
                }
                builder.Append("</dxf>");
            }
            builder.Append("</dxfs>");
            return builder.ToString();
        }

        private string BuildMergeCellsXml()
        {
            if (_activeSheetOptions is null || _activeSheetOptions.Merges.Length == 0)
                return string.Empty;
            var builder = new StringBuilder();
            builder.Append("<mergeCells count=\"").Append(_activeSheetOptions.Merges.Length).Append("\">");
            foreach (string merge in _activeSheetOptions.Merges)
                builder.Append("<mergeCell ref=\"").Append(merge).Append("\"/>");
            builder.Append("</mergeCells>");
            return builder.ToString();
        }

        private void BeginSheetPivots()
        {
            _activePivotFeeders = null;
            _pivotOverlay = null;
            _currentPivotSheetName = _sheetList[sheetCnt].name;
            _writtenSheets.Add(sheetCnt);
            if (_pendingPivots.TryGetValue(_currentPivotSheetName, out List<PivotRender>? pending))
            {
                _pendingPivots.Remove(_currentPivotSheetName);
                _pivotOverlay = PivotParts.MergeCells(pending);
                _sheetPivots[sheetCnt] = pending.ToList();
            }
            _pendingPivotSlicers = null;
            _pendingTimelines = null;
            if (_activeSheetOptions is null)
            {
                return;
            }
            List<PivotPlan> plans = PivotParts.NormalizePlans(
                _activeSheetOptions.Pivots, _activeSheetOptions.Tables, _pivotNames, _currentPivotSheetName);
            foreach (PivotPlan plan in plans)
            {
                int targetIndex = _sheetList.FindIndex(sheet =>
                    string.Equals(sheet.name, plan.TargetSheet, StringComparison.OrdinalIgnoreCase));
                if (targetIndex >= 0 && targetIndex != sheetCnt && _writtenSheets.Contains(targetIndex))
                {
                    throw new ArgumentException(
                        $"pivot target sheet '{plan.TargetSheet}' was written before its source sheet; " +
                        "write the pivot's sheet after the source sheet");
                }
            }
            if (_activeSheetOptions.PivotSlicers.Length > 0)
            {
                _pendingPivotSlicers = SlicerParts.NormalizePivotSlicers(
                    _activeSheetOptions.PivotSlicers, plans, _slicerNames, _slicerCacheNamesSet, _slicerTargets);
            }
            if (_activeSheetOptions.Timelines.Length > 0)
            {
                _pendingTimelines = SlicerParts.NormalizeTimelines(
                    _activeSheetOptions.Timelines, plans, _activeSheetOptions.Tables,
                    _slicerNames, _slicerCacheNamesSet, _slicerTargets);
            }
            _activePivotFeeders = plans
                .Select(plan => new PivotFeeder(plan, trackAllFields: _activeSheetOptions.Timelines.Length > 0))
                .ToList();
        }

        private void FeedPivotRow(int absoluteRow, int startingColumn, int columnCount)
        {
            if (_activePivotFeeders is not { Count: > 0 })
            {
                return;
            }
            try
            {
                foreach (PivotFeeder feeder in _activePivotFeeders)
                {
                    feeder.Feed(absoluteRow, absoluteColumn =>
                    {
                        int relative = absoluteColumn - startingColumn;
                        return relative >= 0 && relative < columnCount
                            ? _dataColReader.GetValue(relative)
                            : null;
                    });
                }
            }
            catch
            {
                MarkAborted();
                throw;
            }
        }

        private int PlacePivots(int rowNum, int startingRow, int startingColumn, Action flushBuffer)
        {
            if (_pivotOverlay is not null)
            {
                var tail = new Dictionary<int, Dictionary<int, object?>>();
                foreach (var ((row, column), value) in _pivotOverlay)
                {
                    if (row >= startingRow + rowNum)
                    {
                        if (!tail.TryGetValue(row, out Dictionary<int, object?>? cells))
                        {
                            cells = new Dictionary<int, object?>();
                            tail[row] = cells;
                        }
                        cells[column] = value;
                    }
                }
                if (tail.Count > 0)
                    rowNum = WritePivotRows(tail, rowNum, startingRow, startingColumn, flushBuffer);
            }
            if (_activePivotFeeders is not { Count: > 0 })
            {
                return rowNum;
            }

            var renders = new List<PivotRender>();
            foreach (PivotFeeder feeder in _activePivotFeeders)
            {
                PivotRender render = feeder.Result();
                render.PivotId = _nextPivotId;
                render.CacheId = _nextPivotId++;
                render.NumFmtIds = render.Pivot.Values
                    .Select(spec => spec.NumberFormat is null ? (int?)null : RegisterNumberFormatId(spec.NumberFormat))
                    .ToList();
                _pivotRenders.Add(render);
                renders.Add(render);
            }
            var sameSheet = renders
                .Where(render => string.Equals(render.Plan.TargetSheet, _currentPivotSheetName, StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (sameSheet.Count > 0)
            {
                Dictionary<(int Row, int Column), object?> merged = PivotParts.MergeCells(sameSheet);
                int firstRow = merged.Keys.Min(key => key.Row);
                int firstFreeRow = startingRow + rowNum;
                if (firstRow < firstFreeRow)
                {
                    throw new ArgumentException(
                        "a pivot table on the source sheet must start below the sheet's data " +
                        $"(first free row {firstFreeRow + 1}); got row {firstRow + 1}");
                }
                var byRow = new Dictionary<int, Dictionary<int, object?>>();
                foreach (var ((row, column), value) in merged)
                {
                    if (!byRow.TryGetValue(row, out Dictionary<int, object?>? cells))
                    {
                        cells = new Dictionary<int, object?>();
                        byRow[row] = cells;
                    }
                    cells[column] = value;
                }
                rowNum = WritePivotRows(byRow, rowNum, startingRow, startingColumn, flushBuffer);
                if (!_sheetPivots.TryGetValue(sheetCnt, out List<PivotRender>? placed))
                {
                    placed = [];
                    _sheetPivots[sheetCnt] = placed;
                }
                placed.AddRange(sameSheet);
            }
            foreach (PivotRender render in renders)
            {
                if (sameSheet.Contains(render))
                    continue;
                int targetIndex = _sheetList.FindIndex(sheet =>
                    string.Equals(sheet.name, render.Plan.TargetSheet, StringComparison.OrdinalIgnoreCase));
                if (targetIndex >= 0 && targetIndex != sheetCnt && _writtenSheets.Contains(targetIndex))
                {
                    throw new ArgumentException(
                        $"pivot target sheet '{render.Plan.TargetSheet}' was written before its source sheet");
                }
                if (!_pendingPivots.TryGetValue(render.Plan.TargetSheet, out List<PivotRender>? queue))
                {
                    queue = [];
                    _pendingPivots[render.Plan.TargetSheet] = queue;
                }
                queue.Add(render);
            }
            return rowNum;
        }

        private int WritePivotRows(
            Dictionary<int, Dictionary<int, object?>> rowsByRow, int rowNum, int startingRow, int startingColumn,
            Action flushBuffer)
        {
            foreach (int absoluteRow in rowsByRow.Keys.OrderBy(row => row))
            {
                Dictionary<int, object?> cells = rowsByRow[absoluteRow];
                WriteStringToBuffer("<row r=\"");
                WriteInt32ToBuffer(absoluteRow + 1);
                WriteStringToBuffer("\">");
                int lastWrittenColumn = -1;
                foreach ((int column, object? value) in cells.OrderBy(pair => pair.Key))
                {
                    if (value is null or DBNull)
                        continue;
                    bool hasGap = column > lastWrittenColumn + 1;
                    WritePivotScalarCell(value, hasGap, column - startingColumn, absoluteRow + 1);
                    lastWrittenColumn = column;
                }
                WriteStringToBuffer("</row>");
                if (_currentBufferOffset >= BUFFER_SIZE_HALF)
                    flushBuffer();
                rowNum = Math.Max(rowNum, absoluteRow + 1 - startingRow);
            }
            return rowNum;
        }

        private void WritePivotScalarCell(object rawVal, bool hasGap, int column, int rowNumber)
        {
            int styleXf = -1;
            object value = rawVal;
            if (rawVal is FormattedCell formatted)
            {
                styleXf = RegisterFormat(formatted.Format);
                value = formatted.Value;
            }
            switch (value)
            {
                case string text:
                    ValidateCellText(text);
                    if (!_useScharedStrings)
                    {
                        WriteCellStart(hasGap, column, rowNumber, styleXf);
                        if (ShouldPreserveWhitespace(text))
                            WriteStringToBuffer(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
                        else
                            WriteStringToBuffer(" t=\"inlineStr\"><is><t>");
                        WriteXmlEscapedToBuffer(text);
                        WriteStringToBuffer("</t></is></c>");
                    }
                    else
                    {
                        int stringIndex = _sharedStrings.GetOrAddPlain(text);
                        WriteCellStart(hasGap, column, rowNumber, styleXf);
                        WriteStringToBuffer(" t=\"s\"><v>");
                        WriteInt32ToBuffer(stringIndex);
                        WriteStringToBuffer("</v></c>");
                    }
                    break;
                case bool boolean:
                    WriteCellStart(hasGap, column, rowNumber, styleXf);
                    WriteStringToBuffer(" t=\"b\"><v>");
                    _buffer[_currentBufferOffset++] = boolean ? '1' : '0';
                    WriteStringToBuffer("</v></c>");
                    break;
                case DateTime dateTime:
                    WriteCellStart(hasGap, column, rowNumber, styleXf >= 0 ? styleXf : XfStyleDateTime);
                    WriteStringToBuffer("><v>");
                    WriteDoubleToBuffer(dateTime.ToOADate());
                    WriteStringToBuffer("</v></c>");
                    break;
                case DateOnly dateOnly:
                    WriteCellStart(hasGap, column, rowNumber, styleXf >= 0 ? styleXf : XfStyleDateTime);
                    WriteStringToBuffer("><v>");
                    WriteDoubleToBuffer(dateOnly.ToDateTime(TimeOnly.MinValue).ToOADate());
                    WriteStringToBuffer("</v></c>");
                    break;
                case sbyte or byte or short or ushort or int or uint or long or ulong:
                    WriteCellStart(hasGap, column, rowNumber, styleXf);
                    WriteStringToBuffer("><v>");
                    WriteInt64ToBuffer(Convert.ToInt64(value, CultureInfo.InvariantCulture));
                    WriteStringToBuffer("</v></c>");
                    break;
                case float or double or decimal:
                {
                    double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                    WriteCellStart(hasGap, column, rowNumber, styleXf);
                    if (!double.IsFinite(number))
                    {
                        ThrowIfNonFinite(number);
                        WriteStringToBuffer(" t=\"e\"><v>" + NonFiniteErrorLiteral(number) + "</v></c>");
                    }
                    else
                    {
                        WriteStringToBuffer("><v>");
                        WriteDoubleToBuffer(number);
                        WriteStringToBuffer("</v></c>");
                    }
                    break;
                }
                default:
                {
                    object? converted = PivotParts.PivotCellValue(value);
                    if (converted is not null && !ReferenceEquals(converted, value))
                    {
                        WritePivotScalarCell(converted, hasGap, column, rowNumber);
                    }
                    else
                    {
                        string text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
                        ValidateCellText(text);
                        int stringIndex = _sharedStrings.GetOrAddPlain(text);
                        WriteCellStart(hasGap, column, rowNumber, styleXf);
                        WriteStringToBuffer(" t=\"s\"><v>");
                        WriteInt32ToBuffer(stringIndex);
                        WriteStringToBuffer("</v></c>");
                    }
                    break;
                }
            }
        }

        private void BeginSheetTables()
        {
            _activeTables = null;
            ExcelTable[] tables = _activeSheetOptions?.Tables ?? [];
            if (tables.Length == 0)
            {
                return;
            }

            var states = new List<TableWriteState>(tables.Length);
            var ids = new List<int>(tables.Length);
            foreach (ExcelTable table in tables)
            {
                var state = new TableWriteState(table, _nextTableId++);
                _tableNames.Add(table.DisplayName);
                states.Add(state);
                ids.Add(state.Id);
            }
            _activeTables = states;
            _sheetTableIds[sheetCnt] = ids;
        }

        private void CaptureTableRow(int absoluteRow, int startingColumn, int columnCount)
        {
            if (_activeTables is not { Count: > 0 })
            {
                return;
            }
            try
            {
                foreach (TableWriteState state in _activeTables)
                {
                    state.CaptureRow(absoluteRow, startingColumn, columnCount, column => _dataColReader.GetValue(column));
                }
            }
            catch
            {
                MarkAborted();
                throw;
            }
        }

        private void FinalizeActiveTables()
        {
            if (_activeTables is not { Count: > 0 })
            {
                return;
            }
            foreach (TableWriteState state in _activeTables)
            {
                string[] names = state.ResolveColumnNames();
                var totals = state.ResolveTotalsChoices();
                _tablesXml[state.Id] = TableRules.BuildTableXml(state.Table, state.Id, names, totals);
                _tableInfoByName[state.Table.DisplayName] = (state.Id, names);
            }
            ResolveSheetSlicers();
        }

        private string BuildTablePartsXml()
        {
            if (!_sheetTableIds.TryGetValue(sheetCnt, out var ids) || ids.Count == 0)
            {
                return string.Empty;
            }
            var builder = new StringBuilder();
            builder.Append("<tableParts count=\"").Append(ids.Count).Append("\">");
            for (int i = 0; i < ids.Count; i++)
            {
                builder.Append("<tablePart r:id=\"rId").Append(i + 1).Append("\"/>");
            }
            builder.Append("</tableParts>");
            return builder.ToString();
        }

        private void BeginSheetImages()
        {
            Image[] images = _activeSheetOptions?.Images ?? [];
            if (images.Length == 0)
            {
                return;
            }
            _sheetImages[sheetCnt] = new List<Image>(images);
            var names = new List<string>(images.Length);
            foreach (Image image in images)
            {
                names.Add(_mediaParts.Name(image));
            }
            _sheetImageMedia[sheetCnt] = names;
        }

        private void BeginSheetCharts()
        {
            Chart[] charts = _activeSheetOptions?.Charts ?? [];
            if (charts.Length == 0)
            {
                return;
            }
            _sheetCharts[sheetCnt] = new List<Chart>(charts);
        }

        private void BeginSheetShapes()
        {
            Shape[] shapes = _activeSheetOptions?.Shapes ?? [];
            if (shapes.Length == 0)
            {
                return;
            }
            _sheetShapes[sheetCnt] = new List<Shape>(shapes);
        }

        private void BeginSheetSlicers()
        {
            Slicer[] slicers = _activeSheetOptions?.Slicers ?? [];
            if (slicers.Length == 0)
            {
                return;
            }
            List<Slicer> resolved = SlicerParts.Normalize(
                slicers, _activeSheetOptions!.Tables, _slicerNames, _slicerCacheNamesSet, _slicerTargets);
            var list = new List<(Slicer, int)>(resolved.Count);
            foreach (Slicer slicer in resolved)
            {
                int partNo = _nextSlicerPart++;
                list.Add((slicer, partNo));
                _slicerCacheNames.Add(slicer.CacheName);
                _slicerCachePartNos.Add(partNo);
            }
            _sheetSlicers[sheetCnt] = list;
        }

        private void ResolveSheetSlicers()
        {
            if (!_sheetSlicers.TryGetValue(sheetCnt, out List<(Slicer Slicer, int PartNo)>? sheetSlicers))
            {
                ResolvePivotSlicersAndTimelines();
                return;
            }
            foreach ((Slicer slicer, int partNo) in sheetSlicers)
            {
                if (!_tableInfoByName.TryGetValue(slicer.Table, out var info))
                    throw new ArgumentException($"slicer table '{slicer.Table}' is not a table written to this sheet");
                int columnId = Array.FindIndex(info.Names,
                    name => string.Equals(name, slicer.Column, StringComparison.OrdinalIgnoreCase)) + 1;
                if (columnId == 0)
                    throw new ArgumentException($"slicer column '{slicer.Column}' is not a column of table '{slicer.Table}'");
                _slicerPartFiles.Add(
                    ($"xl/slicers/slicer{partNo}.xml", SlicerParts.BuildPartXml(slicer),
                        "application/vnd.ms-excel.slicer+xml"));
                _slicerPartFiles.Add(
                    ($"xl/slicerCaches/slicerCache{partNo}.xml", SlicerParts.BuildCacheXml(slicer, info.Id, columnId),
                        "application/vnd.ms-excel.slicerCache+xml"));
            }
            ResolvePivotSlicersAndTimelines();
        }

        private int PivotTargetTabId(PivotRender render)
        {
            int index = _sheetList.FindIndex(sheet =>
                string.Equals(sheet.name, render.Plan.TargetSheet, StringComparison.OrdinalIgnoreCase));
            return index >= 0 ? index + 1 : 1;
        }

        private void ResolvePivotSlicersAndTimelines()
        {
            bool hasSlicers = _pendingPivotSlicers is { Count: > 0 };
            bool hasTimelines = _pendingTimelines is { Count: > 0 };
            if (!hasSlicers && !hasTimelines)
                return;
            List<PivotRender> placed = _sheetPivots.TryGetValue(sheetCnt, out List<PivotRender>? renders)
                ? renders
                : [];
            PivotRender RenderFor(string pivotName)
                => placed.FirstOrDefault(render =>
                    string.Equals(render.Plan.Name, pivotName, StringComparison.OrdinalIgnoreCase))
                    ?? throw new ArgumentException($"pivot slicer pivot '{pivotName}' is not placed on this sheet");
            int FieldIndexOf(PivotRender render, string field, string pivotName)
            {
                int index = render.ColumnNames.FindIndex(name =>
                    string.Equals(name, field, StringComparison.OrdinalIgnoreCase));
                if (index < 0)
                    throw new ArgumentException($"pivot field '{field}' is not a column of pivot '{pivotName}'");
                return index;
            }

            if (hasSlicers)
            {
                var resolved = new List<(PivotSlicer, int)>();
                foreach (PivotSlicer slicer in _pendingPivotSlicers!)
                {
                    PivotRender render = RenderFor(slicer.Pivot);
                    int fieldIndex = FieldIndexOf(render, slicer.Field, slicer.Pivot);
                    int partNo = _nextSlicerPart++;
                    uint cacheId = SlicerParts.PivotCacheUid(render.Plan.Name);
                    _pivotSlicerCacheIds[render.CacheId] = cacheId;
                    int itemCount = render.SharedItems.TryGetValue(fieldIndex, out List<object>? items)
                        ? items.Count
                        : 0;
                    _slicerPartFiles.Add(
                        ($"xl/slicers/slicer{partNo}.xml", SlicerParts.BuildPivotSlicerPartXml(slicer),
                            "application/vnd.ms-excel.slicer+xml"));
                    _slicerPartFiles.Add(
                        ($"xl/slicerCaches/slicerCache{partNo}.xml",
                            SlicerParts.BuildPivotSlicerCacheXml(slicer, render.Plan.Name, PivotTargetTabId(render), cacheId, itemCount),
                            "application/vnd.ms-excel.slicerCache+xml"));
                    _slicerCacheNames.Add(slicer.CacheName);
                    _slicerCachePartNos.Add(partNo);
                    resolved.Add((slicer, partNo));
                }
                _sheetPivotSlicers[sheetCnt] = resolved;
            }

            if (hasTimelines)
            {
                var resolved = new List<(Timeline, int)>();
                foreach (Timeline timeline in _pendingTimelines!)
                {
                    PivotRender render = RenderFor(timeline.Pivot);
                    int fieldIndex = FieldIndexOf(render, timeline.Field, timeline.Pivot);
                    (DateOnly start, DateOnly end) = SlicerParts.TimelineBounds(
                        render, fieldIndex, render.Plan.Name, timeline.Field);
                    int partNo = _nextTimelinePart++;
                    uint cacheId = SlicerParts.PivotCacheUid(render.Plan.Name);
                    _pivotSlicerCacheIds[render.CacheId] = cacheId;
                    _slicerPartFiles.Add(
                        ($"xl/timelines/timeline{partNo}.xml", SlicerParts.BuildTimelinePartXml(timeline, start),
                            "application/vnd.ms-excel.timeline+xml"));
                    _slicerPartFiles.Add(
                        ($"xl/timelineCaches/timelineCache{partNo}.xml",
                            SlicerParts.BuildTimelineCacheXml(timeline, render.Plan.Name, PivotTargetTabId(render), cacheId, start, end),
                            "application/vnd.ms-excel.timelineCache+xml"));
                    _timelineCacheNames.Add(timeline.CacheName);
                    _timelineCachePartNos.Add(partNo);
                    resolved.Add((timeline, partNo));
                }
                _sheetTimelines[sheetCnt] = resolved;
            }
        }

        private void BeginSheetComments()
        {
            SheetComment[] comments = _activeSheetOptions?.Comments ?? [];
            if (comments.Length == 0)
            {
                return;
            }
            _sheetComments[sheetCnt] = new List<SheetComment>(comments);
        }

        private void BeginSheetThreadedComments()
        {
            SheetThreadedComment[] threaded = _activeSheetOptions?.ThreadedComments ?? [];
            if (threaded.Length == 0)
            {
                return;
            }
            _sheetThreadedComments[sheetCnt] = new List<SheetThreadedComment>(threaded);
        }

        private int ExternalHyperlinkCount(int sheetIndex)
        {
            return _sheetHyperlinks.TryGetValue(sheetIndex, out var links)
                ? links.Count(entry => !entry.Link.IsInternal)
                : 0;
        }

        private string BuildDrawingElementXml()
        {
            if (!HasSheetDrawing(sheetCnt))
            {
                return string.Empty;
            }
            int tableCount = _sheetTableIds.TryGetValue(sheetCnt, out List<int>? tableIds) ? tableIds.Count : 0;
            int pivotCount = _sheetPivots.TryGetValue(sheetCnt, out var drawingPivots) ? drawingPivots.Count : 0;
            int relationId = tableCount + ExternalHyperlinkCount(sheetCnt) + pivotCount + 1;
            return $"<drawing r:id=\"rId{relationId.ToString(CultureInfo.InvariantCulture)}\"/>";
        }

        private int SlicerRelIdBase(int sheetIndex)
        {
            int tableCount = _sheetTableIds.TryGetValue(sheetIndex, out var tableIds) ? tableIds.Count : 0;
            int pivotCount = _sheetPivots.TryGetValue(sheetIndex, out var sheetPivots) ? sheetPivots.Count : 0;
            return tableCount + ExternalHyperlinkCount(sheetIndex) + pivotCount
                + (HasSheetDrawing(sheetIndex) ? 1 : 0);
        }

        private string BuildSheetExtLstXml()
        {
            var exts = new List<string>();
            if (_activeSheetOptions is { Sparklines.Length: > 0 } options)
            {
                string sheetName = _sheetList[sheetCnt].name;
                string ext = SparklineParts.BuildXlsxExt(options.Sparklines, sheetName);
                if (ext.Length > 0)
                    exts.Add(ext);
            }
            int tableSlicerCount = _sheetSlicers.TryGetValue(sheetCnt, out var sheetSlicers) ? sheetSlicers.Count : 0;
            int pivotSlicerCount = _sheetPivotSlicers.TryGetValue(sheetCnt, out var sheetPivotSlicers) ? sheetPivotSlicers.Count : 0;
            if (tableSlicerCount + pivotSlicerCount > 0)
            {
                int baseId = SlicerRelIdBase(sheetCnt);
                var items = new StringBuilder();
                for (int i = 0; i < tableSlicerCount + pivotSlicerCount; i++)
                    items.Append($"<x14:slicer r:id=\"rId{baseId + i + 1}\"/>");
                exts.Add("<ext uri=\"{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}\""
                    + " xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\""
                    + " xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\">"
                    + $"<x14:slicerList>{items}</x14:slicerList></ext>");
            }
            if (_sheetTimelines.TryGetValue(sheetCnt, out var sheetTimelines) && sheetTimelines.Count > 0)
            {
                int baseId = SlicerRelIdBase(sheetCnt) + tableSlicerCount + pivotSlicerCount;
                var items = new StringBuilder();
                for (int i = 0; i < sheetTimelines.Count; i++)
                    items.Append($"<x15:timelineRef r:id=\"rId{baseId + i + 1}\"/>");
                exts.Add("<ext uri=\"{7E03D99C-DC04-49d9-9315-930204A7B6E9}\""
                    + " xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\">"
                    + $"<x15:timelineRefs>{items}</x15:timelineRefs></ext>");
            }
            return exts.Count == 0 ? string.Empty : $"<extLst>{string.Concat(exts)}</extLst>";
        }

        private string BuildLegacyDrawingElementXml()
        {
            bool hasComments = _sheetComments.TryGetValue(sheetCnt, out List<SheetComment>? comments) && comments.Count > 0;
            bool hasThreaded = _sheetThreadedComments.TryGetValue(sheetCnt, out List<SheetThreadedComment>? threaded) && threaded.Count > 0;
            if (!hasComments && !hasThreaded)
            {
                return string.Empty;
            }
            int tableCount = _sheetTableIds.TryGetValue(sheetCnt, out List<int>? tableIds) ? tableIds.Count : 0;
            bool hasDrawing = HasSheetDrawing(sheetCnt);
            int pivotCount = _sheetPivots.TryGetValue(sheetCnt, out var legacyPivots) ? legacyPivots.Count : 0;
            int slicerCount = _sheetSlicers.TryGetValue(sheetCnt, out var legacySlicers) ? legacySlicers.Count : 0;
            int pivotSlicerCount = _sheetPivotSlicers.TryGetValue(sheetCnt, out var legacyPivotSlicers) ? legacyPivotSlicers.Count : 0;
            int timelineCount = _sheetTimelines.TryGetValue(sheetCnt, out var legacyTimelines) ? legacyTimelines.Count : 0;
            int relationId = tableCount + ExternalHyperlinkCount(sheetCnt) + pivotCount
                + (hasDrawing ? 1 : 0) + slicerCount + pivotSlicerCount + timelineCount + 2;
            return $"<legacyDrawing r:id=\"rId{relationId.ToString(CultureInfo.InvariantCulture)}\"/>";
        }
        private int WriteSheet(StreamWriter sheetWritter, int startingRow, int startingColumn, bool doAutofilter = false)
        {
            if (_activeSheetOptions?.PrintSettings is { } printSettings && sheetCnt >= 0 && sheetCnt < _sheetList.Count)
            {
                _sheetPrintSettings[sheetCnt] = printSettings;
            }
            _currentStartingColumn = startingColumn;
            if (doAutofilter)
            {
                _autofilterIsOn = true;
            }
            int rowNum = 0;

            int ColumnCount = _dataColReader.FieldCount;
            _colWidthsArray = new double[ColumnCount];
            Array.Fill<double>(_colWidthsArray, -1.0);

            typesArray = new int[ColumnCount];
            _newTypes = new TypeCode[ColumnCount];
            BeginSheetTables();
            BeginSheetPivots();
            BeginSheetImages();
            BeginSheetCharts();
            BeginSheetShapes();
            BeginSheetSlicers();
            BeginSheetComments();
            BeginSheetThreadedComments();

            if (_inMemoryMode)
            {
                sheetWritter.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                sheetWritter.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
                sheetWritter.Write(BuildSheetPrXml());

                if (TryToSpecifyWidthForMemoryMode && _dataColReader._dataReader != null)
                {
                    var rdr = _dataColReader._dataReader;
                    Font? headerFont = _headerStyle is null ? null : StyleResolver.ResolveFont(_headerStyle);
                    for (int l = 1; l <= ColumnCount; l++)
                    {
                        double tempWidth = TextWidths.MeasureColumnWidth(
                            rdr.GetName(l - 1), bold: true,
                            italic: headerFont?.Italic == true,
                            sizePoints: headerFont?.Size ?? 11.0,
                            extraPixels: doAutofilter ? 16 : 0,
                            fontFamily: headerFont?.Name);
                        if (tempWidth > _MAX_WIDTH)
                        {
                            tempWidth = _MAX_WIDTH;
                        }
                        if (_colWidthsArray[l - 1] < tempWidth)
                        {
                            _colWidthsArray[l - 1] = tempWidth;
                        }
                    }

                    int nr = 0;
                    _dataColReader.top100 = new List<object[]>();
                    bool areNextRows = true;
                    while (nr < 100)
                    {
                        areNextRows = rdr.Read();
                        if (!areNextRows)
                        {
                            break;
                        }

                        object[] arr = new object[rdr.FieldCount];
                        rdr.GetValues(arr);

                        for (int i = 0; i < arr.Length; i++)
                        {
                            if (arr[i] is Memory<byte> mem)
                            {
                                Memory<byte> m = new byte[mem.Length];
                                mem.CopyTo(m);
                                arr[i] = m;
                            }
                        }

                        _dataColReader.top100.Add(arr);
                        nr++;
                        SetColsLength(ColumnCount, arr);
                    }
                    areNextRows = rdr.Read();
                    _dataColReader.AreNextRows = areNextRows;
                }
                else if (TryToSpecifyWidthForMemoryMode && _dataColReader._dataTable != null)
                {
                    _dataColReader.GetWidthFromDataTable(_colWidthsArray, _MAX_WIDTH, doAutofilter);
                }

                // Write dimension first (required before sheetViews per schema)
                if (TryToSpecifyWidthForMemoryMode && _dataColReader._dataTable != null)
                {
                    int totalRows = _dataColReader._dataTableRowsCount + (_areHeaders ? 1 : 0);
                    int lastRow = startingRow + Math.Max(totalRows, 1);
                    int lastColumn = startingColumn + Math.Max(ColumnCount - 1, 0);
                    sheetWritter.Write($"<dimension ref=\"{_letters[startingColumn]}{startingRow + 1}:{_letters[lastColumn]}{lastRow}\"/>");
                }

                if (doAutofilter || (_activeSheetOptions?.HasSheetViewSettings ?? false) || HasOutline)
                {
                    sheetWritter.Write(BuildSheetViewsXml(doAutofilter));
                }

                WriteColsXml(sheetWritter, ColumnCount, startingColumn, inMemoryMode: true);
                sheetWritter.Write("<sheetData>");
                _colWidthsArray = null;
            }
            else
            {
                int extraColumns = 0;
                if (_activeSheetOptions is not null)
                {
                    extraColumns += _activeSheetOptions.HiddenColumns.Count + _activeSheetOptions.ColumnWidths.Count;
                    if (_activeSheetOptions.ColumnOutline is not null)
                        extraColumns += _activeSheetOptions.ColumnOutline.Indices().Count();
                }
                for (int i = 0; i < 600 + ColumnCount * 100 + extraColumns * 160; i++)
                {
                    sheetWritter.Write(" ");
                }
                sheetWritter.WriteLine();
            }

            while (_dataColReader.Read())
            {
                if (rowNum == 0 || this._areHeaders && rowNum <= CurrentHeaderRows)
                {
                    if (rowNum < CurrentHeaderRows && this._areHeaders)
                    {
                        for (int i = 0; i < ColumnCount; i++)
                        {
                            typesArray[i] = 0;
                            _newTypes[i] = TypeCode.String;
                        }
                    }
                    else
                    {
                        ExcelWriter.SetTypes(_dataColReader, typesArray, _newTypes, ColumnCount);
                    }
                }

                int absoluteRow = startingRow + rowNum;
                CaptureTableRow(absoluteRow, startingColumn, ColumnCount);
                FeedPivotRow(absoluteRow, startingColumn, ColumnCount);
                string rowAttributes = BuildRowAttributes(absoluteRow);
                if (startingRow != 0 || rowAttributes.Length > 0)
                {
                    WriteStringToBuffer("<row r=\"");
                    WriteInt32ToBuffer(rowNum + 1 + startingRow);
                    WriteStringToBuffer("\"");
                    if (rowAttributes.Length > 0)
                        WriteStringToBuffer(rowAttributes);
                    WriteStringToBuffer(">");
                }
                else
                {
                    WriteStringToBuffer("<row>");
                }

                Dictionary<int, CellStyle>? rowStyles = GetRowStyles(rowNum, startingRow, startingColumn, ColumnCount);
                WriteRow(ColumnCount, rowNum + 1 + startingRow, rowStyles, boldedStyle: _areHeaders && rowNum < CurrentHeaderRows);

                rowNum++;
                WriteStringToBuffer("</row>");
                if (_currentBufferOffset >= BUFFER_SIZE_HALF)
                {
                    sheetWritter.Write(_buffer, 0, _currentBufferOffset);
                    _currentBufferOffset = 0;
                }
                if (rowNum % 10000 == 0)
                {
                    DoOn10k(rowNum);
                }
            }
            if (_currentBufferOffset > 0)
            {
                sheetWritter.Write(_buffer, 0, _currentBufferOffset);
                _currentBufferOffset = 0;
            }

            rowNum = PlacePivots(rowNum, startingRow, startingColumn, () =>
            {
                sheetWritter.Write(_buffer, 0, _currentBufferOffset);
                _currentBufferOffset = 0;
            });
            if (_currentBufferOffset > 0)
            {
                sheetWritter.Write(_buffer, 0, _currentBufferOffset);
                _currentBufferOffset = 0;
            }

            if (_activeSheetOptions?.RowOutline is { } rowOutline)
            {
                foreach (int absoluteRow in rowOutline.IndicesFrom(startingRow + rowNum))
                {
                    string attributes = BuildRowAttributes(absoluteRow);
                    sheetWritter.Write("<row r=\"");
                    sheetWritter.Write(absoluteRow + 1);
                    sheetWritter.Write("\"");
                    sheetWritter.Write(attributes);
                    sheetWritter.Write("/>");
                }
            }
            sheetWritter.Write("</sheetData>");
            if (_activeSheetOptions?.SheetProtection is { } sheetProtection)
            {
                sheetWritter.Write(sheetProtection.ToXml());
            }
            if (doAutofilter)
            {
                int filterFirstRow = startingRow + (_areHeaders ? CurrentHeaderRows : 1);
                int filterLastRow = rowNum + startingRow;
                int filterLastColumn = ColumnCount - 1 + startingColumn;
                if (!TableRules.IsTableRange(_activeTables, startingColumn, filterFirstRow - 1, filterLastColumn, filterLastRow - 1))
                {
                    (string name, string pathInArchive, string pathOnDisc, bool isHidden, string nameInArchive, int sheetId, string _) = this._sheetList[^1];
                    this._sheetList[^1] = (name, pathInArchive, pathOnDisc, isHidden, nameInArchive, sheetId, $"{PrintSettingsWriter.QuoteSheetName(name)}!${_letters[startingColumn]}${filterFirstRow}:${_letters[filterLastColumn]}${filterLastRow}");

                    sheetWritter.Write($"<autoFilter ref=\"{_letters[startingColumn]}{filterFirstRow}:{_letters[filterLastColumn]}{filterLastRow}\"/>");
                }
            }
            sheetWritter.Write(BuildMergeCellsXml());
            if (_activeSheetOptions is not null)
            {
                sheetWritter.Write(ConditionalFormattingXml.BuildSheetXml(
                    _activeSheetOptions.ConditionalFormats,
                    ClaimConditionalFormatPriority,
                    RegisterDxfStyle));
                sheetWritter.Write(DataValidationXml.BuildDataValidationsXml(_activeSheetOptions.DataValidations));
            }
            sheetWritter.Write(BuildHyperlinksXml());
            try
            {
                FinalizeActiveTables();
            }
            catch
            {
                MarkAborted();
                throw;
            }
            sheetWritter.Write(PrintSettingsWriter.BuildXlsxSheetTailXml(_activeSheetOptions?.PrintSettings));
            sheetWritter.Write(BuildDrawingElementXml());
            sheetWritter.Write(BuildLegacyDrawingElementXml());
            sheetWritter.Write(BuildTablePartsXml());
            sheetWritter.Write(BuildSheetExtLstXml());
            sheetWritter.Write("</worksheet>");
            _activeTables = null;

            //System.NotSupportedException: 'This stream from ZipArchiveEntry does not support seeking.'
            if (!_inMemoryMode)
            {
                sheetWritter.Flush();
                sheetWritter.BaseStream.Position = 0;
                sheetWritter.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                sheetWritter.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
                sheetWritter.Write(BuildSheetPrXml());
                int dimensionLastRow = Math.Max(startingRow + 1, startingRow + rowNum);
                int dimensionLastColumn = startingColumn + Math.Max(ColumnCount - 1, 0);
                sheetWritter.Write($"<dimension ref=\"{_letters[startingColumn]}{startingRow + 1}:{_letters[dimensionLastColumn]}{dimensionLastRow}\"/>");
                sheetWritter.Write(BuildSheetViewsXml(doAutofilter));
                WriteColsXml(sheetWritter, ColumnCount, startingColumn, inMemoryMode: false);
                sheetWritter.Write("<sheetData>");
            }

            return rowNum;


        }
        public override void WriteSheet(string[] oneColumn)
        {
            sheetCnt++;
            SetStyles(headerStyle: null, styles: null);
            string[,] dane = new string[oneColumn.Length, 1];

            for (int i = 0; i < oneColumn.Length; i++)
            {
                dane[i, 0] = oneColumn[i];
            }

            _dataColReader = new DataColReader(dane);
            if (_inMemoryMode)
            {
                var e1 = _excelArchiveFile.CreateEntry(_sheetList[sheetCnt].pathInArchive);
                using StreamWriter writter = new FormattingStreamWriter(e1.Open(), Encoding.UTF8, bufferSize: _bufferSize, CultureInfo.InvariantCulture.NumberFormat);
                WriteSheet(writter, 0, 0);
            }
            else
            {
                using StreamWriter writter = new FormattingStreamWriter(_sheetList[sheetCnt].pathOnDisc, false, Encoding.UTF8, bufferSize: _bufferSize, CultureInfo.InvariantCulture.NumberFormat);
                WriteSheet(writter, 0, 0);
            }
        }
        /// <summary>Writes the opening of a cell tag, with the optional style attribute.</summary>
        private void WriteCellStart(bool hasGap, int column, int rowNumber, int styleXf)
        {
            if (hasGap || _currentStartingColumn != 0)
            {
                WriteStringToBuffer("<c r=\"");
                WriteStringToBuffer(_letters[column + _currentStartingColumn]);
                WriteInt32ToBuffer(rowNumber);
                WriteStringToBuffer("\"");
            }
            else
            {
                WriteStringToBuffer("<c");
            }
            if (styleXf >= 0)
            {
                WriteStringToBuffer(" s=\"");
                WriteInt32ToBuffer(styleXf);
                WriteStringToBuffer("\"");
            }
        }

        private void WriteBlankCell(int column, int rowNumber, int styleXf)
        {
            WriteCellStart(hasGap: true, column, rowNumber, styleXf);
            WriteStringToBuffer("/>");
        }

        private void FlushPendingBlankCells(ref int pendingNullStart, ref int lastWrittenColumn, int currentColumn, int rowNumber)
        {
            if (pendingNullStart == -1)
            {
                return;
            }
            for (int blankColumn = pendingNullStart; blankColumn < currentColumn; blankColumn++)
            {
                WriteBlankCell(blankColumn, rowNumber, -1);
            }
            lastWrittenColumn = currentColumn - 1;
            pendingNullStart = -1;
        }

        /// <summary>
        /// Writes a value of an untyped column with the type it actually has. Returns false for values
        /// that are written as text (the caller handles those).
        /// </summary>
        private bool TryWriteObjectValueCell(object value, bool hasGap, int column, int rowNumber, CellStyle? cellStyle)
        {
            switch (value)
            {
                case bool bVal:
                    WriteCellStart(hasGap, column, rowNumber, cellStyle is not null ? RegisterStyle(cellStyle) : -1);
                    WriteStringToBuffer(" t=\"b\"><v>");
                    _buffer[_currentBufferOffset++] = bVal ? '1' : '0';
                    WriteStringToBuffer("</v></c>");
                    return true;
                case DateTime dtVal:
                    WriteCellStart(hasGap, column, rowNumber, cellStyle is not null ? RegisterStyle(cellStyle, NumFmtIdDateTime) : XfStyleDateTime);
                    WriteStringToBuffer("><v>");
                    WriteDoubleToBuffer(dtVal.ToOADate());
                    WriteStringToBuffer("</v></c>");
                    if (!_inMemoryMode)
                    {
                        _colWidthsArray[column] = _dateTimeWidth;
                    }
                    return true;
                case int or long or short or byte or sbyte or ushort or uint or ulong:
                    WriteCellStart(hasGap, column, rowNumber, cellStyle is not null ? RegisterStyle(cellStyle) : -1);
                    WriteStringToBuffer("><v>");
                    WriteInt64ToBuffer(Convert.ToInt64(value, CultureInfo.InvariantCulture));
                    WriteStringToBuffer("</v></c>");
                    return true;
                case float or double or decimal:
                    double doubleValue = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                    WriteCellStart(hasGap, column, rowNumber, cellStyle is not null ? RegisterStyle(cellStyle) : -1);
                    if (!double.IsFinite(doubleValue))
                    {
                        ThrowIfNonFinite(doubleValue);
                        WriteStringToBuffer(" t=\"e\"><v>" + NonFiniteErrorLiteral(doubleValue) + "</v></c>");
                        return true;
                    }

                    WriteStringToBuffer("><v>");
                    WriteDoubleToBuffer(doubleValue);
                    WriteStringToBuffer("</v></c>");
                    return true;
                default:
                    return false;
            }
        }

        private void WriteRow(int columnCount, int rowNumber, Dictionary<int, CellStyle>? rowStyles, bool boldedStyle = false)
        {
            int lastWrittenColumn = -1;
            int pendingNullStart = -1;
            int effectiveColumnCount = columnCount;
            if (_pivotOverlay is not null)
            {
                int maxOverlayColumn = -1;
                foreach (var (overlayRow, overlayColumn) in _pivotOverlay.Keys)
                {
                    if (overlayRow == rowNumber - 1 && overlayColumn > maxOverlayColumn)
                        maxOverlayColumn = overlayColumn;
                }
                if (maxOverlayColumn >= 0)
                {
                    effectiveColumnCount = Math.Max(columnCount,
                        maxOverlayColumn - _currentStartingColumn + 1);
                }
            }
            for (int column = 0; column < effectiveColumnCount; column++)
            {
                bool inData = column < columnCount;
                int absoluteColumn = _currentStartingColumn + column;
                object? pivotOverlayValue = null;
                bool hasPivotOverlay = _pivotOverlay is not null
                    && _pivotOverlay.TryGetValue((rowNumber - 1, absoluteColumn), out pivotOverlayValue);
                CellStyle? cellStyle = null;
                rowStyles?.TryGetValue(column, out cellStyle);

                // Typed primitive columns cannot hold wrapper values (Formula,
                // StyledCell, ...): skip the boxing GetValue for them and go
                // straight to the typed getters below.
                bool plainTyped = inData && _newTypes[column] is not (TypeCode.Object or TypeCode.String)
                    && typesArray[column] != 5;
                object rawVal;
                bool cellIsNull;
                if (!inData)
                {
                    rawVal = hasPivotOverlay ? pivotOverlayValue! : null!;
                    cellIsNull = rawVal is null or DBNull;
                }
                else if (plainTyped)
                {
                    cellIsNull = _dataColReader.IsDBNull(column);
                    rawVal = DBNull.Value;
                }
                else
                {
                    rawVal = _dataColReader.GetValue(column);
                    cellIsNull = rawVal is null or DBNull;
                }
                if (hasPivotOverlay && inData)
                {
                    if (!cellIsNull)
                    {
                        throw new ArgumentException(
                            $"pivot output would overwrite the sheet cell {_letters[absoluteColumn]}{rowNumber}");
                    }
                    rawVal = pivotOverlayValue!;
                    cellIsNull = pivotOverlayValue is null;
                    plainTyped = false;
                }
                if (rawVal is StyledCell styledCell)
                {
                    CellStyle overlay = styledCell.Style;
                    if (boldedStyle)
                    {
                        CellStyle headerBase = cellStyle is null
                            ? new CellStyle { Bold = true }
                            : CellStyle.Merge(new CellStyle { Bold = true }, cellStyle);
                        cellStyle = CellStyle.Merge(headerBase, overlay);
                    }
                    else
                    {
                        cellStyle = cellStyle is null ? overlay : CellStyle.Merge(cellStyle, overlay);
                    }
                    rawVal = styledCell.Value;
                    cellIsNull = rawVal is null or DBNull;
                }
                if (cellIsNull)
                {
                    if (cellStyle is not null)
                    {
                        FlushPendingBlankCells(ref pendingNullStart, ref lastWrittenColumn, column, rowNumber);
                        WriteBlankCell(column, rowNumber, RegisterStyle(cellStyle));
                        lastWrittenColumn = column;
                    }
                    else if (pendingNullStart == -1)
                    {
                        pendingNullStart = column;
                    }
                    continue;
                }

                if (pendingNullStart != -1)
                {
                    FlushPendingBlankCells(ref pendingNullStart, ref lastWrittenColumn, column, rowNumber);
                }

                bool hasGap = column > lastWrittenColumn + 1;

                if (rawVal is FormattedCell fc)
                {
                    object innerVal = fc.Value;
                    int fmtXfIndex = cellStyle is not null
                        ? RegisterStyle(CellStyle.Merge(cellStyle, new CellStyle { NumberFormat = fc.Format }))
                        : RegisterFormat(fc.Format);
                    if (innerVal is Formula innerFormula)
                        WriteFormulaCell(innerFormula, hasGap, column, rowNumber, fmtXfIndex);
                    else if (innerVal is DataTableFormula innerDataTable)
                        WriteDataTableFormulaCell(innerDataTable, hasGap, column, rowNumber, fmtXfIndex);
                    else if (innerVal is Hyperlink innerHyperlink)
                        WriteHyperlinkCell(innerHyperlink, hasGap, column, rowNumber, fmtXfIndex);
                    else if (innerVal is CellRichText innerRichText)
                        WriteRichTextCell(innerRichText, hasGap, column, rowNumber, fmtXfIndex);
                    else if (innerVal is string innerString && TryWriteCoercedFormattedString(innerString, fmtXfIndex, column, rowNumber, hasGap))
                    {
                        // Coerced to a formula, number or hyperlink; its format style is kept.
                    }
                    else
                        WriteFormattedCell(innerVal, fmtXfIndex, column, rowNumber, hasGap);
                    lastWrittenColumn = column;
                    continue;
                }

                if (rawVal is Hyperlink hyperlink)
                {
                    WriteHyperlinkCell(hyperlink, hasGap, column, rowNumber, HyperlinkStyleXf(cellStyle));
                    lastWrittenColumn = column;
                    continue;
                }

                if (rawVal is CellRichText richText)
                {
                    int richStyleXf = cellStyle is not null ? RegisterStyle(cellStyle) : (boldedStyle ? XfStyleBoldHeader : -1);
                    WriteRichTextCell(richText, hasGap, column, rowNumber, richStyleXf);
                    lastWrittenColumn = column;
                    continue;
                }

                if (rawVal is DataTableFormula dataTableFormula)
                {
                    int dtStyleXf = cellStyle is not null ? RegisterStyle(cellStyle) : (boldedStyle ? XfStyleBoldHeader : -1);
                    WriteDataTableFormulaCell(dataTableFormula, hasGap, column, rowNumber, dtStyleXf);
                    lastWrittenColumn = column;
                    continue;
                }

                if (rawVal is Formula formula)
                {
                    WriteFormulaCell(formula, hasGap, column, rowNumber, FormulaStyleXf(formula, cellStyle, boldedStyle));
                    lastWrittenColumn = column;
                    continue;
                }

                if (!inData)
                {
                    // Pivot overlay past the data columns: write the scalar directly.
                    WritePivotScalarCell(rawVal, hasGap, column, rowNumber);
                    lastWrittenColumn = column;
                    continue;
                }

                // Untyped (object) columns: numbers, dates and booleans keep their own type. Text stays text.
                if (_newTypes[column] == TypeCode.Object && typesArray[column] != 5 && rawVal is not string
                    && TryWriteObjectValueCell(rawVal, hasGap, column, rowNumber, cellStyle))
                {
                    lastWrittenColumn = column;
                    continue;
                }

                if (_newTypes[column] == TypeCode.String || _newTypes[column] == TypeCode.Object || typesArray[column] == 5) // string
                {
                    string? stringValue = null;
                    if (_newTypes[column] == TypeCode.String)
                    {
                        stringValue = _dataColReader.GetString(column);
                    }
                    else if (typesArray[column] == 5)
                    {
                        stringValue = Encoding.UTF8.GetString(((Memory<byte>)_dataColReader.GetValue(column)).Span);
                    }
                    else
                    {
                        stringValue = rawVal.ToString()!;
                    }

                    if (StringsToFormulas && stringValue.Length > 1 && stringValue[0] == '=')
                    {
                        int coercionStyleXf = cellStyle is not null ? RegisterStyle(cellStyle) : (boldedStyle ? XfStyleBoldHeader : -1);
                        WriteFormulaCell(new Formula(stringValue), hasGap, column, rowNumber, coercionStyleXf);
                        lastWrittenColumn = column;
                        continue;
                    }

                    if (StringsToNumbers && TryParsePlainDecimal(stringValue, out object parsedNumber))
                    {
                        int coercionStyleXf = cellStyle is not null ? RegisterStyle(cellStyle) : (boldedStyle ? XfStyleBoldHeader : -1);
                        WriteCellStart(hasGap, column, rowNumber, coercionStyleXf);
                        WriteStringToBuffer("><v>");
                        if (parsedNumber is long integral)
                            WriteInt64ToBuffer(integral);
                        else
                            WriteDoubleToBuffer((double)parsedNumber);
                        WriteStringToBuffer("</v></c>");
                        lastWrittenColumn = column;
                        continue;
                    }

                    if (StringsToUrls && IsCoercibleUrl(stringValue))
                    {
                        WriteHyperlinkCell(new Hyperlink(stringValue), hasGap, column, rowNumber, HyperlinkStyleXf(cellStyle));
                        lastWrittenColumn = column;
                        continue;
                    }

                    ValidateCellText(stringValue);

                    if (!_inMemoryMode)
                    {
                        Font? resolvedFont = cellStyle is null ? null : StyleResolver.ResolveFont(cellStyle);
                        bool bold = boldedStyle || resolvedFont?.Bold == true;
                        double width = TextWidths.MeasureColumnWidth(stringValue, bold,
                            italic: resolvedFont?.Italic == true,
                            sizePoints: resolvedFont?.Size ?? 11.0,
                            fontFamily: resolvedFont?.Name);
                        if (_colWidthsArray[column] < width)
                        {
                            _colWidthsArray[column] = width;
                        }
                    }

                    int styleXf = cellStyle is not null ? RegisterStyle(cellStyle) : (boldedStyle ? XfStyleBoldHeader : -1);

                    if (!_useScharedStrings)
                    {
                        WriteCellStart(hasGap, column, rowNumber, styleXf);
                        if (ShouldPreserveWhitespace(stringValue))
                        {
                            WriteStringToBuffer(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
                        }
                        else
                        {
                            WriteStringToBuffer(" t=\"inlineStr\"><is><t>");
                        }
                        WriteXmlEscapedToBuffer(stringValue);
                        WriteStringToBuffer("</t></is></c>");
                    }
                    else
                    {
                        int stringIndex = _sharedStrings.GetOrAddPlain(stringValue);
                        WriteCellStart(hasGap, column, rowNumber, styleXf);
                        WriteStringToBuffer(" t=\"s\"><v>");
                        WriteInt32ToBuffer(stringIndex);
                        WriteStringToBuffer("</v></c>");
                    }
                    lastWrittenColumn = column;
                }
                else if (typesArray[column] == 1)//number
                {
                    if (_newTypes[column] is TypeCode.Single or TypeCode.Double)
                    {
                        // GetDouble would InvalidCast a float column on some readers; use the typed getter.
                        double typedValue = _newTypes[column] == TypeCode.Single
                            ? _dataColReader.GetFloat(column)
                            : _dataColReader.GetDouble(column);
                        if (!double.IsFinite(typedValue))
                        {
                            ThrowIfNonFinite(typedValue);
                            WriteCellStart(hasGap, column, rowNumber, cellStyle is not null ? RegisterStyle(cellStyle) : -1);
                            WriteStringToBuffer(" t=\"e\"><v>" + NonFiniteErrorLiteral(typedValue) + "</v></c>");
                            lastWrittenColumn = column;
                            continue;
                        }
                    }

                    WriteCellStart(hasGap, column, rowNumber, cellStyle is not null ? RegisterStyle(cellStyle) : -1);
                    WriteStringToBuffer("><v>");

                    switch (_newTypes[column])
                    {
                        case TypeCode.Byte:
                            byte byteValue = _dataColReader.GetByte(column);
                            WriteByteToBuffer(byteValue);
                            break;
                        case TypeCode.SByte:
                            sbyte sbyteValue = _dataColReader.GetSByte(column);
                            WritesByteToBuffer(sbyteValue);
                            break;
                        case TypeCode.Int16:
                            Int16 int16Value = _dataColReader.GetInt16(column);
                            WriteInt16ToBuffer(int16Value);
                            break;
                        case TypeCode.Int32:
                            Int32 int32Value = _dataColReader.GetInt32(column);
                            WriteInt32ToBuffer(int32Value);
                            break;
                        case TypeCode.Int64:
                            Int64 int64Value = _dataColReader.GetInt64(column);
                            WriteInt64ToBuffer(int64Value);
                            break;
                        case TypeCode.Single:
                            float doubleValue = _dataColReader.GetFloat(column);
                            WriteFloatToBuffer(doubleValue);
                            break;
                        case TypeCode.Double:
                            double doubleVal = _dataColReader.GetDouble(column);
                            WriteDoubleToBuffer(doubleVal);
                            break;
                        case TypeCode.Decimal:
                            decimal decimalVal = _dataColReader.GetDecimal(column);
                            WriteDoubleToBuffer(decimal.ToDouble(decimalVal));
                            break;
                        default:
                            throw new Exception("number format Excel error");
                    }


                    WriteStringToBuffer("</v></c>");
                    lastWrittenColumn = column;
                }
                else if (typesArray[column] == 2) //date
                {
                    DateTime dtVal = _dataColReader.GetDateTime(column);
                    int styleXf = cellStyle is not null ? RegisterStyle(cellStyle, NumFmtIdDate) : XfStyleDate;
                    WriteCellStart(hasGap, column, rowNumber, styleXf);
                    WriteStringToBuffer("><v>");

                    WriteDoubleToBuffer(dtVal.ToOADate());
                    WriteStringToBuffer("</v></c>");
                    if (!_inMemoryMode)
                    {
                        _colWidthsArray[column] = _dateWidth;
                    }
                    lastWrittenColumn = column;
                }
                else if (typesArray[column] == 3) //datetime
                {
                    DateTime dtVal = _dataColReader.GetDateTime(column);
                    if (SuppressYear1000Dates && dtVal.Year == 1000)//1000-xx-xx
                    {
                        continue;
                    }
                    int styleXf = cellStyle is not null ? RegisterStyle(cellStyle, NumFmtIdDateTime) : XfStyleDateTime;
                    WriteCellStart(hasGap, column, rowNumber, styleXf);
                    WriteStringToBuffer("><v>");
                    WriteDoubleToBuffer(dtVal.ToOADate());
                    WriteStringToBuffer("</v></c>");
                    if (!_inMemoryMode)
                    {
                        _colWidthsArray[column] = _dateTimeWidth;
                    }
                    lastWrittenColumn = column;
                }
                else if (_newTypes[column] == TypeCode.Boolean)
                {
                    WriteCellStart(hasGap, column, rowNumber, cellStyle is not null ? RegisterStyle(cellStyle) : -1);
                    WriteStringToBuffer(" t=\"b\"><v>");
                    if (_dataColReader.GetBoolean(column))
                    {
                        _buffer[_currentBufferOffset++] = '1';
                    }
                    else
                    {
                        _buffer[_currentBufferOffset++] = '0';
                    }
                    WriteStringToBuffer("</v></c>");
                    lastWrittenColumn = column;
                }
            }
        }
        private int FormulaStyleXf(Formula formula, CellStyle? cellStyle, bool boldedStyle)
        {
            if (cellStyle is not null)
            {
                int numFmtOverride = formula.Value is DateTime dt
                    ? (dt.TimeOfDay == TimeSpan.Zero ? NumFmtIdDate : NumFmtIdDateTime)
                    : 0;
                return RegisterStyle(cellStyle, numFmtOverride);
            }

            if (formula.Value is DateTime dateValue)
                return dateValue.TimeOfDay == TimeSpan.Zero ? XfStyleDate : XfStyleDateTime;
            return boldedStyle ? XfStyleBoldHeader : -1;
        }

        private static bool IsErrorLiteral(string value) => value switch
        {
            "#DIV/0!" or "#N/A" or "#NAME?" or "#NULL!" or "#NUM!" or "#REF!" or "#VALUE!" or "#GETTING_DATA" => true,
            _ => false,
        };

        private void WriteFormulaCell(Formula formula, bool hasGap, int column, int rowNumber, int styleXf)
        {
            if (formula.ArrayRef is not null)
            {
                var bounds = A1Reference.ParseRangeBounds(formula.ArrayRef);
                if (bounds.FirstColumn != column + _currentStartingColumn || bounds.FirstRow != rowNumber - 1)
                {
                    throw new ArgumentException(
                        $"Array formula '{formula.ArrayRef}' must be placed in its top-left cell ({_letters[column + _currentStartingColumn]}{rowNumber}).");
                }
            }

            string? errorLiteral = null;
            if (formula.Value is double or float)
            {
                double dv = Convert.ToDouble(formula.Value, CultureInfo.InvariantCulture);
                if (!double.IsFinite(dv))
                {
                    ThrowIfNonFinite(dv);
                    errorLiteral = NonFiniteErrorLiteral(dv);
                }
            }

            WriteCellStart(hasGap, column, rowNumber, styleXf);
            string? typeAttribute = errorLiteral is not null
                ? " t=\"e\""
                : formula.Value switch
                {
                    bool => " t=\"b\"",
                    string text when IsErrorLiteral(text) => " t=\"e\"",
                    string => " t=\"str\"",
                    _ => null,
                };
            if (typeAttribute is not null)
                WriteStringToBuffer(typeAttribute);
            WriteStringToBuffer("><f");
            if (formula.ArrayRef is not null)
                WriteStringToBuffer(" t=\"array\" ref=\"" + formula.ArrayRef + "\"");
            WriteStringToBuffer(">");
            WriteXmlEscapedToBuffer(FormulaTextEncoder.Encode(formula.Text));
            WriteStringToBuffer("</f>");

            if (formula.Value is not null)
            {
                WriteStringToBuffer("<v>");
                if (errorLiteral is not null)
                {
                    WriteStringToBuffer(errorLiteral);
                    WriteStringToBuffer("</v>");
                }
                else switch (formula.Value)
                {
                    case bool boolValue:
                        _buffer[_currentBufferOffset++] = boolValue ? '1' : '0';
                        break;
                    case string stringValue:
                        ValidateCellText(stringValue);
                        WriteXmlEscapedToBuffer(stringValue);
                        break;
                    case DateTime dateValue:
                        WriteDoubleToBuffer(dateValue.ToOADate());
                        break;
                    case DateTimeOffset dateOffset:
                        WriteDoubleToBuffer(dateOffset.DateTime.ToOADate());
                        break;
                    case sbyte or byte or short or ushort or int or uint or long or ulong:
                        WriteInt64ToBuffer(Convert.ToInt64(formula.Value, CultureInfo.InvariantCulture));
                        break;
                    default:
                        WriteDoubleToBuffer(Convert.ToDouble(formula.Value, CultureInfo.InvariantCulture));
                        break;
                }
                WriteStringToBuffer("</v>");
            }

            WriteStringToBuffer("</c>");
        }

        private void WriteDataTableFormulaCell(DataTableFormula formula, bool hasGap, int column, int rowNumber, int styleXf)
        {
            WriteCellStart(hasGap, column, rowNumber, styleXf);
            WriteStringToBuffer("<f t=\"dataTable\" ref=\"" + formula.Ref + "\"");
            if (formula.Ca) WriteStringToBuffer(" ca=\"1\"");
            if (formula.Dt2D) WriteStringToBuffer(" dt2D=\"1\"");
            if (formula.Dtr) WriteStringToBuffer(" dtr=\"1\"");
            if (formula.R1 is not null) WriteStringToBuffer(" r1=\"" + formula.R1 + "\"");
            if (formula.R2 is not null) WriteStringToBuffer(" r2=\"" + formula.R2 + "\"");
            if (formula.Del1) WriteStringToBuffer(" del1=\"1\"");
            if (formula.Del2) WriteStringToBuffer(" del2=\"1\"");
            WriteStringToBuffer("/></c>");
        }

        private void WriteRichTextCell(CellRichText richText, bool hasGap, int column, int rowNumber, int styleXf)
        {
            string plainText = richText.ToString();
            ValidateCellText(plainText);
            if (!_inMemoryMode && _colWidthsArray is not null)
            {
                double width = TextWidths.MeasureColumnWidth(plainText, bold: false);
                if (_colWidthsArray[column] < width)
                {
                    _colWidthsArray[column] = width;
                }
            }

            string runsXml = richText.RunsXml();
            WriteCellStart(hasGap, column, rowNumber, styleXf);
            if (!_useScharedStrings)
            {
                WriteStringToBuffer(" t=\"inlineStr\"><is>");
                WriteStringToBuffer(runsXml);
                WriteStringToBuffer("</is></c>");
            }
            else
            {
                int stringIndex = _sharedStrings.GetOrAddRich(runsXml,
                    new SharedStringEntry { Text = plainText, RichRunsXml = runsXml });
                WriteStringToBuffer(" t=\"s\"><v>");
                WriteInt32ToBuffer(stringIndex);
                WriteStringToBuffer("</v></c>");
            }
        }

        private void WriteFormattedCell(object val, int xfIndex, int column, int rowNumber, bool hasGap)
        {
            bool writeReference = hasGap || _currentStartingColumn != 0;
            WriteStringToBuffer(writeReference ? "<c r=\"" : "<c ");
            if (writeReference)
            {
                WriteStringToBuffer(_letters[column + _currentStartingColumn]);
                WriteInt32ToBuffer(rowNumber);
                WriteStringToBuffer("\"");
            }
            if ((val is double || val is float) && !double.IsFinite(Convert.ToDouble(val, CultureInfo.InvariantCulture)))
            {
                double dv = Convert.ToDouble(val, CultureInfo.InvariantCulture);
                ThrowIfNonFinite(dv);
                WriteStringToBuffer(" t=\"e\" s=\"");
                WriteInt32ToBuffer(xfIndex);
                WriteStringToBuffer("\"><v>");
                WriteStringToBuffer(NonFiniteErrorLiteral(dv));
                WriteStringToBuffer("</v></c>");
            }
            else if (val is string strVal)
            {
                ValidateCellText(strVal);
                WriteStringToBuffer(" t=\"inlineStr\" s=\"");
                WriteInt32ToBuffer(xfIndex);
                WriteStringToBuffer("\"><is><t>");
                WriteXmlEscapedToBuffer(strVal);
                WriteStringToBuffer("</t></is></c>");
            }
            else if (val is bool bVal)
            {
                WriteStringToBuffer(" t=\"b\" s=\"");
                WriteInt32ToBuffer(xfIndex);
                WriteStringToBuffer("\"><v>");
                _buffer[_currentBufferOffset++] = bVal ? '1' : '0';
                WriteStringToBuffer("</v></c>");
            }
            else if (val is DateTime dtVal)
            {
                WriteStringToBuffer(" s=\"");
                WriteInt32ToBuffer(xfIndex);
                WriteStringToBuffer("\"><v>");
                WriteDoubleToBuffer(dtVal.ToOADate());
                WriteStringToBuffer("</v></c>");
            }
            else
            {
                WriteStringToBuffer(" s=\"");
                WriteInt32ToBuffer(xfIndex);
                WriteStringToBuffer("\"><v>");
                WriteDoubleToBuffer(Convert.ToDouble(val));
                WriteStringToBuffer("</v></c>");
            }
        }

        private void ValidateHyperlinkTargets()
        {
            if (_sheetHyperlinks.Count == 0)
                return;
            var sheetNames = new HashSet<string>(_sheetList.Select(sheet => sheet.name), StringComparer.OrdinalIgnoreCase);
            foreach (var links in _sheetHyperlinks.Values)
            {
                foreach (var (_, link) in links)
                {
                    if (!link.IsInternal)
                        continue;
                    string? sheetName = ParseInternalSheetName(link.Location!);
                    if (sheetName is not null && !sheetNames.Contains(sheetName))
                    {
                        throw new InvalidOperationException(
                            $"Hyperlink target '{link.Target}' refers to sheet '{sheetName}', which is not in the workbook.");
                    }
                }
            }
        }

        private static string? ParseInternalSheetName(string location)
        {
            if (location.StartsWith('\''))
            {
                var builder = new StringBuilder();
                for (int i = 1; i < location.Length; i++)
                {
                    if (location[i] == '\'')
                    {
                        if (i + 1 < location.Length && location[i + 1] == '\'')
                        {
                            builder.Append('\'');
                            i++;
                            continue;
                        }

                        return i + 1 < location.Length && location[i + 1] == '!' ? builder.ToString() : null;
                    }

                    builder.Append(location[i]);
                }

                return null;
            }

            int bang = location.IndexOf('!');
            return bang > 0 ? location[..bang] : null;
        }

        private void WriteSheetRels()
        {
            var sheetIndexes = new SortedSet<int>();
            foreach (int sheetIndex in _sheetHyperlinks.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetTableIds.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetImages.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetCharts.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetShapes.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetPivots.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetSlicers.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetPivotSlicers.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetTimelines.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetComments.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in _sheetThreadedComments.Keys)
                sheetIndexes.Add(sheetIndex);
            foreach (int sheetIndex in sheetIndexes)
            {
                List<int>? tableIds = _sheetTableIds.TryGetValue(sheetIndex, out var ids) ? ids : null;
                List<(string Reference, Hyperlink Link)>? external = null;
                if (_sheetHyperlinks.TryGetValue(sheetIndex, out var links))
                {
                    external = links.Where(entry => !entry.Link.IsInternal).ToList();
                }
                bool hasTables = tableIds is { Count: > 0 };
                bool hasLinks = external is { Count: > 0 };
                bool hasDrawing = HasSheetDrawing(sheetIndex);
                bool hasThreaded = _sheetThreadedComments.TryGetValue(sheetIndex, out List<SheetThreadedComment>? threadedComments)
                    && threadedComments.Count > 0;
                bool hasComments = (_sheetComments.TryGetValue(sheetIndex, out List<SheetComment>? sheetComments) && sheetComments.Count > 0)
                    || hasThreaded;
                bool hasPivots = _sheetPivots.TryGetValue(sheetIndex, out List<PivotRender>? sheetPivots) && sheetPivots.Count > 0;
                if (!hasTables && !hasLinks && !hasDrawing && !hasComments && !hasPivots)
                    continue;
                string archiveName = _sheetList[sheetIndex].nameInArchive;
                var entry = _excelArchiveFile.CreateEntry($"xl/worksheets/_rels/{archiveName}.xml.rels");
                using var writer = new FormattingStreamWriter(entry.Open(), CultureInfo.InvariantCulture.NumberFormat);
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                int relId = 0;
                if (hasTables)
                {
                    foreach (int tableId in tableIds!)
                    {
                        relId++;
                        writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table{tableId}.xml\"/>");
                    }
                }
                if (hasLinks)
                {
                    foreach (var (_, link) in external!)
                    {
                        relId++;
                        writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"{EscapeXmlAttribute(link.Target)}\" TargetMode=\"External\"/>");
                    }
                }
                if (hasPivots)
                {
                    foreach (PivotRender render in sheetPivots!)
                    {
                        relId++;
                        writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable\" Target=\"../pivotTables/pivotTable{render.PivotId}.xml\"/>");
                    }
                }
                if (hasDrawing)
                {
                    relId++;
                    writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing{sheetIndex + 1}.xml\"/>");
                }
                if (_sheetSlicers.TryGetValue(sheetIndex, out var sheetSlicersForRels))
                {
                    foreach ((Slicer _, int slicerPartNo) in sheetSlicersForRels)
                    {
                        relId++;
                        writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.microsoft.com/office/2007/relationships/slicer\" Target=\"../slicers/slicer{slicerPartNo}.xml\"/>");
                    }
                }
                if (_sheetPivotSlicers.TryGetValue(sheetIndex, out var sheetPivotSlicersForRels))
                {
                    foreach ((PivotSlicer _, int slicerPartNo) in sheetPivotSlicersForRels)
                    {
                        relId++;
                        writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.microsoft.com/office/2007/relationships/slicer\" Target=\"../slicers/slicer{slicerPartNo}.xml\"/>");
                    }
                }
                if (_sheetTimelines.TryGetValue(sheetIndex, out var sheetTimelinesForRels))
                {
                    foreach ((Timeline _, int timelinePartNo) in sheetTimelinesForRels)
                    {
                        relId++;
                        writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.microsoft.com/office/2011/relationships/timeline\" Target=\"../timelines/timeline{timelinePartNo}.xml\"/>");
                    }
                }
                if (hasComments)
                {
                    relId++;
                    writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment{sheetIndex + 1}.xml\"/>");
                    relId++;
                    writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing{sheetIndex + 1}.vml\"/>");
                }
                if (hasThreaded)
                {
                    relId++;
                    writer.Write($"<Relationship Id=\"rId{relId}\" Type=\"{ThreadedCommentParts.ThreadedRelationshipType}\" Target=\"../threadedComments/threadedComment{sheetIndex + 1}.xml\"/>");
                }
                writer.Write("</Relationships>");
            }
        }

        private void PrepareThreadedParts()
        {
            if (_threadedPrepared || _sheetThreadedComments.Count == 0)
            {
                return;
            }
            var people = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            foreach (var pair in _sheetThreadedComments.OrderBy(entry => entry.Key))
            {
                int sheetIndex = pair.Key;
                string scope = $"xl/worksheets/sheet{sheetIndex + 1}.xml";
                string xml = ThreadedCommentParts.BuildThreadedCommentsXml(pair.Value, scope, out Dictionary<string, ThreadedPerson> sheetPeople);
                _threadedXmlBySheet[sheetIndex] = xml;
                foreach (ThreadedPerson person in sheetPeople.Values)
                {
                    people[person.Id] = person;
                }
                if (!_sheetComments.TryGetValue(sheetIndex, out List<SheetComment>? comments))
                {
                    comments = [];
                    _sheetComments[sheetIndex] = comments;
                }
                foreach (SheetThreadedComment entry in pair.Value)
                {
                    bool exists = false;
                    foreach (SheetComment existing in comments)
                    {
                        if (existing.Reference == entry.Reference)
                        {
                            exists = true;
                            break;
                        }
                    }
                    if (!exists)
                    {
                        comments.Add(new SheetComment(
                            entry.Reference,
                            ThreadedCommentParts.ClassicCompanion(entry.Thread, entry.Thread.Id!)));
                    }
                }
            }
            if (people.Count > 0)
            {
                _personsXml = ThreadedCommentParts.BuildPersonsXml(people);
            }
            _threadedPrepared = true;
        }

        private void WriteThreadedParts()
        {
            foreach (var pair in _threadedXmlBySheet.OrderBy(entry => entry.Key))
            {
                var entry = _excelArchiveFile.CreateEntry($"xl/threadedComments/threadedComment{pair.Key + 1}.xml");
                using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
                writer.Write(pair.Value);
            }
            if (_personsXml is not null)
            {
                var entry = _excelArchiveFile.CreateEntry(ThreadedCommentParts.PersonsPartPath);
                using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
                writer.Write(_personsXml);
            }
        }

        private const string _filterDefinedName = "_xlnm._FilterDatabase";
        /// <summary>
        /// Embeds a VBA project (<c>xl/vbaProject.bin</c>) in the workbook. The
        /// package becomes macro-enabled, so save it with an <c>.xlsm</c> (or
        /// <c>.xltm</c>) extension. A later call replaces the earlier project.
        /// </summary>
        public void AddVbaProject(byte[] project)
        {
            ThrowIfWriterClosed();
            ArgumentNullException.ThrowIfNull(project);
            if (project.Length == 0)
                throw new ArgumentException("the VBA project is empty");
            _vbaProject = project.ToArray();
        }

        /// <summary>Embeds a VBA project read from memory. See <see cref="AddVbaProject(byte[])"/>.</summary>
        public void AddVbaProject(ReadOnlyMemory<byte> project)
            => AddVbaProject(project.ToArray());

        /// <summary>Embeds a VBA project read from a binary stream. See <see cref="AddVbaProject(byte[])"/>.</summary>
        public void AddVbaProject(Stream project)
        {
            ThrowIfWriterClosed();
            ArgumentNullException.ThrowIfNull(project);
            using var memory = new MemoryStream();
            project.CopyTo(memory);
            AddVbaProject(memory.ToArray());
        }

        /// <summary>Embeds a VBA project read from a file. See <see cref="AddVbaProject(byte[])"/>.</summary>
        public void AddVbaProject(string path)
        {
            ThrowIfWriterClosed();
            ArgumentNullException.ThrowIfNull(path);
            AddVbaProject(File.ReadAllBytes(path));
        }

        /// <summary>
        /// Sets the workbook code name (<c>workbookPr/@codeName</c>) for the VBA
        /// project. Takes effect when a VBA project is embedded.
        /// </summary>
        public void SetVbaName(string name)
        {
            ThrowIfWriterClosed();
            ArgumentNullException.ThrowIfNull(name);
            if (name.Length == 0)
                throw new ArgumentException("the VBA project name must not be empty");
            if (name.Any(character => character < 32))
                throw new ArgumentException("the VBA project name must not contain control characters");
            _vbaName = name;
        }

        private void ThrowIfWriterClosed()
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            if (_aborted)
                throw new InvalidOperationException("a previous write failed; the workbook is incomplete and was not saved");
        }

        private string VbaCodeNameGuid()
        {
            Guid guid = TableRules.Uuid5(
                new Guid("6ba7b811-9dad-11d1-80b4-00c04fd430c8"),
                "xlspy:vba:" + (_vbaName ?? "ThisWorkbook"));
            return guid.ToString().ToUpperInvariant();
        }

        private void ValidateDefinedNames()
        {
            if (_definedNames.Count == 0)
            {
                return;
            }
            var sheetNames = _sheetList.Select(sheet => sheet.name).ToList();
            foreach (DefinedName definition in _definedNames)
            {
                definition.ToXml(sheetNames);
            }
        }

        internal override void FinalizeFile()
        {
            ValidateDefinedNames();
            ValidateHyperlinkTargets();
            PrepareThreadedParts();
            AssignChartIds();
            WriteSheetRels();

            var e1 = _excelArchiveFile.CreateEntry("[Content_Types].xml");

            using (var writer = new FormattingStreamWriter(e1.Open(), CultureInfo.InvariantCulture.NumberFormat))
            {
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types ");
                writer.Write("xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
                writer.Write("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
                writer.Write("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
                writer.Write(_mediaParts.ContentTypeDefaults());
                if (_sheetComments.Count > 0)
                {
                    writer.Write("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>");
                }
                if (HasDocumentProperties)
                {
                    writer.Write("<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
                    writer.Write("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>");
                }
                if (HasCustomProperties)
                {
                    writer.Write("<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/>");
                }
                writer.Write("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
                //if (UseDocPropsAndTheme)
                //{
                //    writer.Write("<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");
                //}
                if (_vbaProject is not null)
                {
                    writer.Write("<Default Extension=\"bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/>");
                }
                writer.Write(_vbaProject is not null
                    ? "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.ms-excel.sheet.macroEnabled.main+xml\"/>"
                    : "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");

                foreach (var (_, _, _, _, nameInArchive, _, _) in _sheetList)
                {
                    writer.Write($"<Override PartName=\"/xl/worksheets/{nameInArchive}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                }
                foreach (int tableId in _tablesXml.Keys.OrderBy(id => id))
                {
                    writer.Write($"<Override PartName=\"/xl/tables/table{tableId}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>");
                }
                foreach (int sheetIndex in DrawingSheetIndexes())
                {
                    writer.Write($"<Override PartName=\"/xl/drawings/drawing{sheetIndex + 1}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>");
                }
                foreach (int chartId in _sheetChartIds.Values.SelectMany(ids => ids).OrderBy(id => id))
                {
                    writer.Write($"<Override PartName=\"/xl/charts/chart{chartId}.xml\" ContentType=\"{ChartParts.ChartContentType}\"/>");
                }
                foreach (PivotRender render in _pivotRenders)
                {
                    writer.Write($"<Override PartName=\"/xl/pivotTables/pivotTable{render.PivotId}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml\"/>");
                    writer.Write($"<Override PartName=\"/xl/pivotCache/pivotCacheDefinition{render.CacheId}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml\"/>");
                }
                foreach ((string slicerPath, string _, string slicerContentType) in _slicerPartFiles)
                {
                    writer.Write($"<Override PartName=\"/{slicerPath}\" ContentType=\"{slicerContentType}\"/>");
                }
                foreach (int sheetIndex in _sheetComments.Keys.OrderBy(index => index))
                {
                    writer.Write($"<Override PartName=\"/xl/comments/comment{sheetIndex + 1}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"/>");
                }
                foreach (int sheetIndex in _sheetThreadedComments.Keys.OrderBy(index => index))
                {
                    writer.Write($"<Override PartName=\"/xl/threadedComments/threadedComment{sheetIndex + 1}.xml\" ContentType=\"{ThreadedCommentParts.ThreadedCommentsContentType}\"/>");
                }
                if (_sheetThreadedComments.Count > 0)
                {
                    writer.Write($"<Override PartName=\"/{ThreadedCommentParts.PersonsPartPath}\" ContentType=\"{ThreadedCommentParts.PersonsContentType}\"/>");
                }
                if (HasDrawings)
                {
                    writer.Write("<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>");
                }
                if (_useScharedStrings)
                {
                    writer.Write("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
                }
                writer.Write("</Types>");
            }

            if (HasDocumentProperties)
            {
                var e2 = _excelArchiveFile.CreateEntry("docProps/app.xml");
                using var writer = new FormattingStreamWriter(e2.Open(), CultureInfo.InvariantCulture.NumberFormat);
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Properties ");
                writer.Write("xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" ");
                writer.Write("xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Application");
                writer.Write($">{EscapeXmlText(EffectiveApplicationName ?? string.Empty)}</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><HeadingPairs");
                writer.Write("><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt");
                writer.Write($":variant><vt:i4>{_sheetList.Count}</vt:i4></vt:variant></vt:vector></HeadingPairs>");
                writer.Write("<TitlesOfParts>");
                writer.Write($"<vt:vector size=\"{_sheetList.Count}\" baseType=\"lpstr\">");

                foreach (var (name, _, _, _, _, _,_) in _sheetList)
                {
                    writer.Write($"<vt:lpstr>{name}</vt:lpstr>");
                }
                writer.Write("</vt:vector>");
                writer.Write("</TitlesOfParts>");
                if (DocumentProperties?.Manager is { } manager)
                    writer.Write($"<Manager>{EscapeXmlText(manager)}</Manager>");
                writer.Write($"<Company>{EscapeXmlText(DocumentProperties?.Company ?? string.Empty)}</Company><LinksUpToDate>false</LinksUpToDate");
                writer.Write("><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>12.0000");
                writer.Write("</AppVersion></Properties>");
            }

            int slicerRelBase = _sheetList.Count + 1
                + (_useScharedStrings ? 1 : 0)
                + (HasDrawings ? 1 : 0);
            int pivotRelBase = slicerRelBase + _slicerCacheNames.Count;
            int timelineRelBase = pivotRelBase + _pivotRenders.Count;
            var e3 = _excelArchiveFile.CreateEntry("xl/workbook.xml");
            using (var writer = new FormattingStreamWriter(e3.Open(), CultureInfo.InvariantCulture.NumberFormat))
            {

                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook ");
                writer.Write("xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ");
                writer.Write("xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><fileVersion ");
                if (_vbaProject is not null)
                {
                    writer.Write($"appName=\"xl\" lastEdited=\"4\" lowestEdited=\"4\" rupBuild=\"4505\" codeName=\"{{{VbaCodeNameGuid()}}}\"/><workbookPr ");
                    if (_vbaName is not null)
                    {
                        writer.Write($"codeName=\"{EscapeXmlAttribute(_vbaName)}\" ");
                    }
                }
                else
                {
                    writer.Write("appName=\"xl\" lastEdited=\"4\" lowestEdited=\"4\" rupBuild=\"4505\"/><workbookPr ");
                }
                writer.Write("defaultThemeVersion=\"124226\"/>");
                if (_workbookProtection is { } workbookProtection)
                {
                    writer.Write(workbookProtection.ToXml());
                }
                writer.Write("<bookViews><workbookView xWindow=\"240\" yWindow=\"15\" ");
                writer.Write("windowWidth=\"16095\" windowHeight=\"9660\"/></bookViews>");
                writer.Write("<sheets>");
                for (int i = 0; i < _sheetList.Count; i++)
                {
                    var a = _sheetList[i].isHidden ? " state =\"hidden\"" : "";
                    writer.Write($"<sheet name=\"{_sheetList[i].name}\" sheetId=\"{i + 1}\"{a} r:id=\"rId{i + 1}\"/>");
                }
                writer.Write("</sheets>");

                var definedNames = new List<string>();
                if (_autofilterIsOn)
                {
                    foreach (var item in this._sheetList)
                    {
                        if (!string.IsNullOrWhiteSpace(item.filterHeaderRange))
                        {
                            int localSheetId = item.sheetId - 1;
                            definedNames.Add(
                                $"<definedName name=\"{_filterDefinedName}\" localSheetId=\"{localSheetId}\" hidden=\"1\">" +
                                $"{EscapeXmlText(item.filterHeaderRange)}</definedName>");
                        }
                    }
                }
                foreach (int sheetIndex in _sheetPrintSettings.Keys.OrderBy(index => index))
                {
                    PrintSettings printSettings = _sheetPrintSettings[sheetIndex];
                    string sheetName = _sheetList[sheetIndex].name;
                    if (printSettings.PrintArea is not null)
                    {
                        definedNames.Add(
                            $"<definedName name=\"_xlnm.Print_Area\" localSheetId=\"{sheetIndex}\">" +
                            $"{EscapeXmlText(PrintSettingsWriter.PrintAreaName(sheetName, printSettings.PrintArea))}</definedName>");
                    }
                    string? titles = PrintSettingsWriter.PrintTitlesName(sheetName, printSettings);
                    if (titles is not null)
                    {
                        definedNames.Add(
                            $"<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"{sheetIndex}\">" +
                            $"{EscapeXmlText(titles)}</definedName>");
                    }
                }
                if (_definedNames.Count > 0)
                {
                    var sheetTitles = _sheetList.Select(sheet => sheet.name).ToList();
                    foreach (DefinedName definition in _definedNames)
                    {
                        definedNames.Add(definition.ToXml(sheetTitles));
                    }
                }
                foreach (string cacheName in _slicerCacheNames)
                {
                    definedNames.Add($"<definedName name=\"{EscapeXmlAttribute(cacheName)}\">#N/A</definedName>");
                }
                foreach (string cacheName in _timelineCacheNames)
                {
                    definedNames.Add($"<definedName name=\"{EscapeXmlAttribute(cacheName)}\">#N/A</definedName>");
                }
                if (definedNames.Count > 0)
                {
                    writer.Write("<definedNames>");
                    foreach (string name in definedNames)
                    {
                        writer.Write(name);
                    }
                    writer.Write("</definedNames>");
                }

                writer.Write("<calcPr calcId=\"124519\" fullCalcOnLoad=\"1\"/>");
                if (_pivotRenders.Count > 0)
                {
                    writer.Write("<pivotCaches>");
                    for (int i = 0; i < _pivotRenders.Count; i++)
                    {
                        writer.Write($"<pivotCache cacheId=\"{_pivotRenders[i].CacheId}\" r:id=\"rId{pivotRelBase + i + 1}\"/>");
                    }
                    writer.Write("</pivotCaches>");
                }
                if (_slicerCacheNames.Count > 0 || _timelineCacheNames.Count > 0)
                {
                    writer.Write("<extLst>");
                    if (_slicerCacheNames.Count > 0)
                    {
                        writer.Write("<ext uri=\"{46BE6895-7355-4a93-B00E-2C351335B9C9}\""
                            + " xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\""
                            + " xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
                            + "<x15:slicerCaches>");
                        for (int i = 0; i < _slicerCacheNames.Count; i++)
                            writer.Write($"<x14:slicerCache r:id=\"rId{slicerRelBase + i + 1}\"/>");
                        writer.Write("</x15:slicerCaches></ext>");
                    }
                    if (_timelineCacheNames.Count > 0)
                    {
                        writer.Write("<ext uri=\"{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}\""
                            + " xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\">"
                            + "<x15:timelineCacheRefs>");
                        for (int i = 0; i < _timelineCacheNames.Count; i++)
                            writer.Write($"<x15:timelineCacheRef r:id=\"rId{timelineRelBase + i + 1}\"/>");
                        writer.Write("</x15:timelineCacheRefs></ext>");
                    }
                    writer.Write("</extLst>");
                }
                writer.Write("</workbook>");
            }

            if (_vbaProject is not null)
            {
                var vbaEntry = _excelArchiveFile.CreateEntry("xl/vbaProject.bin");
                using var vbaStream = vbaEntry.Open();
                vbaStream.Write(_vbaProject, 0, _vbaProject.Length);
            }

            var e4 = _excelArchiveFile.CreateEntry("xl/_rels/workbook.xml.rels");
            using (var writer = new FormattingStreamWriter(e4.Open(), CultureInfo.InvariantCulture.NumberFormat))
            {
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                for (int i = 0; i < _sheetList.Count; i++)
                {
                    writer.Write($"<Relationship Id=\"rId{i + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/{_sheetList[i].nameInArchive}.xml\"/>");
                }
                int relationCount = _sheetList.Count + 1;
                writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
                if (_useScharedStrings)
                {
                    relationCount++;
                    writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>");
                }
                if (HasDrawings)
                {
                    relationCount++;
                    writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/>");
                }
                foreach (int cachePartNo in _slicerCachePartNos)
                {
                    relationCount++;
                    writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"http://schemas.microsoft.com/office/2007/relationships/slicerCache\" Target=\"slicerCaches/slicerCache{cachePartNo}.xml\"/>");
                }
                foreach (PivotRender render in _pivotRenders)
                {
                    relationCount++;
                    writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" Target=\"pivotCache/pivotCacheDefinition{render.CacheId}.xml\"/>");
                }
                foreach (int timelinePartNo in _timelineCachePartNos)
                {
                    relationCount++;
                    writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"http://schemas.microsoft.com/office/2011/relationships/timelineCache\" Target=\"timelineCaches/timelineCache{timelinePartNo}.xml\"/>");
                }
                if (_sheetThreadedComments.Count > 0)
                {
                    relationCount++;
                    writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"{ThreadedCommentParts.PersonRelationshipType}\" Target=\"persons/person.xml\"/>");
                }
                if (_vbaProject is not null)
                {
                    relationCount++;
                    writer.Write($"<Relationship Id=\"rId{relationCount}\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/>");
                }
                writer.Write($"</Relationships>");
            }

            var e5 = _excelArchiveFile.CreateEntry("_rels/.rels");
            using (var writer = new FormattingStreamWriter(e5.Open(), CultureInfo.InvariantCulture.NumberFormat))
            {
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                writer.Write("<Relationships ");
                writer.Write("xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                writer.Write("<Relationship Id=\"rId1\" ");
                writer.Write("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" ");
                writer.Write("Target=\"xl/workbook.xml\"/>");

                if (HasDocumentProperties)
                {
                    writer.Write("<Relationship Id=\"rId2\" ");
                    writer.Write("Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" ");
                    writer.Write("Target=\"docProps/core.xml\"/>");
                    writer.Write("<Relationship Id=\"rId3\" ");
                    writer.Write("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" ");
                    writer.Write("Target=\"docProps/app.xml\"/>");
                }
                if (HasCustomProperties)
                {
                    writer.Write("<Relationship Id=\"rId4\" ");
                    writer.Write("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" ");
                    writer.Write("Target=\"docProps/custom.xml\"/>");
                }
                writer.Write("</Relationships>");
            }

            if (HasDocumentProperties)
            {
                var e6 = _excelArchiveFile.CreateEntry("docProps/core.xml");
                using var writer = new FormattingStreamWriter(e6.Open(), CultureInfo.InvariantCulture.NumberFormat);
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                if (DocumentProperties is not null)
                {
                    WriteCorePropertiesElement(writer);
                }
                else
                {
                    // Legacy path: only the program name was set; keep the byte-for-byte shape.
                    string stringNow = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ssZ");
                    writer.Write("<cp:coreProperties ");
                    writer.Write("xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" ");
                    writer.Write("xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" ");
                    writer.Write("xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" ");
                    writer.Write($"xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><dc:creator>{DocPropertyProgramName}</dc:creator>");
                    writer.Write($"<cp:lastModifiedBy>{DocPropertyProgramName}</cp:lastModifiedBy>");
                    writer.Write($"<dcterms:created xsi:type=\"dcterms:W3CDTF\">{stringNow}</dcterms:created><dcterms:modified ");
                    writer.Write($"xsi:type=\"dcterms:W3CDTF\">{stringNow}</dcterms:modified></cp:coreProperties>");
                }
            }

            if (HasCustomProperties)
            {
                var e8 = _excelArchiveFile.CreateEntry("docProps/custom.xml");
                using var writer = new FormattingStreamWriter(e8.Open(), CultureInfo.InvariantCulture.NumberFormat);
                WriteCustomPropertiesPart(writer);
            }

            var e7 = _excelArchiveFile.CreateEntry("xl/styles.xml");
            using (var writer = new FormattingStreamWriter(e7.Open(), CultureInfo.InvariantCulture.NumberFormat))
            {
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><styleSheet ");
                writer.Write("xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");

                if (_formatRegistry.Count > 0)
                {
                    writer.Write($"<numFmts count=\"{_formatRegistry.Count}\">");
                    foreach (var kvp in _formatRegistry)
                    {
                        string escaped = kvp.Key
                            .Replace("&", "&amp;")
                            .Replace("\"", "&quot;")
                            .Replace("<", "&lt;")
                            .Replace(">", "&gt;");
                        writer.Write($"<numFmt numFmtId=\"{kvp.Value}\" formatCode=\"{escaped}\"/>");
                    }
                    writer.Write("</numFmts>");
                }

                // ── Fonts: the two defaults plus deduplicated custom fonts ──
                var fonts = new List<string>
                {
                    "<font><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></font>",
                    "<font><sz val=\"11\"/><color theme=\"1\"/><name val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/><b/></font>",
                };
                foreach (var kvp in _fontRegistry.OrderBy(kvp => kvp.Value))
                {
                    if (kvp.Value < 2)
                    {
                        continue;
                    }
                    fonts.Add(StyleXml.FontXml(kvp.Key));
                }

                // ── Fills: none, gray125 plus deduplicated fills (solid, pattern, gradient) ──
                var fills = new List<string>
                {
                    "<fill><patternFill patternType=\"none\"/></fill>",
                    "<fill><patternFill patternType=\"gray125\"/></fill>",
                };
                foreach (var kvp in _fillRegistry.OrderBy(kvp => kvp.Value))
                {
                    fills.Add(StyleXml.FillXml(kvp.Key));
                }

                // ── Borders: the empty default plus deduplicated custom borders ──
                var borders = new List<string>
                {
                    "<border><left/><right/><top/><bottom/><diagonal/></border>",
                };
                foreach (var kvp in _borderRegistry.OrderBy(kvp => kvp.Value))
                {
                    borders.Add(StyleXml.BorderXml(kvp.Key));
                }

                writer.Write($"<fonts count=\"{fonts.Count}\">");
                foreach (string font in fonts)
                {
                    writer.Write(font);
                }
                writer.Write($"</fonts><fills count=\"{fills.Count}\">");
                foreach (string fill in fills)
                {
                    writer.Write(fill);
                }
                writer.Write($"</fills><borders count=\"{borders.Count}\">");
                foreach (string border in borders)
                {
                    writer.Write(border);
                }
                string BuildNamedStyleXfXml(StyleComponent component)
                {
                    CellStyle style = component.Style;
                    var xf = new StringBuilder("<xf ");
                    xf.Append($"numFmtId=\"{component.NumFmtId}\" fontId=\"{component.FontId}\" fillId=\"{component.FillId}\" borderId=\"{component.BorderId}\"");
                    if (component.NumFmtId != 0) xf.Append(" applyNumberFormat=\"1\"");
                    if (component.FontId != 0) xf.Append(" applyFont=\"1\"");
                    if (component.FillId != 0) xf.Append(" applyFill=\"1\"");
                    if (component.BorderId != 0) xf.Append(" applyBorder=\"1\"");
                    Alignment? alignment = StyleResolver.ResolveAlignment(style);
                    if (alignment is not null) xf.Append(" applyAlignment=\"1\"");
                    Protection? protection = StyleResolver.ResolveProtection(style);
                    if (protection is not null) xf.Append(" applyProtection=\"1\"");
                    xf.Append('>');
                    xf.Append(StyleXml.AlignmentXml(alignment));
                    xf.Append(StyleXml.ProtectionXml(protection));
                    xf.Append("</xf>");
                    return xf.ToString();
                }

                var namedRegistrations = NamedStyleRegistrations;
                var normalRegistration = namedRegistrations.FirstOrDefault(entry =>
                    string.Equals(entry.Style.Name, "Normal", StringComparison.OrdinalIgnoreCase));
                var otherRegistrations = namedRegistrations
                    .Where(entry => !string.Equals(entry.Style.Name, "Normal", StringComparison.OrdinalIgnoreCase))
                    .ToList();
                writer.Write("</borders><cellStyleXfs ");
                writer.Write($"count=\"{otherRegistrations.Count + 1}\">");
                writer.Write(normalRegistration.Style is null
                    ? "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>"
                    : BuildNamedStyleXfXml(_styleComponents[normalRegistration.XfIndex]));
                foreach (var registration in otherRegistrations)
                    writer.Write(BuildNamedStyleXfXml(_styleComponents[registration.XfIndex]));
                writer.Write("</cellStyleXfs>");

                // Format XFs and style XFs share one index space, so they must be emitted
                // in index order: the position in cellXfs is the value a cell references
                // through its s= attribute.
                var customXfs = new SortedDictionary<int, string>();
                foreach (var kvp in _formatXfMap)
                {
                    int numFmtId = _formatRegistry[kvp.Key];
                    customXfs[kvp.Value] = $"<xf numFmtId=\"{numFmtId}\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>";
                }
                foreach (var kvp in _styleComponents)
                {
                    StyleComponent component = kvp.Value;
                    CellStyle style = component.Style;
                    var xf = new StringBuilder("<xf ");
                    xf.Append($"numFmtId=\"{component.NumFmtId}\" fontId=\"{component.FontId}\" fillId=\"{component.FillId}\" borderId=\"{component.BorderId}\" xfId=\"0\"");
                    if (component.NumFmtId != 0) xf.Append(" applyNumberFormat=\"1\"");
                    if (component.FontId != 0) xf.Append(" applyFont=\"1\"");
                    if (component.FillId != 0) xf.Append(" applyFill=\"1\"");
                    if (component.BorderId != 0) xf.Append(" applyBorder=\"1\"");
                    Alignment? alignment = StyleResolver.ResolveAlignment(style);
                    if (alignment is not null) xf.Append(" applyAlignment=\"1\"");
                    Protection? protection = StyleResolver.ResolveProtection(style);
                    if (protection is not null) xf.Append(" applyProtection=\"1\"");
                    if (style.QuotePrefix == true) xf.Append(" quotePrefix=\"1\"");
                    if (style.PivotButton == true) xf.Append(" pivotButton=\"1\"");
                    xf.Append('>');
                    xf.Append(StyleXml.AlignmentXml(alignment));
                    xf.Append(StyleXml.ProtectionXml(protection));
                    xf.Append("</xf>");
                    customXfs[kvp.Key] = xf.ToString();
                }

                int totalXf = 4 + customXfs.Count;
                writer.Write($"<cellXfs count=\"{totalXf}\">");
                writer.Write("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
                writer.Write("<xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>");  // date
                writer.Write("<xf numFmtId=\"22\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>");  // datetime
                writer.Write("<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>");  // bold header

                foreach (var kvp in customXfs)
                {
                    writer.Write(kvp.Value);
                }

                writer.Write("</cellXfs>");
                writer.Write("<cellStyles ");
                writer.Write($"count=\"{otherRegistrations.Count + 1}\">");
                NamedStyle? normalStyle = normalRegistration.Style;
                writer.Write($"<cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"{normalStyle?.BuiltinId ?? 0}\""
                    + (normalStyle?.Hidden == true ? " hidden=\"1\"" : "") + "/>");
                for (int i = 0; i < otherRegistrations.Count; i++)
                {
                    NamedStyle style = otherRegistrations[i].Style;
                    writer.Write($"<cellStyle name=\"{EscapeXmlAttribute(style.Name)}\" xfId=\"{i + 1}\""
                        + (style.BuiltinId is { } builtinId ? $" builtinId=\"{builtinId}\"" : "")
                        + (style.Hidden ? " hidden=\"1\"" : "") + "/>");
                }
                writer.Write("</cellStyles>");
                writer.Write(BuildDxfsXml());
                writer.Write("<tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium9\" ");
                writer.Write("defaultPivotStyle=\"PivotStyleLight16\"/></styleSheet>");
            }

            foreach (var (tableId, tableXml) in _tablesXml.OrderBy(entry => entry.Key))
            {
                var tableEntry = _excelArchiveFile.CreateEntry($"xl/tables/table{tableId}.xml");
                using var tableWriter = new StreamWriter(tableEntry.Open(), new UTF8Encoding(false));
                tableWriter.Write(tableXml);
            }

            foreach (PivotRender render in _pivotRenders)
            {
                var cacheEntry = _excelArchiveFile.CreateEntry(
                    $"xl/pivotCache/pivotCacheDefinition{render.CacheId}.xml");
                using (var cacheWriter = new StreamWriter(cacheEntry.Open(), new UTF8Encoding(false)))
                {
                    string cacheXml = PivotXml.BuildCacheXml(render);
                    if (_pivotSlicerCacheIds.TryGetValue(render.CacheId, out uint slicerCacheId))
                    {
                        cacheXml = cacheXml.Replace("</pivotCacheDefinition>",
                            "<extLst><ext uri=\"{725AE2AE-9491-48be-B2B4-4EB974FC3084}\""
                            + " xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
                            + $"<x14:pivotCacheDefinition pivotCacheId=\"{slicerCacheId}\"/></ext></extLst>"
                            + "</pivotCacheDefinition>",
                            StringComparison.Ordinal);
                    }
                    cacheWriter.Write(cacheXml);
                }
                var tableEntry = _excelArchiveFile.CreateEntry($"xl/pivotTables/pivotTable{render.PivotId}.xml");
                using (var tableWriter = new StreamWriter(tableEntry.Open(), new UTF8Encoding(false)))
                    tableWriter.Write(PivotXml.BuildTableXml(render, render.NumFmtIds));
                var tableRelsEntry = _excelArchiveFile.CreateEntry(
                    $"xl/pivotTables/_rels/pivotTable{render.PivotId}.xml.rels");
                using var tableRelsWriter = new StreamWriter(tableRelsEntry.Open(), new UTF8Encoding(false));
                tableRelsWriter.Write(PivotXml.BuildTableRelsXml(render.CacheId));
            }

            foreach ((string slicerPath, string slicerXml, string _) in _slicerPartFiles)
            {
                var slicerEntry = _excelArchiveFile.CreateEntry(slicerPath);
                using var slicerWriter = new StreamWriter(slicerEntry.Open(), new UTF8Encoding(false));
                slicerWriter.Write(slicerXml);
            }

            foreach (int sheetIndex in DrawingSheetIndexes())
            {
                int drawingNumber = sheetIndex + 1;
                List<Chart> charts = _sheetCharts.TryGetValue(sheetIndex, out List<Chart>? sheetCharts)
                    ? sheetCharts
                    : [];
                List<int> chartIds = _sheetChartIds.TryGetValue(sheetIndex, out List<int>? ids) ? ids : [];
                string sheetName = _sheetList[sheetIndex].name;
                for (int i = 0; i < charts.Count; i++)
                {
                    var chartEntry = _excelArchiveFile.CreateEntry($"xl/charts/chart{chartIds[i]}.xml");
                    using var chartWriter = new StreamWriter(chartEntry.Open(), new UTF8Encoding(false));
                    chartWriter.Write(ChartParts.BuildChartXml(charts[i], sheetName));
                }
                List<Image> images = _sheetImages.TryGetValue(sheetIndex, out List<Image>? sheetImages)
                    ? sheetImages
                    : [];
                List<string> imageMedia = _sheetImageMedia.TryGetValue(sheetIndex, out List<string>? media)
                    ? media
                    : [];
                List<Shape> shapes = _sheetShapes.TryGetValue(sheetIndex, out List<Shape>? sheetShapes)
                    ? sheetShapes
                    : [];
                List<Slicer> slicers = _sheetSlicers.TryGetValue(sheetIndex, out var sheetSlicers)
                    ? sheetSlicers.Select(entry => entry.Slicer).ToList()
                    : [];
                List<PivotSlicer> pivotSlicers = _sheetPivotSlicers.TryGetValue(sheetIndex, out var sheetPivotSlicers)
                    ? sheetPivotSlicers.Select(entry => entry.Slicer).ToList()
                    : [];
                List<Timeline> timelines = _sheetTimelines.TryGetValue(sheetIndex, out var sheetTimelines)
                    ? sheetTimelines.Select(entry => entry.Timeline).ToList()
                    : [];
                var drawingEntry = _excelArchiveFile.CreateEntry($"xl/drawings/drawing{drawingNumber}.xml");
                using (var drawingWriter = new StreamWriter(drawingEntry.Open(), new UTF8Encoding(false)))
                {
                    drawingWriter.Write(DrawingParts.BuildDrawingXml(
                        charts, chartIds, images, shapes, slicers, pivotSlicers, timelines));
                }
                var drawingRelsEntry = _excelArchiveFile.CreateEntry($"xl/drawings/_rels/drawing{drawingNumber}.xml.rels");
                using var drawingRelsWriter = new StreamWriter(drawingRelsEntry.Open(), new UTF8Encoding(false));
                drawingRelsWriter.Write(DrawingParts.BuildDrawingRelsXml(chartIds, imageMedia));
            }

            foreach (int sheetIndex in _sheetComments.Keys.OrderBy(index => index))
            {
                int sheetNumber = sheetIndex + 1;
                var commentsEntry = _excelArchiveFile.CreateEntry($"xl/comments/comment{sheetNumber}.xml");
                using (var commentsWriter = new StreamWriter(commentsEntry.Open(), new UTF8Encoding(false)))
                {
                    commentsWriter.Write(CommentParts.BuildCommentsXml(_sheetComments[sheetIndex]));
                }
                var vmlEntry = _excelArchiveFile.CreateEntry($"xl/drawings/commentsDrawing{sheetNumber}.vml");
                using var vmlWriter = new StreamWriter(vmlEntry.Open(), new UTF8Encoding(false));
                vmlWriter.Write(CommentParts.BuildVmlXml(_sheetComments[sheetIndex]));
            }

            WriteThreadedParts();

            foreach (var (mediaName, mediaData) in _mediaParts.Parts)
            {
                var mediaEntry = _excelArchiveFile.CreateEntry($"xl/media/{mediaName}");
                using var mediaStream = mediaEntry.Open();
                mediaStream.Write(mediaData, 0, mediaData.Length);
            }

            if (HasDrawings)
            {
                var themeEntry = _excelArchiveFile.CreateEntry("xl/theme/theme1.xml");
                using var themeWriter = new StreamWriter(themeEntry.Open(), new UTF8Encoding(false));
                themeWriter.Write(ThemeXml.OfficeTheme);
            }

            if (_useScharedStrings)
            {
                var entry = _excelArchiveFile.CreateEntry("xl/sharedStrings.xml");

                using var o = entry.Open();
                using var _sharedStringWritter = new FormattingStreamWriter(o, Encoding.UTF8, bufferSize: _bufferSize, CultureInfo.InvariantCulture.NumberFormat);
                _sharedStringWritter.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                _sharedStringWritter.Write("<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"");
                _sharedStringWritter.Write($" count=\"{_sharedStrings.TotalReferences}\" uniqueCount=\"{_sharedStrings.Count}\">");

                foreach (SharedStringEntry item in _sharedStrings.Entries)
                {
                    if (item.RichRunsXml is not null)
                    {
                        _sharedStringWritter.Write("<si>");
                        _sharedStringWritter.Write(item.RichRunsXml);
                        _sharedStringWritter.Write("</si>");
                        continue;
                    }

                    string dana = item.Text;
                    string escaped = EscapeXmlText(dana);
                    if (ShouldPreserveWhitespace(dana))
                    {
                        _sharedStringWritter.Write("<si><t xml:space=\"preserve\">");
                        _sharedStringWritter.Write(escaped);
                        _sharedStringWritter.Write("</t></si>");
                    }
                    else
                    {
                        _sharedStringWritter.Write("<si><t>");
                        _sharedStringWritter.Write(escaped);
                        _sharedStringWritter.Write("</t></si>");
                    }
                }
                _sharedStringWritter.Write("</sst>");
            }
        }

        /// <summary>Escapes the characters that are not allowed raw in XML text (and attribute values).</summary>
        private static readonly char[] XmlSpecialChars = { '&', '<', '>', '"', '\'', '\r' };

        private static readonly System.Text.RegularExpressions.Regex XstringEscapeRegex =
            new(@"_x([0-9A-Fa-f]{4})_", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        /// <summary>
        /// Escapes shared/inline string text. Raw CR is written as <c>&amp;#13;</c> (parsers would turn it into LF),
        /// and a literal <c>_xHHHH_</c> becomes <c>_x005F_xHHHH_</c> because Excel decodes that pattern (ST_Xstring).
        /// </summary>
        private static string EscapeXmlText(string value)
        {
            if (value.IndexOf('_') >= 0 && value.Contains("_x", StringComparison.Ordinal))
            {
                value = XstringEscapeRegex.Replace(value, "_x005F_x$1_");
            }
            if (value.IndexOfAny(XmlSpecialChars) < 0)
            {
                return value;
            }
            return value
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\"", "&quot;")
                .Replace("'", "&apos;")
                .Replace("\r", "&#13;");
        }

        private static bool ShouldPreserveWhitespace(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return false;
            }

            return char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[^1]);
        }

        public override void Dispose()
        {
            if (_aborted)
            {
                CleanupAbortedWriter();
                return;
            }
            this.Save();
        }

        public static int WriteToExisting(StreamWriter sheetWritter, IDataReader reader, int dateStyleNum = 1, int dateTimeStyleNum = 2, int startingRow = 0, int startingColumn = 0)
        {
            sheetWritter.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sheetWritter.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            sheetWritter.Write("<sheetData>");

            int rowNum = 0;
            int colCnt = reader.FieldCount;
            int[] typesArray = new int[colCnt];

            for (int j = 0; j < colCnt; j++)
            {
                if (ExcelWriter._stringTypes.Contains(reader.GetFieldType(j)))
                {
                    typesArray[j] = 0;
                }
                else if (ExcelWriter._numberTypes.Contains(reader.GetFieldType(j)))
                {
                    typesArray[j] = 1;
                }
                else if (reader.GetFieldType(j) == typeof(System.DateTime) && reader.GetDataTypeName(j).Equals("Date", StringComparison.OrdinalIgnoreCase))
                {
                    typesArray[j] = 2;
                }
                else if (reader.GetFieldType(j) == typeof(System.DateTime)
                    && (reader.GetDataTypeName(j).Equals("timestamp", StringComparison.OrdinalIgnoreCase) || reader.GetDataTypeName(j).Equals("DateTime", StringComparison.OrdinalIgnoreCase)))
                {
                    typesArray[j] = 3;
                }
                else // Boolean, String, other -> as String
                {
                    typesArray[j] = -1;
                }
            }

            //sheetWritter.Write("<row r=\"");
            //sheetWritter.Write(rowNum + 1 + startingRow);
            //sheetWritter.Write("\">");
            sheetWritter.Write("<row>");

            for (int j = 0; j < colCnt; j++)
            {
                string stringValue = EscapeXmlText(reader.GetName(j));
                sheetWritter.Write("<c r=\"");
                sheetWritter.Write(_letters[j + startingColumn]);
                sheetWritter.Write((rowNum + 1 + startingRow));
                sheetWritter.Write("\"");
                if (ShouldPreserveWhitespace(stringValue))
                {
                    sheetWritter.Write(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
                }
                else
                {
                    sheetWritter.Write(" t=\"inlineStr\"><is><t>");
                }
                sheetWritter.Write(stringValue);
                sheetWritter.Write("</t></is></c>");
            }
            sheetWritter.Write("</row>");
            rowNum++;

            while (reader.Read())
            {
                sheetWritter.Write("<row r=\"");
                sheetWritter.Write(rowNum + 1 + startingRow);
                sheetWritter.Write("\">");

                for (int j = 0; j < colCnt; j++)
                {
                    var rawValue = reader.GetValue(j);
                    if (rawValue == null || rawValue == DBNull.Value)
                        continue;

                    if (typesArray[j] == 0 || typesArray[j] == -1)
                    {
 
                        string stringValue = rawValue.ToString()!;

                        stringValue = EscapeXmlText(stringValue);

                        sheetWritter.Write("<c r=\"");
                        sheetWritter.Write(_letters[j + startingColumn]);
                        sheetWritter.Write((rowNum + 1 + startingRow));
                        if (ShouldPreserveWhitespace(stringValue))
                        {
                            sheetWritter.Write("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
                        }
                        else
                        {
                            sheetWritter.Write("\" t=\"inlineStr\"><is><t>");
                        }
                        sheetWritter.Write(stringValue);
                        sheetWritter.Write("</t></is></c>");
                    }
                    else if (typesArray[j] == 1)//number
                    {
                        sheetWritter.Write("<c r=\"");
                        sheetWritter.Write(_letters[j + startingColumn]);
                        sheetWritter.Write((rowNum + 1 + startingRow));
                        sheetWritter.Write("\"><v>");
                        if (rawValue is decimal decimalValue)
                        {
                            sheetWritter.Write(decimal.ToDouble(decimalValue));
                        }
                        else
                        {
                            sheetWritter.Write(rawValue);
                        }

                        sheetWritter.Write("</v></c>");
                    }
                    else if (typesArray[j] == 2) //date
                    {
                        sheetWritter.Write("<c r=\"");
                        sheetWritter.Write(_letters[j + startingColumn]);
                        sheetWritter.Write((rowNum + 1 + startingRow));
                        sheetWritter.Write($"\" s=\"{dateStyleNum}\"><v>");
                        sheetWritter.Write(((rawValue) as DateTime?)?.ToOADate());
                        sheetWritter.Write("</v></c>");

                    }
                    else if (typesArray[j] == 3) //datetime
                    {
                        if (rawValue is DateTime valDateTime && valDateTime.Year == 1000)//1000-xx-xx
                        {
                            continue;
                        }

                        sheetWritter.Write("<c r=\"");
                        sheetWritter.Write(_letters[j + startingColumn]);
                        sheetWritter.Write((rowNum + 1 + startingRow));
                        sheetWritter.Write($"\" s=\"{dateTimeStyleNum}\"><v>");
                        sheetWritter.Write(((rawValue) as DateTime?)?.ToOADate());
                        sheetWritter.Write("</v></c>");
                    }
                }

                rowNum++;
                sheetWritter.Write("</row>");
            }

            sheetWritter.Write("</sheetData>");
            sheetWritter.Write("<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>");
            return rowNum - 1;
        }

    }

    internal class FormattingStreamWriter : StreamWriter
    {
        private readonly IFormatProvider _formatProvider;

        public FormattingStreamWriter(string path, bool append, Encoding encoding, int bufferSize, IFormatProvider formatProvider)
            : base(path, append, encoding, bufferSize)
        {
            this._formatProvider = formatProvider;
        }

        public FormattingStreamWriter(string path, bool append, Encoding encoding, IFormatProvider formatProvider)
        : base(path, append, encoding)
        {
            this._formatProvider = formatProvider;
        }
        public FormattingStreamWriter(string path, IFormatProvider formatProvider)
            : base(path)
        {
            this._formatProvider = formatProvider;
        }
        public FormattingStreamWriter(Stream stream, IFormatProvider formatProvider)
        : base(stream)
        {
            this._formatProvider = formatProvider;
        }
        public FormattingStreamWriter(Stream stream, Encoding encoding, int bufferSize, IFormatProvider formatProvider)
        : base(stream, encoding, bufferSize)
        {
            this._formatProvider = formatProvider;
        }

        public FormattingStreamWriter(Stream stream, Encoding encoding, IFormatProvider formatProvider)
        : base(stream, encoding)
        {
            this._formatProvider = formatProvider;
        }


        public override IFormatProvider FormatProvider
        {
            get
            {
                return this._formatProvider;
            }
        }
    }

    /// <summary>
    /// cellXfs
    /// </summary>
    internal class StyleInfo
    {
        public int NumFmtId;
        public int XfId;
        //public int ApplyNumberFormat;
    }

    //internal class NumberFormatInfo
    //{
    //    public string Name;
    //    public Type proposedType;
    //}

}
