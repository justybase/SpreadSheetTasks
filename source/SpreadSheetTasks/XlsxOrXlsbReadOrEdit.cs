using System;
using System.Buffers;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;

//some code from https://github.com/MarkPflug/Sylvan.Data.Excel
//some code from https://github.com/ExcelDataReader/ExcelDataReader

namespace SpreadSheetTasks;

public sealed partial class XlsxOrXlsbReadOrEdit : ExcelReaderAbstract, IDisposable
{
    /// <summary>
    /// Set to false by the parity tests to force the XmlReader path.
    /// </summary>
    internal bool _disableFastXlsxReader;

    /// <summary>
    /// Set to true by the parity tests to force the XmlReader shared-strings path.
    /// </summary>
    internal bool _disableFastSharedStringsReader;

    /// <summary>True when the current workbook's shared strings were read by the byte scanner.</summary>
    internal bool _fastSharedStringsUsed;

    private static readonly System.Text.RegularExpressions.Regex XstringRegex =
        new(@"_x([0-9A-Fa-f]{4})_", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>
    /// Decodes ST_Xstring escapes (<c>_xHHHH_</c>) that Excel writes in shared and inline strings,
    /// for example CR as <c>_x000D_</c>. XML line-end normalization is already done by XmlReader.
    /// </summary>
    private static string DecodeXstring(string value)
    {
        if (value is null || value.IndexOf('_') < 0)
        {
            return value!;
        }
        return XstringRegex.Replace(value, match => ((char)Convert.ToInt32(match.Groups[1].Value, 16)).ToString());
    }

    private ZipArchive _xlsxArchive;
    private readonly Dictionary<string, string> _worksheetIdToName = [];
    private readonly Dictionary<string, string> _worksheetNameToId = [];
    private readonly Dictionary<string, string> _worksheetIdToLocation = [];
    private Dictionary<int, string> _pivotCacheIdToRid;
    private Dictionary<string, string> _pivotCacheRidToLocation;
    //private Dictionary<int, string> _worksheetSheetIdToId = new Dictionary<int, string>();

    private string[] _sharedStringArray;
    private StyleInfo[] _stylesCellXfsArray;

    // Shared-formula masters for the current sheet: si -> (text without '=', master column, master row).
    private Dictionary<string, (string Text, int Column, int Row)>? _sharedFormulas;

    /// <summary>
    /// Resolves the formula text for one cell in formulas mode. Returns the text
    /// without the leading <c>=</c>, expanding shared-formula followers against
    /// their master, or <c>null</c> when the cell carries no readable formula
    /// (data-table anchors, unknown shared masters) and the cached value applies.
    /// </summary>
    private string? ResolveFormulaText(string? text, string? formulaType, string? sharedIndex, int column, int row)
    {
        if (formulaType == "dataTable")
            return null;
        if (formulaType != "shared")
            return string.IsNullOrEmpty(text) ? null : text;
        if (sharedIndex is null)
            return null;
        _sharedFormulas ??= new Dictionary<string, (string, int, int)>(StringComparer.Ordinal);
        if (!string.IsNullOrEmpty(text))
        {
            _sharedFormulas[sharedIndex] = (text, column, row);
            return text;
        }

        return _sharedFormulas.TryGetValue(sharedIndex, out var master)
            ? ReferenceShifter.Shift(master.Text, row - master.Row, column - master.Column)
            : null;
    }

    private readonly Dictionary<int, Type> _numberFormatsTypeDictionary = new Dictionary<int, Type>()
    {
        // to do
        {0,typeof(string)},
        {1,typeof(decimal?)},
        {2,typeof(decimal?)},
        {3,typeof(decimal?)},
        {4,typeof(decimal?)},
        {5,typeof(decimal?)},
        {6,typeof(decimal?)},
        {7,typeof(decimal?)},

        {9, typeof(decimal?)}, // 0%

        { 14,typeof(DateTime?)},
        { 15,typeof(DateTime?)},
        { 16,typeof(DateTime?)},
        { 17,typeof(DateTime?)},
        { 18,typeof(DateTime?)},
        { 19,typeof(DateTime?)},
        { 20,typeof(DateTime?)},
        { 21,typeof(DateTime?)},
        { 22,typeof(DateTime?)},

        { 44,typeof(decimal?)}
    };

    /// <summary>
    /// True when the first section of an Excel number-format code holds a date or time token.
    /// Quoted text, escaped characters and [bracketed] blocks (colour, locale) are skipped, so custom
    /// formats such as <c>yyyy-mm-dd</c> or <c>[$-415]d mmmm yyyy</c> are recognised without a fixed list.
    /// </summary>
    internal static bool IsDateFormatCode(string? formatCode)
    {
        if (string.IsNullOrEmpty(formatCode))
        {
            return false;
        }

        bool hasDateToken = false;
        for (int i = 0; i < formatCode.Length; i++)
        {
            char c = formatCode[i];
            switch (c)
            {
                case '"':
                    i = formatCode.IndexOf('"', i + 1);
                    if (i < 0) return hasDateToken;
                    break;
                case '\\':
                    i++;
                    break;
                case '[':
                    i = formatCode.IndexOf(']', i + 1);
                    if (i < 0) return hasDateToken;
                    break;
                case ';':
                    return hasDateToken;
                case 'y' or 'Y' or 'd' or 'D' or 'm' or 'M' or 'h' or 'H' or 's' or 'S':
                    hasDateToken = true;
                    break;
            }
        }
        return hasDateToken;
    }

    private bool _uses1904DateSystem;
    private string _sharedStringsLocation = null;
    private string _stylesLocation = null;
    //private string _themeLocation = null;
    private int _uniqueStringCount = -1;
    //private int _stringCount = -1;

    private Modes _mode = Modes.xlsx;
    enum Modes
    {
        xlsx, xlsb
    }

    private static readonly string _openXmlInfoString = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private static readonly Dictionary<string, int> _letterToColumnNum = new Dictionary<string, int>();
    static XlsxOrXlsbReadOrEdit()
    {
        for (int i = 0; i < XlsxWriter._letters.Length; i++)
        {
            _letterToColumnNum[XlsxWriter._letters[i]] = i;
        }
    }
    public override void Dispose()
    {
        _xmlReader?.Dispose();
        _sheetStream?.Dispose();
        _biffReader?.Dispose();
        _xlsxArchive?.Dispose();
    }

    private void OpenXlsx(string path, bool readSharedStrings = true, bool updateMode = false)
    {
        _mode = Modes.xlsx;
        if (updateMode)
        {
            var updateStream = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            try
            {
                _xlsxArchive = new ZipArchive(updateStream, ZipArchiveMode.Update);
            }
            catch
            {
                updateStream.Dispose();
                throw;
            }
        }
        else
        {
            // Read-only, shared access: the previous FileMode.Open overload requested ReadWrite
            // and FileShare.None, which failed on read-only files and blocked concurrent readers.
            var readStream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, bufferSize: 64 * 1024);
            try
            {
                _xlsxArchive = new ZipArchive(readStream, ZipArchiveMode.Read);
            }
            catch
            {
                // ZipArchive reads the central directory eagerly enough that a
                // corrupt package can fail here; do not leak the file stream.
                readStream.Dispose();
                throw;
            }
        }

        OpenXlsxArchive(readSharedStrings);
    }

    private void OpenXlsxArchive(bool readSharedStrings)
    {
        _uses1904DateSystem = false;
        _fastSharedStringsUsed = false;
        var e1 = _xlsxArchive.GetEntry("xl/workbook.xml");
        using (var str = e1.Open())
        {
            using var reader = XmlReader.Create(str);
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Whitespace)
                {
                    continue;
                }

                if (reader.LocalName == "workbookPr")
                {
                    string? date1904 = reader.GetAttribute("date1904");
                    _uses1904DateSystem = string.Equals(date1904, "1", StringComparison.Ordinal)
                        || string.Equals(date1904, "true", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(date1904, "on", StringComparison.OrdinalIgnoreCase);
                }
                else if (reader.Name == "sheet")
                {
                    string name = reader.GetAttribute("name");
                    string rId = reader.GetAttribute("r:id");
                    _worksheetIdToName[rId] = name;
                    _worksheetNameToId[name] = rId;
                }
                else if (reader.Name == "pivotCache")
                {
                    _pivotCacheIdToRid ??= new Dictionary<int, string>();

                    if (!int.TryParse(reader.GetAttribute("cacheId"), out int cacheId))
                    {
                        throw new Exception("getting pivot table cache error");
                    }

                    string rId = reader.GetAttribute("r:id");
                    _pivotCacheIdToRid[cacheId] = rId;
                }
            }
        }

        _resultCount = _worksheetIdToName.Count;
        FillRels("xml");

        if (_stylesLocation != null)
        {
            FillStyles();
        }
        if (readSharedStrings && _sharedStringsLocation != null)
        {
            FillSharedStrings();
        }
    }

    private void OpenXlsb(string path, bool readSharedStrings = true)
    {
        _mode = Modes.xlsb;
        var readStream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, bufferSize: 64 * 1024);
        try
        {
            _xlsxArchive = new ZipArchive(readStream, ZipArchiveMode.Read);
        }
        catch
        {
            readStream.Dispose();
            throw;
        }

        OpenXlsbArchive(readSharedStrings);
    }

    private void OpenXlsbArchive(bool readSharedStrings)
    {
        _xlsbFormulaContext = null;
        _uses1904DateSystem = false;
        _fastSharedStringsUsed = false;
        var e1 = _xlsxArchive.GetEntry("xl/workbook.bin");

        BiffReaderWriter reader;
        Stream? str = null;
        if (UseMemoryStreamInXlsb)
        {
            reader = CreateMemoryBiffReader(e1);
        }
        else
        {
            str = new BufferedStream(e1.Open());
            reader = new BiffReaderWriter(str);
        }

        try
        {
            while (reader.ReadWorkbook())
            {
                if (reader._isSheet == true)
                {
                    string name = reader._workbookName;
                    string rId = reader._recId;
                    _worksheetIdToName[rId] = name;
                    _worksheetNameToId[name] = rId;
                }
            }
        }
        finally
        {
            reader.Dispose();
        }
        _uses1904DateSystem = reader._uses1904DateSystem;

        _resultCount = _worksheetIdToName.Count;

        FillRels("bin");


        if (_stylesLocation != null)
        {
            FillBinStyles();
        }

        if (readSharedStrings && _sharedStringsLocation != null)
        {
            FillBinSharedStrings();
        }

    }
    /// <summary>
    /// Initialize file to read (detection xlsx/xlsb by extension)
    /// </summary>
    /// <param name="path"></param>
    /// <param name="readSharedStrings"></param>
    /// <param name="updateMode"></param>
    public override void Open(string path, bool readSharedStrings = true, bool updateMode = false, Encoding? encoding = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        if (path.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
            || path.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
        {
            // Remote read (Faza 4): download the package and open it from
            // memory. Remote workbooks are read-only.
            if (updateMode)
                throw new NotSupportedException("Remote (http/https) workbooks cannot be opened for update.");
            byte[] bytes;
            using (var client = new System.Net.Http.HttpClient())
            using (var response = client.GetAsync(path).GetAwaiter().GetResult())
            {
                response.EnsureSuccessStatusCode();
                bytes = response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
            }
            Open(new MemoryStream(bytes, writable: false), readSharedStrings, updateMode: false, encoding);
            return;
        }

        if (path.EndsWith("xlsb", StringComparison.OrdinalIgnoreCase))
        {
            _mode = Modes.xlsb;
            OpenXlsb(path, readSharedStrings);
        }
        else
        {
            _mode = Modes.xlsx;
            OpenXlsx(path, readSharedStrings, updateMode);
        }
    }

    /// <summary>
    /// Initializes the reader from a seekable stream containing an XLSX or XLSB workbook.
    /// The format is detected from the package entries (<c>xl/workbook.bin</c> or
    /// <c>xl/workbook.xml</c>). The reader takes ownership of the stream and disposes it
    /// together with the archive.
    /// </summary>
    /// <param name="stream">Seekable stream with the workbook bytes.</param>
    /// <param name="readSharedStrings">If false, the shared-string table is not loaded.</param>
    /// <param name="updateMode">If true, the package is opened for update; the stream must be writable.</param>
    /// <param name="encoding">Reserved for compatibility with the path overload.</param>
    public void Open(Stream stream, bool readSharedStrings = true, bool updateMode = false, Encoding? encoding = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The stream must be readable.", nameof(stream));
        if (!stream.CanSeek) throw new ArgumentException("The stream must be seekable.", nameof(stream));
        if (updateMode && !stream.CanWrite) throw new ArgumentException("Update mode requires a writable stream.", nameof(stream));

        var archive = new ZipArchive(stream, updateMode ? ZipArchiveMode.Update : ZipArchiveMode.Read, leaveOpen: false);
        try
        {
            if (archive.GetEntry("xl/workbook.bin") is not null)
            {
                _xlsxArchive = archive;
                _mode = Modes.xlsb;
                OpenXlsbArchive(readSharedStrings);
            }
            else if (archive.GetEntry("xl/workbook.xml") is not null)
            {
                _xlsxArchive = archive;
                _mode = Modes.xlsx;
                OpenXlsxArchive(readSharedStrings);
            }
            else
            {
                throw new InvalidDataException("The stream is not an XLSX or XLSB workbook.");
            }
        }
        catch
        {
            archive.Dispose();
            _xlsxArchive = null!;
            throw;
        }
    }

    private void FillRels(string xmlOrBin)
    {
        var e2 = _xlsxArchive.GetEntry($"xl/_rels/workbook.{xmlOrBin}.rels");
        using var str = e2.Open();
        using var reader = XmlReader.Create(str);
        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Whitespace)
            {
                continue;
            }

            if (reader.Name == "Relationship")
            {
                string target = reader.GetAttribute("Target");
                // Strict Open XML uses the purl.oclc.org relationship URIs;
                // normalize them to the transitional spellings compared below.
                string type = (reader.GetAttribute("Type") ?? string.Empty).Replace(
                    "http://purl.oclc.org/ooxml/officeDocument/relationships/",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
                    StringComparison.Ordinal);
                string rId = reader.GetAttribute("Id");

                if (type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet")
                {
                    _worksheetIdToLocation[rId] = target;
                }
                else if (type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition")
                {
                    _pivotCacheRidToLocation ??= new Dictionary<string, string>();
                    _pivotCacheRidToLocation[rId] = target;
                }
                else if (type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings")
                {
                    _sharedStringsLocation = target;
                }
                else if (type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles")
                {
                    _stylesLocation = target;
                }
                //else if (type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
                //{
                //    _themeLocation = target;
                //}

            }
        }
    }

    /// <summary>
    /// xlsb read strategy, true = More RAM needed but faster
    /// </summary>
    public bool UseMemoryStreamInXlsb = true;
    private const int MaxPooledEntryLength = 64 * 1024 * 1024;

    /// <summary>
    /// Opens an XLSB part for the in-memory reader, borrowing the decompression buffer from
    /// <see cref="ArrayPool{T}.Shared"/> for ordinary parts. The reader returns it on Dispose.
    /// Very large parts keep a dedicated allocation so a single workbook cannot pin a huge
    /// pooled buffer in the process.
    /// </summary>
    private static BiffReaderWriter CreateMemoryBiffReader(ZipArchiveEntry entry)
    {
        long length = entry.Length;
        if (length > MaxPooledEntryLength)
        {
            return new BiffReaderWriter(ReadEntryToBytes(entry.Open(), length));
        }

        int intLength = (int)length;
        byte[] data = ReadEntryToBytesPooled(entry.Open(), intLength);
        return new BiffReaderWriter(data, intLength, returnDataToPool: true);
    }

    private static byte[] ReadEntryToBytesPooled(Stream streamToRead, int length)
    {
        byte[]? byteArray = null;
        try
        {
            byteArray = ArrayPool<byte>.Shared.Rent(length);
            int bytesRead = 0;
            int toRead = 65_536;
            while (true)
            {
                if (length - bytesRead < toRead)
                {
                    toRead = length - bytesRead;
                }

                int pos = streamToRead.Read(byteArray, bytesRead, toRead);
                bytesRead += pos;
                if (pos == 0)
                {
                    break;
                }
            }
            if (bytesRead < length)
            {
                Array.Clear(byteArray, bytesRead, length - bytesRead);
            }
            return byteArray;
        }
        catch
        {
            if (byteArray is not null)
            {
                ArrayPool<byte>.Shared.Return(byteArray);
            }
            throw;
        }
        finally
        {
            streamToRead.Dispose();
        }
    }

    private static byte[] ReadEntryToBytes(Stream streamToRead, long length)
    {
        byte[] byteArray = new byte[length];
        int bytesRead = 0;
        int toRead = 65_536;
        try
        {
            while (true)
            {
                if (length - bytesRead < toRead)
                {
                    toRead = (int)length - bytesRead;
                }

                int pos = streamToRead.Read(byteArray, bytesRead, toRead);
                bytesRead += pos;
                if (pos == 0)
                {
                    break;
                }
            }
            return byteArray;
        }
        finally
        {
            streamToRead.Dispose();
        }
    }

    private string SharedStringAt(int index)
    {
        if (_sharedStringArray is null || (uint)index >= (uint)_sharedStringArray.Length)
            throw new InvalidDataException($"Shared string index {index} is out of range.");
        return _sharedStringArray[index];
    }

    public void FillSharedStrings()
    {
        if (_sharedStringsLocation == null)
        {
            throw new Exception("no shared strings found");
        }

        _fastSharedStringsUsed = false;
        var sharedstringsEntry = _xlsxArchive.GetEntry($@"xl/{_sharedStringsLocation}");

        // The byte scanner handles plain and rich-text items without building an XML reader
        // for each string. Anything it cannot reproduce exactly falls back to XmlReader below.
        long sharedStringsByteLength = sharedstringsEntry.Length;
        if (!_disableFastSharedStringsReader
            && sharedStringsByteLength > 0
            && sharedStringsByteLength <= MaxSharedStringsBytes)
        {
            int sharedStringsLength = (int)sharedStringsByteLength;
            byte[]? data = TryReadEntryBytes(sharedstringsEntry, sharedStringsLength);
            if (data is not null)
            {
                try
                {
                    if (TryReadSharedStringsFast(data.AsSpan(0, sharedStringsLength), out string[]? fastStrings))
                    {
                        _sharedStringArray = fastStrings!;
                        _uniqueStringCount = fastStrings!.Length;
                        _fastSharedStringsUsed = true;
                        return;
                    }
                }
                finally
                {
                    ArrayPool<byte>.Shared.Return(data);
                }
            }
        }

        Stream str = sharedstringsEntry.Open();
        //Stream str = getMemoryStream(sharedstringsEntry.Open(), sharedstringsEntry.Length);

        try
        {
            var xmlSettings = new XmlReaderSettings
            {
                IgnoreComments = true,
                IgnoreWhitespace = true,
                NameTable = new SharedStringsNameTable(),
                //CheckCharacters = false,
                //ValidationType = ValidationType.None,
                //ValidationFlags = System.Xml.Schema.XmlSchemaValidationFlags.None
            };
            using var reader = XmlReader.Create(str, xmlSettings);
            reader.Read();
            if (reader.IsStartElement("sst", _openXmlInfoString))
            {
                string unqCnt = reader.GetAttribute("uniqueCount");
                if (unqCnt != null)
                {
                    _ = int.TryParse(unqCnt, out _uniqueStringCount);
                }

                string cnt = reader.GetAttribute("count");
            }
            else
            {
                throw new Exception("not openXml 2006 format!");
            }

            // The declared count is only a capacity hint: damaged files lie about it, and a
            // zero or negative value must not make the first item fail with an empty array.
            int capacity = _uniqueStringCount > 0
                ? Math.Min(_uniqueStringCount, MaxSharedStringsInitialCapacity)
                : 1024;
            var strings = new List<string>(capacity);

            while (reader.Read())
            {
                if (reader.IsStartElement("si"))
                {
                    strings.Add(DecodeXstring(ReadSharedStringItem(reader)));
                }
            }

            _sharedStringArray = strings.ToArray();
            _uniqueStringCount = _sharedStringArray.Length;
        }
        finally
        {
            str.Dispose();
        }
    }

    /// <summary>
    /// Reads one &lt;si&gt; item. Rich runs are concatenated (their text is the cell's text),
    /// while phonetic guides (&lt;rPh&gt;) are metadata and stay out. The reader is left on the
    /// matching &lt;/si&gt; end element.
    /// </summary>
    private static string ReadSharedStringItem(XmlReader reader)
    {
        if (reader.IsEmptyElement)
        {
            return string.Empty;
        }

        int itemDepth = reader.Depth;
        StringBuilder? builder = null;
        bool advance = true;
        while (true)
        {
            if (advance && !reader.Read())
            {
                break;
            }
            advance = true;

            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == itemDepth)
            {
                break;
            }
            if (reader.NodeType != XmlNodeType.Element)
            {
                continue;
            }

            if (reader.LocalName == "t")
            {
                // ReadElementContentAsString applies entity/line-end decoding and xml:space.
                (builder ??= new StringBuilder()).Append(reader.ReadElementContentAsString());
                advance = false;
            }
            else if (reader.LocalName == "rPh")
            {
                reader.Skip();
                advance = false;
            }
        }

        return builder?.ToString() ?? string.Empty;
    }

    private static byte[]? TryReadEntryBytes(ZipArchiveEntry entry, int length)
    {
        // Rent instead of allocating: a shared-strings part is often several megabytes, and
        // keeping the temporary decompression buffer off the large-object heap avoids an
        // extra LOH allocation and its gen2 pressure on every open of a text-heavy workbook.
        byte[] buffer = ArrayPool<byte>.Shared.Rent(length);
        try
        {
            using Stream stream = entry.Open();
            int read = 0;
            while (read < length)
            {
                int chunk = Math.Min(65536, length - read);
                int count = stream.Read(buffer, read, chunk);
                if (count <= 0)
                {
                    ArrayPool<byte>.Shared.Return(buffer);
                    return null;
                }
                read += count;
            }

            // The central directory length is a claim; do not accept a truncated/expanded part
            // as a successful fast read, because the fallback would then silently lose data.
            if (stream.ReadByte() >= 0)
            {
                ArrayPool<byte>.Shared.Return(buffer);
                return null;
            }
        }
        catch
        {
            ArrayPool<byte>.Shared.Return(buffer);
            throw;
        }

        return buffer;
    }

    public void FillBinSharedStrings()
    {
        if (_sharedStringsLocation == null)
        {
            throw new Exception("no shared strings found");
        }

        var sharedstringsEntry = _xlsxArchive.GetEntry($@"xl/{_sharedStringsLocation}");

        BiffReaderWriter reader;
        Stream? str = null;
        if (UseMemoryStreamInXlsb)
        {
            reader = CreateMemoryBiffReader(sharedstringsEntry);
        }
        else
        {
            str = new BufferedStream(sharedstringsEntry.Open());
            reader = new BiffReaderWriter(str);
        }

        try
        {
            int stringNum = 0;

            reader.ReadSharedStrings();
            if (_sharedStringArray == null && reader._sharedStringUniqueCount != 0
                && reader._sharedStringUniqueCount <= 1_048_576)
            {
                _sharedStringArray = new string[reader._sharedStringUniqueCount];
            }
            else
            {
                _sharedStringArray = new string[1024];
            }

            while (reader.ReadSharedStrings())
            {
                string vall = reader._sharedStringValue;
                if (vall != null)
                {
                    //_sharedStringList.Add(vall);
                    if (stringNum >= _sharedStringArray.Length)
                    {
                        Array.Resize(ref _sharedStringArray, 2 * _sharedStringArray.Length);
                    }
                    _sharedStringArray[stringNum++] = vall;
                }
            }
            if (stringNum != _sharedStringArray.Length)
            {
                Array.Resize(ref _sharedStringArray, stringNum);
            }

        }
        finally
        {
            reader.Dispose();
        }

    }

    private void FillStyles()
    {
        var _stylesCellXfs = new List<StyleInfo>();

        var e = _xlsxArchive.GetEntry($"xl/{_stylesLocation}");
        using (var str = e.Open())
        {
            using var reader = XmlReader.Create(str);
            reader.Read();
            while (!reader.EOF)
            {
                if (reader.IsStartElement("cellXfs"))
                {
                    reader.Read();
                    while (!reader.EOF)
                    {
                        if (reader.IsStartElement("xf"))
                        {
                            _ = int.TryParse(reader.GetAttribute("xfId"), out var xfId);
                            _ = int.TryParse(reader.GetAttribute("numFmtId"), out var numFmtId);
                            _stylesCellXfs.Add(new StyleInfo() { XfId = xfId, NumFmtId = numFmtId/*, ApplyNumberFormat = applyNumberFormat*/ });
                            reader.Skip();
                        }
                        else
                        {
                            break;
                        }
                    }
                }
                else if (reader.IsStartElement("numFmts"))
                {
                    reader.Read();
                    while (!reader.EOF)
                    {
                        if (reader.IsStartElement("numFmt"))
                        {
                            string? formatCode = reader.GetAttribute("formatCode");
                            _ = int.TryParse(reader.GetAttribute("numFmtId"), out var numFmtId);

                            if (!_numberFormatsTypeDictionary.TryGetValue(numFmtId, out var type))
                            {
                                if (IsDateFormatCode(formatCode))
                                {
                                    type = typeof(DateTime?);
                                }
                                else
                                {
                                    type = typeof(string);
                                }
                                _numberFormatsTypeDictionary[numFmtId] = type;
                            }
                            else
                            {
                                _numberFormatsTypeDictionary[numFmtId] = type;
                            }
                            reader.Skip();
                        }
                        else
                        {
                            break;
                        }
                    }
                }
                if (reader.Depth > 0)
                {
                    reader.Skip();
                }
                else
                {
                    reader.Read();
                }
            }
        }
        _stylesCellXfsArray = _stylesCellXfs.ToArray();
        BuildFastDateStyles();
    }

    private void FillBinStyles()
    {
        var _stylesCellXfs = new List<StyleInfo>();

        var e = _xlsxArchive.GetEntry($"xl/{_stylesLocation}");
        using (var str = e.Open())
        {
            bool stylesFirstTime = true;
            bool formatFirstTime = true;

            using var reader = new BiffReaderWriter(str);
            while (reader.ReadStyles())
            {
                if (reader._inCellXf)
                {
                    if (stylesFirstTime)
                    {
                        reader.ReadStyles();
                        stylesFirstTime = false;
                    }
                    int numFmtId = reader._numberFormatIndex;
                    int xfId = reader._parentCellStyleXf;
                    _stylesCellXfs.Add(new StyleInfo() { XfId = xfId, NumFmtId = numFmtId });
                    //reader.ReadStyles();
                }
                else if (reader._inNumberFormat)
                {
                    if (formatFirstTime)
                    {
                        reader.ReadStyles();
                        formatFirstTime = false;
                    }

                    string formatCode = reader._formatString;
                    int numFmtId = reader._format;

                    if (!_numberFormatsTypeDictionary.TryGetValue(numFmtId, out var type))
                    {
                        if (IsDateFormatCode(formatCode))
                        {
                            type = typeof(DateTime?);
                        }
                        else
                        {
                            type = typeof(string);
                        }
                        _numberFormatsTypeDictionary[numFmtId] = type;
                    }
                    //reader.ReadStyles();
                }
            }
        }
        _stylesCellXfsArray = _stylesCellXfs.ToArray();
        BuildFastDateStyles();
    }

    public override string[] GetSheetNames()
    {
        return _worksheetIdToName.Values.ToArray();
    }

    private static readonly char[] _digits = { '0', '1', '2', '3', '4', '5', '6', '7', '8', '9' };

    private string _actualSheetDimensions = null;

    private Stream _sheetStream;
    private XmlReader? _xmlReader;
    private BiffReaderWriter _biffReader;
    private ZipArchiveEntry _sheetEntry;
    private XlsbFormulaContext? _xlsbFormulaContext;
    private readonly Dictionary<int, byte[]> _xlsbRowFormulas = new();

    /// <summary>
    /// True once <see cref="InitSheetXlsxReader"/> has prepared the current part. This is deliberately
    /// separate from <see cref="_isFirstRow"/>: the fast scanner can hand the remainder of a sheet to
    /// XmlReader before any row was read, and re-initialising there would restart the scan and recurse
    /// until the stack overflows.
    /// </summary>
    private bool _xlsxSheetReaderInitialized;

    private int _prevRowNum = -1;
    private bool _isFirstRow = true;
    private int _columnsCntFromFirstRow = -1;
    // Width (in columns) of the row being read. A row can be wider than the first row.
    private int _rowWidth;
    private int _numberOfFirstColumnWithData = -1;
    private int _numberOfLastColumnWithData = -1;
    private int _colNum = -1;
    private int _prevColNum = -1;
    private int _howManyEmptyRow = -1;
    private int _emptyRowCnt = -1;
    private bool _success = false;
    private int _len = 0;
    private int _rowNum = 0;
    private bool _returnValue = true;

    private void SheetPreInitialize()
    {
        _prevRowNum = -1;
        //isFirstRow = true;
        _columnsCntFromFirstRow = -1;
        _numberOfFirstColumnWithData = -1;
        _numberOfLastColumnWithData = -1;
        _colNum = -1;
        _prevColNum = -1;
        _howManyEmptyRow = -1;
        _emptyRowCnt = -1;
        _success = false;
        _len = 0;
        _rowNum = 0;
        _returnValue = true;
        innerRow = new FieldInfo[4096];
        _sheetEntry = GetArchiverEntry(ActualSheetName);

        // Fast-scanner state belongs to the previous entry's deflate stream; the old reader
        // state is abandoned here (its stream is disposed by the caller paths).
        _xlsxSheetReaderInitialized = false;
        _fastActive = false;
        _fastRowHeaderPending = false;
        _fastPos = 0;
        _fastLen = 0;
        _fastEof = false;
        _fastValidated = 0;
        _fastInvalidUtf8 = false;
        _fastValidateUtf8 = false;
        _fastXlsxReaderUsed = false;
        _fastRowsParsed = 0;
        _fastRowsFallback = 0;
        _fastConsecutiveFallbacks = 0;
        _fastSheetDataPreservesWhitespace = false;
        _fastRowPreservesWhitespace = false;
    }
    private void InitSheetXlsxReader()
    {
        SheetPreInitialize();
        // Mark the part as prepared before touching the stream: if anything below throws or the
        // stream turns out to be empty, ReadXlsx must not call back into this method.
        _xlsxSheetReaderInitialized = true;
        // XmlTextReaderImpl has its own buffer and reads ahead; wrapping the deflate stream in
        // BufferedStream only adds an extra copy of every byte (measurably slower on large sheets).
        _sheetStream = _sheetEntry.Open();

        if (!_disableFastXlsxReader)
        {
            if (TryInitFastSheetReader())
            {
                return;
            }

            // The probe consumed some bytes; re-open the entry so XmlReader sees the whole part.
            _sheetStream.Dispose();
            _sheetStream = _sheetEntry.Open();
        }

        var xmlSettings = new XmlReaderSettings
        {
            IgnoreComments = true,
            IgnoreWhitespace = true,
            NameTable = new SheetNameTable(),
            //CheckCharacters = false,
            //ValidationType = ValidationType.None,
            //ValidationFlags = System.Xml.Schema.XmlSchemaValidationFlags.None
        };

        _xmlReader = XmlReader.Create(_sheetStream, xmlSettings);
        _xmlReader.Read();
        while (!_xmlReader.EOF)
        {
            if (_xmlReader.IsStartElement("sheetData"))
            {
                _prevRowNum = -1;
                return;
            }
            else if (_xmlReader.IsStartElement("dimension"))
            {
                _actualSheetDimensions = _xmlReader.GetAttribute("ref");
                _xmlReader.Skip();
            }
            else if (_xmlReader.Depth == 0)
            {
                _xmlReader.Read();
            }
            else
            {
                _xmlReader.Skip();
            }
        }
    }

    private bool ReadXlsx()
    {
        if (!_xlsxSheetReaderInitialized)
        {
            InitSheetXlsxReader();
        }
        if (_fastActive)
        {
            return ReadXlsxFast();
        }
        if (_emptyRowCnt < _howManyEmptyRow)
        {
            _emptyRowCnt++;
            _prevRowNum++;
            return true;
        }

        if (_emptyRowCnt == -1)
        {
            // An empty row (<row/>) leaves the reader on the next row's start element;
            // ReadToFollowing would advance past it, losing that row.
            bool alreadyOnRow = _xmlReader!.NodeType == XmlNodeType.Element && _xmlReader.Name == "row";
            if (!alreadyOnRow && !_xmlReader.ReadToFollowing("row"))
            {
                _xmlReader.Dispose();
                _sheetStream.Dispose();
                _xlsxSheetReaderInitialized = false;
                _isFirstRow = true; // RESET
                return false;
            }

            _success = _xmlReader.MoveToAttribute("r");
            if (_success)
            {
                _len = _xmlReader.ReadValueChunk(_buffer, 0, _buffer.Length);
                _rowNum = ParseToUnsignedIntFromBuffer(_buffer, _len);
            }
            else
            {
                // If "r" attribute is missing, increment from previous row (the first row is row 1)
                _rowNum = _prevRowNum < 1 ? 1 : _prevRowNum + 1;
            }
        }
        _howManyEmptyRow = -1;
        _emptyRowCnt = -1;

        //empty row/s
        if (_prevRowNum != -1 && _rowNum > _prevRowNum + 1)
        {
            for (int i = 0; i < innerRow.Length; i++)
            {
                innerRow[i].type = ExcelDataType.Null;
            }
            _howManyEmptyRow = _rowNum - _prevRowNum - 1;
            _prevRowNum++;
            _emptyRowCnt = 1;
            return true;
        }

        _prevRowNum = _rowNum;
        
        // Clear innerRow for the new row - set all cells to Null
        for (int i = 0; i < innerRow.Length; i++)
        {
            innerRow[i].type = ExcelDataType.Null;
        }

        _prevColNum = -1;
        _rowWidth = 0;
        ReadCellsFromXml(_xmlReader);

        if (_isFirstRow)
        {
            _isFirstRow = false;
            _columnsCntFromFirstRow = _numberOfLastColumnWithData - _numberOfFirstColumnWithData + 1;
            Array.Resize<FieldInfo>(ref innerRow, _columnsCntFromFirstRow);
            FieldCount = _columnsCntFromFirstRow;
        }
        if (_rowWidth > FieldCount)
        {
            FieldCount = _rowWidth;
        }
        return true;
    }

    /// <summary>
    /// Parses the cells of the row the reader is positioned on into <see cref="innerRow"/>.
    /// Shared by the regular XmlReader path and the per-row fallback of the fast scanner.
    /// </summary>
    private void ReadCellsFromXml(XmlReader xmlReader)
    {
        int cellIndex = 0; // Track cell position sequentially
        while (xmlReader.Read() && xmlReader.IsStartElement("c"))
        {
            // Try to get "r" attribute for column position
            bool hasRAttribute = xmlReader.MoveToAttribute("r");

            if (hasRAttribute)
            {
                _len = ReadValueChunkSafe(xmlReader);
                _colNum = -1;

                // Fast path for most common references like "A12", "B3", etc.
                if (_len > 1)
                {
                    int v = _buffer[0] - 'A';
                    if ((uint)v < 26u && (uint)(_buffer[1] - '0') <= 9u)
                    {
                        _colNum = v;
                    }
                }

                if (_colNum == -1)
                {
                    //Sylvan
                    for (int j = 0; j < _len; j++)
                    {
                        char c = _buffer[j];
                        if (c < 'A' || c > 'Z')
                        {
                            break;
                        }
                        int v = c - 'A';
                        if ((uint)v < 26u)
                        {
                            _colNum = ((_colNum + 1) * 26) + v;
                        }
                    }
                }
            }
            else
            {
                // If no "r" attribute, use sequential position
                _colNum = cellIndex;
            }
            // The next cell without an r attribute continues after this column,
            // even when this cell jumped ahead via an explicit reference.
            cellIndex = _colNum + 1;

            EnsureColumnBase(_colNum);
            if (_isFirstRow && _numberOfLastColumnWithData < _colNum)
            {
                _numberOfLastColumnWithData = _colNum;
            }

            int _tmpLen = ResizeRowIfNeeded();
            _rowWidth = Math.Max(_rowWidth, _tmpLen + 1);
            ref FieldInfo valueX = ref innerRow[_tmpLen];

            bool isEmptyElement = xmlReader.IsEmptyElement;
            if (!isEmptyElement)
            {
                char sstMark = '\0';
                int sstLen = 0;
                int styleId = -1;

                // "s" and "t" are looked up by name rather than by walking forward from "r":
                // Excel writes r, s, t in that order, but other writers do not, and a cell with
                // the type before the reference would silently be read as a number.
                if (xmlReader.MoveToAttribute("s"))
                {
                    _len = ReadValueChunkSafe(xmlReader);
                    styleId = ParseToUnsignedIntFromBuffer(_buffer, _len);
                }

                if (xmlReader.MoveToAttribute("t"))
                {
                    sstLen = ReadValueChunkSafe(xmlReader);
                    sstMark = sstLen > 0 ? _buffer[0] : '\0';
                }

                xmlReader.MoveToElement();
                if (ReturnFormulas && !(sstMark == 'i' && sstLen == 9))
                {
                    ReadFormulaCellFromXml(xmlReader, ref valueX, sstMark, styleId);
                }
                else if (sstMark == 'i' && sstLen == 9)
                {
                    if (xmlReader.ReadToDescendant("is"))
                    {
                        valueX.type = ExcelDataType.String;
                        valueX.strValue = DecodeXstring(ReadInlineStringText(xmlReader));
                    }
                    else
                    {
                        valueX.type = ExcelDataType.Null;
                    }
                }
                else if (xmlReader.ReadToDescendant("v"))
                {
                    xmlReader.Read();

                    if (sstMark == 's' && sstLen == 1) // 's' = string/sharedstring'b' = boolean, 'e' = error
                    {
                        _len = ReadValueChunkSafe(xmlReader);
                        valueX.type = ExcelDataType.String;
                        valueX.strValue = SharedStringAt((int)ParseToUnsignedIntFromBuffer(_buffer, _len));
                    }
                    else if (sstMark == 's' || sstMark == 'i' && sstLen == 9)  // InlineStr?
                    {
                        if (xmlReader.NodeType != XmlNodeType.EndElement || xmlReader.Name != "c")
                        {
                            //if (xmlReader.NodeType != XmlNodeType.Text)
                            //{ 
                            //    xmlReader.Read();
                            //}
                            valueX.type = ExcelDataType.String;
                            // t="str" (formula result) is also ST_Xstring, like shared and inline strings.
                            valueX.strValue = DecodeXstring(ReadContentAsStringSafe(xmlReader));
                        }
                        else
                        {
                            valueX.type = ExcelDataType.Null;
                        }
                        //valueX = _buffer.AsSpan(0, len).ToString();
                    }
                    else if (TreatAllColumnsAsText)
                    {
                        valueX.type = ExcelDataType.String;
                        valueX.strValue = ReadContentAsStringSafe(xmlReader);
                    }
                    else
                    {
                        _len = ReadValueChunkSafe(xmlReader);
                        if (sstMark == 'b') // 'b' = boolean, 'e' = error
                        {
                            valueX.type = ExcelDataType.Boolean;
                            //valueX.int32Value = (_buffer[0] - '0');
                            valueX.boolValue = _len > 0 && _buffer[0] == '1';
                        }
                        else if (sstMark == 'e') // 'b' = boolean, 'e' = error
                        {
                            valueX.type = ExcelDataType.String;
                            valueX.strValue = "error in cell";
                        }
                        else if (styleId != -1)
                        {
                            if (_fastDateStyles is not null && styleId >= 0 && styleId < _fastDateStyles.Length && _fastDateStyles[styleId]
                                && double.TryParse(_buffer.AsSpan(0, _len), NumberStyles.Float, provider: invariantCultureInfo, out double doubleDate)
                                //&& FastDoubleParser.TryParseDouble(_buffer.AsSpan(0, len), out double doubleDate)
                                )
                            {
                                valueX.type = ExcelDataType.DateTime;
                                valueX.dtValue = ConvertFromOADate(doubleDate);
                            }
                            else
                            {
                                if (ContainsDoubleMarks(_buffer, _len))
                                {
                                    valueX.type = ExcelDataType.Double;
                                    valueX.doubleValue = double.Parse(_buffer.AsSpan(0, _len), NumberStyles.Float, provider: invariantCultureInfo);
                                    //valueX.doubleValue = FastDoubleParser.ParseDouble(_buffer.AsSpan(0, len));
                                }
                                else
                                {
                                    valueX.type = ExcelDataType.Int64;
                                    valueX.int64Value = ParseToInt64FromBuffer(_buffer, _len);
                                }
                            }
                        }
                        else
                        {
                            if (ContainsDoubleMarks(_buffer, _len))
                            {
                                valueX.type = ExcelDataType.Double;
                                valueX.doubleValue = double.Parse(_buffer.AsSpan(0, _len), NumberStyles.Float, provider: invariantCultureInfo);
                                //valueX.doubleValue = FastDoubleParser.ParseDouble(_buffer.AsSpan(0, len));
                            }
                            else
                            {
                                valueX.type = ExcelDataType.Int64;
                                valueX.int64Value = ParseToInt64FromBuffer(_buffer, _len);
                            }
                        }
                    }
                }
                else
                {
                    valueX.type = ExcelDataType.Null;
                }
            }

            _prevColNum = _colNum;

            if (!isEmptyElement) // depth = ...
            {
                while (xmlReader.Depth > 3)
                {
                    //reader.Skip();
                    xmlReader.Read();
                }
            }
        }
    }

    /// <summary>
    /// Formulas-mode cell parse for the <see cref="XmlReader"/> path: walks the cell's
    /// children (<c>f</c>, <c>v</c>, <c>is</c>) keeping the formula alongside the cached
    /// value, and resolves shared formulas against their masters.
    /// </summary>
    private void ReadFormulaCellFromXml(XmlReader xmlReader, ref FieldInfo valueX, char sstMark, int styleId)
    {
        string? formulaText = null;
        string? formulaType = null;
        string? sharedIndex = null;
        string? valueText = null;
        string? inlineText = null;
        bool sawValue = false;
        bool sawFormulaElement = false;

        int cellDepth = xmlReader.Depth;
        while (xmlReader.Read())
        {
            if (xmlReader.Depth < cellDepth)
                break;
            if (xmlReader.Depth == cellDepth && xmlReader.NodeType == XmlNodeType.EndElement)
                break;
            if (xmlReader.NodeType != XmlNodeType.Element || xmlReader.Depth != cellDepth + 1)
                continue;

            if (xmlReader.LocalName == "f")
            {
                sawFormulaElement = true;
                // SheetNameTable only interns a few one/two-letter names, so
                // GetAttribute("si") misses by reference equality. Walk the
                // attributes and compare names by value instead.
                for (bool hasAttribute = xmlReader.MoveToFirstAttribute(); hasAttribute; hasAttribute = xmlReader.MoveToNextAttribute())
                {
                    if (xmlReader.Name == "t")
                        formulaType = xmlReader.Value;
                    else if (xmlReader.Name == "si")
                        sharedIndex = xmlReader.Value;
                }
                xmlReader.MoveToElement();
                formulaText = ReadElementDirectText(xmlReader);
            }
            else if (xmlReader.LocalName == "v")
            {
                sawValue = true;
                valueText = ReadElementDirectText(xmlReader);
            }
            else if (xmlReader.LocalName == "is")
            {
                inlineText = ReadInlineStringText(xmlReader);
            }
        }

        if (inlineText is not null)
        {
            valueX.type = ExcelDataType.String;
            valueX.strValue = DecodeXstring(inlineText);
            return;
        }

        // A plain <f> carries no t attribute; its presence is tracked separately.
        string? resolved = sawFormulaElement
            ? ResolveFormulaText(formulaText, formulaType, sharedIndex, _colNum, _prevRowNum)
            : null;
        if (resolved is not null)
        {
            valueX.type = ExcelDataType.Formula;
            valueX.strValue = "=" + DecodeXstring(resolved);
            return;
        }

        if (!sawValue || valueText is null)
        {
            valueX.type = ExcelDataType.Null;
            return;
        }

        if (sstMark == 's')
        {
            int index = int.TryParse(valueText, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) ? parsed : 0;
            valueX.type = ExcelDataType.String;
            valueX.strValue = SharedStringAt(index);
        }
        else if (sstMark == 'f')
        {
            valueX.type = ExcelDataType.String;
            valueX.strValue = DecodeXstring(valueText);
        }
        else if (TreatAllColumnsAsText)
        {
            valueX.type = ExcelDataType.String;
            valueX.strValue = valueText;
        }
        else if (sstMark == 'b')
        {
            valueX.type = ExcelDataType.Boolean;
            valueX.boolValue = valueText == "1";
        }
        else if (sstMark == 'e')
        {
            valueX.type = ExcelDataType.String;
            valueX.strValue = "error in cell";
        }
        else if (styleId != -1 && _fastDateStyles is not null && styleId < _fastDateStyles.Length
            && _fastDateStyles[styleId]
            && double.TryParse(valueText, NumberStyles.Float, CultureInfo.InvariantCulture, out double doubleDate))
        {
            valueX.type = ExcelDataType.DateTime;
            valueX.dtValue = ConvertFromOADate(doubleDate);
        }
        else if (valueText.IndexOfAny(['.', 'e', 'E']) >= 0
            && double.TryParse(valueText, NumberStyles.Float, CultureInfo.InvariantCulture, out double doubleValue))
        {
            valueX.type = ExcelDataType.Double;
            valueX.doubleValue = doubleValue;
        }
        else
        {
            valueX.type = ExcelDataType.Int64;
            valueX.int64Value = long.TryParse(valueText, NumberStyles.Integer, CultureInfo.InvariantCulture, out long longValue) ? longValue : 0;
        }
    }

    private static string ReadElementDirectText(XmlReader xmlReader)
    {
        if (xmlReader.IsEmptyElement)
            return string.Empty;
        int elementDepth = xmlReader.Depth;
        var builder = new System.Text.StringBuilder();
        while (xmlReader.Read())
        {
            if (xmlReader.NodeType == XmlNodeType.EndElement && xmlReader.Depth == elementDepth)
                break;
            if (xmlReader.Depth == elementDepth + 1
                && xmlReader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA
                    or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
            {
                builder.Append(xmlReader.Value);
            }
        }

        return builder.ToString();
    }

    /// <summary>
    /// Reads an attribute or text value into <see cref="_buffer"/>. Empty &lt;v/&gt; elements leave
    /// the reader on an element/end-element node, where <see cref="XmlReader.ReadValueChunk"/> throws.
    /// </summary>
    private int ReadValueChunkSafe(XmlReader xmlReader)
    {
        return xmlReader.NodeType switch
        {
            XmlNodeType.Attribute or XmlNodeType.Text or XmlNodeType.CDATA
                or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace
                => xmlReader.ReadValueChunk(_buffer, 0, _buffer.Length),
            _ => 0,
        };
    }

    private static string ReadContentAsStringSafe(XmlReader xmlReader)
    {
        return xmlReader.NodeType switch
        {
            XmlNodeType.Attribute or XmlNodeType.Text or XmlNodeType.CDATA
                or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace
                => xmlReader.ReadContentAsString(),
            _ => string.Empty,
        };
    }

    /// <summary>
    /// Concatenates the text of an &lt;is&gt; element (plain &lt;t&gt; or rich-text &lt;r&gt;&lt;t&gt; runs)
    /// and leaves the reader on the matching end element. Empty elements yield an empty string.
    /// </summary>
    private static string ReadInlineStringText(XmlReader xmlReader)
    {
        if (xmlReader.IsEmptyElement)
        {
            return string.Empty;
        }

        int elementDepth = xmlReader.Depth;
        var builder = new System.Text.StringBuilder();
        while (xmlReader.Read())
        {
            if (xmlReader.NodeType == XmlNodeType.EndElement && xmlReader.Depth == elementDepth)
            {
                break;
            }
            if (xmlReader.NodeType is XmlNodeType.Text or XmlNodeType.CDATA
                or XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace)
            {
                builder.Append(xmlReader.Value);
            }
        }
        return builder.ToString();
    }

    private DateTime ConvertFromOADate(double serial)
        => DateTime.FromOADate(_uses1904DateSystem ? serial + 1462d : serial);

    /// <summary>
    /// Keeps the row buffer's zero index on the first column that has appeared in the sheet so
    /// far. A later row can start left of that (a blank A1 followed by data in A2 is valid
    /// SpreadsheetML), so the cells already parsed for the current row are shifted right before
    /// the new column is written.
    /// </summary>
    private void EnsureColumnBase(int column)
    {
        if (column < 0)
        {
            return;
        }
        if (_numberOfFirstColumnWithData < 0)
        {
            _numberOfFirstColumnWithData = column;
            return;
        }
        if (column >= _numberOfFirstColumnWithData)
        {
            return;
        }

        int delta = _numberOfFirstColumnWithData - column;
        int used = Math.Min(_rowWidth, innerRow.Length);
        int needed = used + delta;
        if (needed > innerRow.Length)
        {
            Array.Resize(ref innerRow, needed);
        }
        if (used > 0)
        {
            Array.Copy(innerRow, 0, innerRow, delta, used);
        }
        for (int i = 0; i < delta; i++)
        {
            innerRow[i].type = ExcelDataType.Null;
        }

        _rowWidth = needed;
        _numberOfFirstColumnWithData = column;
    }

    private int ResizeRowIfNeeded()
    {
        int _tmpLen = _colNum - _numberOfFirstColumnWithData;
        if (_tmpLen < 0)
        {
            throw new InvalidDataException($"cell reference column {_colNum} is left of the row base");
        }
        if (_tmpLen >= innerRow.Length)
        {
            Array.Resize(ref innerRow, _tmpLen + 1);
        }
        return _tmpLen;
    }

    private void InitSheetXlsbReader()
    {
        SheetPreInitialize();
        if (_sheetEntry.Length >= int.MaxValue)
        {
            UseMemoryStreamInXlsb = false;
        }
        if (UseMemoryStreamInXlsb)
        {
            _biffReader = CreateMemoryBiffReader(_sheetEntry);
        }
        else
        {
            _sheetStream = new BufferedStream(_sheetEntry.Open(), 65_536);
            _biffReader = new BiffReaderWriter(_sheetStream);
        }

        while (!_biffReader._readCell) //read to cell
        {
            if (!_biffReader.ReadWorksheet())
                break; // truncated sheet: no cell record before EOF
        }
        //prevColNum = colNum;
        _rowNum = _biffReader._rowIndex;
        _colNum = _biffReader._columnNum;
    }

    private bool ReadXlsb()
    {
        //fist time = initialize
        if (_isFirstRow)
        {
            InitSheetXlsbReader();
        }

        //last row is not complete
        if (!_isFirstRow && _colNum > _numberOfFirstColumnWithData)
        {
            // The row buffer was sized from the first row; a later sparse row can be wider.
            ResizeRowIfNeeded();
            for (int i = _numberOfFirstColumnWithData; i < _colNum; i++)
            {
                innerRow[i - _numberOfFirstColumnWithData].type = ExcelDataType.Null;
            }
        }
        //previous read = false
        if (!_returnValue)
        {
            _biffReader.Dispose();
            _sheetStream?.Dispose();
            _isFirstRow = true; // RESET
            return false;
        }

        //missing rows
        if (_prevRowNum != -1 && _rowNum > _prevRowNum + 1)
        {
            for (int i = 0; i < innerRow.Length; i++)
            {
                innerRow[i].type = ExcelDataType.Null;
            }
            _howManyEmptyRow = _rowNum - _prevRowNum - 1;
            _prevRowNum++;
            _emptyRowCnt = 1;
            return true;
        }
        int completedRow = _rowNum;
        _prevRowNum = _rowNum;

        // Clear innerRow for the new row - set all cells to Null
        for (int i = 0; i < innerRow.Length; i++)
        {
            innerRow[i].type = ExcelDataType.Null;
        }
        _xlsbRowFormulas.Clear();
        _rowWidth = 0;

        while (_rowNum == _prevRowNum && _returnValue)
        {
            if (_biffReader._readCell)
            {
                EnsureColumnBase(_colNum);

                //determine first row length
                if (_isFirstRow)
                {
                    _numberOfLastColumnWithData = _colNum;
                    _columnsCntFromFirstRow = _numberOfLastColumnWithData - _numberOfFirstColumnWithData + 1;
                    FieldCount = _columnsCntFromFirstRow;
                }

                int _tmpLen = ResizeRowIfNeeded();
                _rowWidth = Math.Max(_rowWidth, _tmpLen + 1);
                ref FieldInfo valueX = ref innerRow[_tmpLen];

                valueX.type = ExcelDataType.String;
                switch (_biffReader._cellType)
                {
                    case CellType.sharedString:
                        valueX.type = ExcelDataType.String;
                        valueX.strValue = SharedStringAt(_biffReader._intValue);
                        break;
                    case CellType.stringVal:
                        valueX.type = ExcelDataType.String;
                        valueX.strValue = _biffReader._stringValue;
                        break;
                    case CellType.boolVal:
                        if (!TreatAllColumnsAsText)
                        {
                            valueX.type = ExcelDataType.Boolean;
                            //valueX.int32Value = biffReader.boolValue ? 1 : 0;
                            valueX.boolValue = _biffReader._boolValue;
                        }
                        else
                        {
                            valueX.type = ExcelDataType.String;
                            valueX.strValue = _biffReader._boolValue.ToString();
                        }
                        break;
                    case CellType.doubleVal:
                        {
                            double doubleVal = _biffReader._doubleVal;
                            var styleIndex = _biffReader._xfIndex;
                            if (styleIndex != 0 && _fastDateStyles is not null
                                && styleIndex >= 0 && styleIndex < _fastDateStyles.Length && _fastDateStyles[styleIndex])
                            {
                                valueX.type = ExcelDataType.DateTime;
                                valueX.dtValue = ConvertFromOADate(doubleVal);
                                if (TreatAllColumnsAsText)
                                {
                                    valueX.type = ExcelDataType.String;
                                    valueX.strValue = valueX.dtValue.ToString();
                                }
                            }
                            else
                            {
                                SetValueForXlsb(doubleVal, ref valueX);
                                if (TreatAllColumnsAsText)
                                {
                                    valueX.type = ExcelDataType.String;
                                    valueX.strValue = valueX.doubleValue.ToString();
                                }
                            }
                            break;
                        }
                    default:
                        valueX.type = ExcelDataType.Null;
                        break;
                }

                if (ReturnFormulas && _biffReader._formulaParsed is not null)
                    _xlsbRowFormulas[_colNum] = _biffReader._formulaParsed;
            }

            _biffReader.ReadWorksheet();
            while (_returnValue && !_biffReader._readCell)
            {
                _returnValue = _biffReader.ReadWorksheet();
            }

            _prevColNum = _colNum;
            _rowNum = _biffReader._rowIndex;
            _colNum = _biffReader._columnNum;

            if (!_isFirstRow)
                {
                    if (_colNum > _prevColNum + 1 && _rowNum == _prevRowNum)
                    {
                        //prevColNum  = prev not null
                        //colNum = current
                        // A B !NULL! !NULL! C
                        for (int i = _prevColNum + 1; i < _colNum; i++)
                        {
                            int index = i - _numberOfFirstColumnWithData;
                            if ((uint)index < (uint)innerRow.Length)
                            {
                                innerRow[index].type = ExcelDataType.Null;
                            }
                        }
                    }
                    // A B C !NULL! !NULL!
                    else if (_rowNum > _prevRowNum && _prevColNum < _numberOfLastColumnWithData)
                    {
                        for (int i = 1; i <= _numberOfLastColumnWithData - _prevColNum; i++)
                        {
                            int index = _prevColNum + i - _numberOfFirstColumnWithData;
                            if ((uint)index < (uint)innerRow.Length)
                            {
                                innerRow[index].type = ExcelDataType.Null;
                            }
                        }
                    }
                }
        }

        if (_isFirstRow)
        {
            _isFirstRow = false;
            if (_columnsCntFromFirstRow < 0)
            {
                // No cell was read on this sheet (completely empty sheet):
                // _columnsCntFromFirstRow was never determined, so resizing
                // would throw. End the sheet like the EOF branch above.
                _biffReader.Dispose();
                _sheetStream?.Dispose();
                _isFirstRow = true; // RESET
                return false;
            }
            Array.Resize(ref innerRow, _columnsCntFromFirstRow);
        }
        if (_rowWidth > FieldCount)
        {
            FieldCount = _rowWidth;
        }

        if (ReturnFormulas && _xlsbRowFormulas.Count > 0)
        {
            // Formula groups follow their master cell, so decode at row end.
            foreach (var (column, parsed) in _xlsbRowFormulas)
            {
                int index = column - _numberOfFirstColumnWithData;
                if ((uint)index >= (uint)innerRow.Length)
                    continue;
                string? text = DecodeXlsbFormulaText(parsed, completedRow, column);
                if (text is not null)
                {
                    innerRow[index].type = ExcelDataType.Formula;
                    innerRow[index].strValue = "=" + text;
                }
            }
            _xlsbRowFormulas.Clear();
        }

        return true;
    }

    private XlsbFormulaContext CreateXlsbFormulaContext()
    {
        var workbookEntry = _xlsxArchive.GetEntry("xl/workbook.bin")!;
        byte[] workbook = ReadEntryToBytes(workbookEntry.Open(), workbookEntry.Length);
        var sheetPaths = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (name, rId) in _worksheetNameToId)
        {
            if (_worksheetIdToLocation.TryGetValue(rId, out string? target))
            {
                string joined = target.StartsWith('/') ? target[1..] : "xl/" + target;
                sheetPaths[name] = XlsbFormulaContext.NormalizePartPath(joined);
            }
        }
        byte[]? GetPart(string partName)
        {
            var entry = _xlsxArchive.GetEntry(partName);
            return entry is null ? null : ReadEntryToBytes(entry.Open(), entry.Length);
        }
        return XlsbFormulaContext.FromWorkbook(
            workbook,
            () => GetSheetNames(),
            () => XlsbFormulaContext.BuildTableCatalog(
                GetPart,
                _xlsxArchive.Entries.Select(entry => entry.FullName),
                sheetPaths),
            GetPart);
    }

    private string? DecodeXlsbFormulaText(byte[] parsed, int row, int column)
    {
        var context = _xlsbFormulaContext ??= CreateXlsbFormulaContext();
        var (tokens, extra, _) = XlsbFormulaDecoder.ReadParsed(parsed, 0);
        if (tokens.Length > 0 && tokens[0] == 0x01)
        {
            if (tokens.Length != 5 || extra.Length < 4)
                throw new InvalidFileException("invalid XLSB shared/array formula reference");
            int sourceRow = BinaryPrimitives.ReadInt32LittleEndian(tokens.AsSpan(1, 4));
            int sourceColumn = BinaryPrimitives.ReadInt32LittleEndian(extra.AsSpan(0, 4));
            if (!_biffReader.FormulaGroups.TryGetValue((sourceRow, sourceColumn), out var group))
                throw new InvalidFileException("XLSB formula group definition was not found");
            if (group.Kind == 0x1AA && (row != sourceRow || column != sourceColumn))
                return null;
            parsed = group.Formula;
        }
        return XlsbFormulaDecoder.Decode(parsed, context, sheet: ActualSheetName, origin: (column, row));
    }

    public override bool Read()
    {
        if (_mode == Modes.xlsx)
        {
            return ReadXlsx();
        }
        else
        {
            return ReadXlsb();
        }
    }

    //inspired by https://github.com/MarkPflug/Sylvan.Data.Excel
    //Per-instance: a shared static buffer would make concurrent readers overwrite each other's values.
    private readonly char[] _buffer = new char[64];

    private static int ParseToUnsignedIntFromBuffer(char[] buff, int len)
    {
        int res = 0;
        for (int i = 0; i < len; i++)
        {
            res = res * 10 + (buff[i] - '0');
        }
        return res;
    }

    private static Int64 ParseToInt64FromBuffer(char[] buff, int len)
    {
        //Int64 res = 0;
        //int start = buff[0] == '-' ? 1 : 0;
        //for (int i = start; i < len; i++)
        //{
        //    res = res * 10 + (buff[i] - '0');
        //}
        //return start == 1 ? -res : res;
        int start = buff[0] == '-' ? 1 : 0;
        if (len <= start)
        {
            return 0; // Invalid input - just a minus sign or empty
        }
        Int64 res = buff[start] - '0';
        for (int i = start + 1; i < len; i++)
        {
            res = res * 10 + (buff[i] - '0');
        }
        return start == 1 ? -res : res;
    }

    private static bool ContainsDoubleMarks(char[] buff, int len)
    {
        //for (int i = 0; i < len; i++)
        //{
        //    char c = buff[i];
        //    if (c == '.' || c == 'E')
        //    {
        //        return true;
        //    }
        //}
        //return false;
        return buff.AsSpan(0, len).IndexOfAny('.', 'e', 'E') >= 0;
    }

    /// <summary>Rows of an xlsx sheet. Each row is a new array, so rows can be kept (e.g. with ToList()).</summary>
    public IEnumerable<object[]> GetRowsOfXlsx(string sheetName) => ReadRows(sheetName, isXlsx: true, reuseBuffer: false);

    /// <summary>Rows of an xlsb sheet. Each row is a new array, so rows can be kept (e.g. with ToList()).</summary>
    public IEnumerable<object[]> GetRowsOfXlsb(string sheetName) => ReadRows(sheetName, isXlsx: false, reuseBuffer: false);

    /// <summary>
    /// Rows of the sheet. Each row is a new array, so rows can be kept (e.g. with ToList()).
    /// For a faster read-only scan that reuses one array, use <see cref="GetRowsOfSheetReadOnly"/>.
    /// </summary>
    public IEnumerable<object[]> GetRowsOfSheet(string sheetName)
    {
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);

        return ReadRows(sheetName, isXlsx: _mode == Modes.xlsx, reuseBuffer: false);
    }

    /// <summary>
    /// Read-only scan of the sheet that reuses one <c>object[]</c> for every row (fastest; no per-row allocation).
    /// The array is overwritten on the next iteration: consume each row before moving on, and do not keep
    /// references to it (ToList(), ToArray() and similar will all contain the same, last-read values).
    /// </summary>
    public IEnumerable<object[]> GetRowsOfSheetReadOnly(string sheetName)
    {
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);

        return ReadRows(sheetName, isXlsx: _mode == Modes.xlsx, reuseBuffer: true);
    }

    private IEnumerable<object[]> ReadRows(string sheetName, bool isXlsx, bool reuseBuffer)
    {
        ActualSheetName = sheetName;
        Read();
        object[] row = new object[Math.Max(FieldCount, innerRow?.Length ?? 0)];
        GetValues(row);
        yield return row;

        while (isXlsx ? ReadXlsx() : ReadXlsb())
        {
            // Copies always get the current width; a reused buffer is replaced only when a row became wider.
            int width = Math.Max(FieldCount, innerRow?.Length ?? 0);
            if (!reuseBuffer || row.Length < width)
            {
                row = new object[width];
            }
            GetValues(row);
            yield return row;
        }
    }

    private ZipArchiveEntry GetArchiverEntry(string sheetName)
    {
        string id = _worksheetNameToId[sheetName];
        string location = _worksheetIdToLocation[id];
        return _xlsxArchive.GetEntry($"xl/{location}");
    }

    private static (int row, int column) GetNumbersFromAdress(string startingCellAdress)
    {
        int n1 = startingCellAdress.IndexOfAny(_digits);
        string letters = startingCellAdress[..n1];
        int rowNumFromAdress = int.Parse(startingCellAdress[n1..]);
        int colNumFromAdress = _letterToColumnNum[letters] + 1;
        return (rowNumFromAdress - 1, colNumFromAdress - 1);
    }

    /// <summary>
    /// clear and fill existing tab with dataReader
    /// </summary>
    /// <param name="sheetName"></param>
    /// <param name="reader"></param>
    /// <param name="startingCellAdress"></param>
    /// <returns></returns>
    public string ReplaceSheetData(string sheetName, IDataReader reader, string startingCellAdress = "A1")
    {
        ArgumentNullException.ThrowIfNull(sheetName);
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentException.ThrowIfNullOrWhiteSpace(startingCellAdress);

        if (!_worksheetNameToId.TryGetValue(sheetName, out string id))
        {
            throw new Exception($"ReplaceSheetData - {sheetName} not found");
        }

        string location = _worksheetIdToLocation[id];
        var sheetEntryToReplace = _xlsxArchive.GetEntry($"xl/{location}");
        sheetEntryToReplace.Delete();

        (int startingRow, int startingColumn) = GetNumbersFromAdress(startingCellAdress);

        int _dateStyleNum = 0;

        for (int i = 0; i < _stylesCellXfsArray.Length; i++)
        {
            var item = _stylesCellXfsArray[i];
            int numFormatId = item.NumFmtId;
            if (_numberFormatsTypeDictionary.TryGetValue(numFormatId, out Type type) && type == typeof(DateTime?))
            {
                _dateStyleNum = i;
                break;
            }
        }

        string excelRangeString = "";
        var newData = _xlsxArchive.CreateEntry($"xl/{location}");
        using (StreamWriter sheetData = new FormattingStreamWriter(newData.Open(), Encoding.UTF8, CultureInfo.InvariantCulture.NumberFormat))
        {
            int cnt = XlsxWriter.WriteToExisting(sheetData, reader, dateStyleNum: _dateStyleNum, dateTimeStyleNum: _dateStyleNum, startingRow, startingColumn);
            string start = XlsxWriter._letters[startingColumn] + (startingRow + 1).ToString();
            string end = XlsxWriter._letters[startingColumn + reader.FieldCount - 1] + (startingRow + 1 + cnt).ToString();
            excelRangeString = start + ":" + end;
        }
        return excelRangeString;
    }

    private List<string> GetPivotTableList()
    {
        List<string> pivotTableList = new List<string>();
        var e = _xlsxArchive.GetEntry("[Content_Types].xml");
        using (var str = e.Open())
        {
            using var reader = XmlReader.Create(str);
            while (reader.Read())
            {
                if (reader.Name == "Override")
                {
                    string nm = reader.GetAttribute("ContentType");
                    if (nm == "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml")
                    {
                        pivotTableList.Add(reader.GetAttribute("PartName"));
                    }
                }
            }
        }
        return pivotTableList;
    }
    private int GetCacheIdForPivotTable(string pivotTableName, List<string> pivotTableList)
    {
        int cacheId = -1;
        foreach (var pivotTableLocation in pivotTableList)
        {
            var e1 = _xlsxArchive.GetEntry(pivotTableLocation[1..]);
            using var str = e1.Open();
            using var reader = XmlReader.Create(str);
            while (reader.Read())
            {
                if (reader.IsStartElement("pivotTableDefinition"))
                {
                    string name = reader.GetAttribute("name");
                    if (name == pivotTableName)
                    {
                        _ = int.TryParse(reader.GetAttribute("cacheId"), out cacheId);
                        break;
                    }
                }
            }
        }

        return cacheId;
    }

    /// <summary>
    /// changes data reference for pivot table, use with ReplaceSheetData
    /// </summary>
    /// <param name="pivotTableName">name of pivot table</param>
    /// <param name="referention">new reference</param>
    /// <param name="doRefreshOnLoad">refresh pivot table on open</param>
    public void ReplacePivotTableDim(string pivotTableName, string referention, bool doRefreshOnLoad = true)
    {
        ArgumentNullException.ThrowIfNull(pivotTableName);
        ArgumentException.ThrowIfNullOrWhiteSpace(pivotTableName);
        ArgumentNullException.ThrowIfNull(referention);
        ArgumentException.ThrowIfNullOrWhiteSpace(referention);

        var pivotTableList = GetPivotTableList();
        int cacheId = GetCacheIdForPivotTable(pivotTableName, pivotTableList);

        if (cacheId == -1)
        {
            throw new Exception($"{pivotTableName} - not found");
        }

        string rId = _pivotCacheIdToRid[cacheId];
        string tableCacheLocation = _pivotCacheRidToLocation[rId];
        var pivotCacheEntry = _xlsxArchive.GetEntry("xl/" + tableCacheLocation);

        bool addRefreshOnLoad = false;
        bool replaceRefresh = false;
        string reff = null;
        string pivotTableXmlAsPlainTxt = null;
        using (var str = pivotCacheEntry.Open())
        {
            using var reader = XmlReader.Create(str);
            while (reader.Read())
            {
                if (reader.IsStartElement("pivotCacheDefinition"))
                {
                    string refreshOnLoad = reader.GetAttribute("refreshOnLoad");
                    if (refreshOnLoad == null)
                    {
                        addRefreshOnLoad = true;
                    }
                    else if (refreshOnLoad == "0")
                    {
                        replaceRefresh = true;
                    }
                }
                else if (reader.IsStartElement("cacheSource"))
                {
                    do
                    {
                        reader.Read();
                    } while (!reader.IsStartElement("worksheetSource"));
                    reff = reader.GetAttribute("ref");
                    break;
                }
            }
        }

        if (reff != null)
        {
            using var str = pivotCacheEntry.Open();
            using var reader = new StreamReader(str);
            pivotTableXmlAsPlainTxt = reader.ReadToEnd();
        }
        
        if (pivotTableXmlAsPlainTxt == null)
        {
            throw new Exception("Pivot table cache source not found");
        }
        
        pivotCacheEntry.Delete();

        int firsPartIndex = pivotTableXmlAsPlainTxt.IndexOf(@"</cacheSource>");
        string firsPartTxt = pivotTableXmlAsPlainTxt[0..firsPartIndex];

        var ent = _xlsxArchive.CreateEntry("xl/" + tableCacheLocation);
        using (var str = ent.Open())
        {
            using var sw = new StreamWriter(str);
            if (doRefreshOnLoad && addRefreshOnLoad)
            {
                firsPartTxt = firsPartTxt.Replace(" r:id=", " refreshOnLoad=\"1\" r:id=");
            }
            else if (doRefreshOnLoad && replaceRefresh)
            {
                firsPartTxt = firsPartTxt.Replace("refreshOnLoad=\"0\" r:id=", "refreshOnLoad=\"1\" r:id=");
            }

            firsPartTxt = firsPartTxt.Replace($"ref=\"{reff}\"", $"ref=\"{referention}\"");

            sw.Write(firsPartTxt);
            sw.Write(pivotTableXmlAsPlainTxt.AsSpan()[firsPartIndex..]);
        }
    }

    private string _actualSheetName;
    public override string ActualSheetName
    {
        get => _actualSheetName;
        set
        {
            // Reset reader state when switching sheets
            if (_actualSheetName != value)
            {
                // The previous part's streams are no longer reachable from a Read() call once the
                // state below is reset; dispose them here instead of leaking them until GC.
                _xmlReader?.Dispose();
                _sheetStream?.Dispose();
                _sharedFormulas?.Clear();
                _xlsxSheetReaderInitialized = false;
                _isFirstRow = true;
                _prevRowNum = -1;
                _columnsCntFromFirstRow = -1;
                _numberOfFirstColumnWithData = -1;
                _numberOfLastColumnWithData = -1;
                _colNum = -1;
                _prevColNum = -1;
                _howManyEmptyRow = -1;
                _emptyRowCnt = -1;
                _rowNum = 0;
                _returnValue = true;
                innerRow = new FieldInfo[4096];
            }
            _rowCount = -2;
            _actualSheetName = value;
        }
    }

    private int _resultCount = -1;
    public override int ResultsCount { get => _resultCount; }
    //private string Name { get => ActualSheetName; }

    /// <summary>
    /// Zero-based absolute row index of the row currently positioned on (for model loading).
    /// <c>_prevRowNum</c> is the row last returned by <c>Read()</c>: for XLSB it is already
    /// zero-based (the lookahead in <c>_rowNum</c> points at the next row), for XLSX it is
    /// one-based in both the fast and XML paths.
    /// </summary>
    internal int AbsoluteRowIndex => _mode == Modes.xlsb
        ? _prevRowNum
        : _prevRowNum - 1;

    /// <summary>Zero-based absolute column of sequential index 0 in the current row (for model loading).</summary>
    internal int AbsoluteColumnBase => _numberOfFirstColumnWithData;

    internal bool IsXlsbMode => _mode == Modes.xlsb;

    private int _rowCount = -2;

    /// <summary>
    /// row count (not always available)
    /// </summary>
    public override int RowCount { get => _rowCount != -2 ? _rowCount : PrepareRowCnt(); }

    private int PrepareRowCnt()
    {
        _rowCount = -1;
        if (_actualSheetDimensions == null)
        {
            _rowCount = -1;
            return _rowCount;
        }

        int i1 = _actualSheetDimensions.IndexOf(':');
        if (i1 < 0)
        {
            // A single-cell dimension (for example "A1") has no end reference and no data rows.
            _rowCount = 0;
            return _rowCount;
        }
        string t1 = _actualSheetDimensions[..i1];
        int i2 = t1.IndexOfAny(_digits);
        if (i2 < 0)
        {
            _rowCount = 0;
            return _rowCount;
        }
        _ = int.TryParse(t1[i2..], out int start);

        t1 = _actualSheetDimensions[(i1 + 1)..];
        i2 = t1.IndexOfAny(_digits);
        if (i2 < 0)
        {
            _rowCount = 0;
            return _rowCount;
        }

        _ = int.TryParse(t1[i2..], out int end);
        _rowCount = end - start; // header is not row !!

        return _rowCount;
    }

    private static void SetValueForXlsb(double rawValue, ref FieldInfo fieldInfo)
    {
        long l1 = (long)rawValue;
        double res = l1 - /*(double)*/rawValue;
        if (res < 3 * double.Epsilon && res > -3 * double.Epsilon)
        {
            fieldInfo.type = ExcelDataType.Int64;
            fieldInfo.int64Value = l1;
        }
        else
        {
            fieldInfo.type = ExcelDataType.Double;
            fieldInfo.doubleValue = rawValue;
        }
    }
}

//https://github.com/MarkPflug/Sylvan.Data.Excel/blob/main/source/Sylvan.Data.Excel/Xlsx/SheetNameTable.cs#L13
sealed class SheetNameTable : NameTable
{
    public override string Add(char[] key, int start, int len)
    {
        return Get(key.AsSpan(start, len)) ?? base.Add(key, start, len);
    }

    public override string Add(string key)
    {
        return Get(key.AsSpan()) ?? base.Add(key);
    }

    public override string? Get(char[] key, int start, int len)
    {
        return Get(key.AsSpan(start, len));
    }

    public override string? Get(string value)
    {
        return Get(value.AsSpan());
    }

    public string? Get(ReadOnlySpan<char> value)
    {
        switch (value.Length)
        {
            case 0:
                return string.Empty;
            case 1:
                switch (value[0])
                {
                    case 'c': return "c";
                    case 'r': return "r";
                    case 't': return "t";
                    case 's': return "s";
                    case 'v': return "v";
                }
                break;
            case 2:
                if (value.SequenceEqual("is")) return "is";
                break;
            case 3:
                if (value.SequenceEqual("row")) return "row";
                if (value.SequenceEqual("ref")) return "ref";
                if (value.SequenceEqual("col")) return "col";
                if (value.SequenceEqual("min")) return "min";
                if (value.SequenceEqual("max")) return "max";
                break;
            case 4:
                if (value.SequenceEqual("cols")) return "cols";
                break;
            case 5:
                if (value.SequenceEqual("spans")) return "spans";
                break;
            case 6:
                if (value.SequenceEqual("hidden")) return "hidden";
                break;
            case 9:
                if (value.SequenceEqual("dyDescent")) return "dyDescent";
                if (value.SequenceEqual("dimension")) return "dimension";
                if (value.SequenceEqual("sheetData")) return "sheetData";
                break;
        }
        return null;
    }
}

//https://github.com/MarkPflug/Sylvan.Data.Excel/blob/206bd17d06cc06edafbecd7fa8868a9b700b6e7a/source/Sylvan.Data.Excel/Xlsx/SheetNameTable.cs#L80
sealed class SharedStringsNameTable : NameTable
{
    public override string Add(char[] key, int start, int len)
    {
        return Get(key.AsSpan(start, len)) ?? base.Add(key, start, len);
    }

    public override string Add(string key)
    {
        return Get(key.AsSpan()) ?? base.Add(key);
    }

    public override string? Get(char[] key, int start, int len)
    {
        return Get(key.AsSpan(start, len));
    }

    public override string? Get(string value)
    {
        return Get(value.AsSpan());
    }

    public string? Get(ReadOnlySpan<char> value)
    {
        switch (value.Length)
        {
            case 0:
                return string.Empty;
            case 1:
                if (value.SequenceEqual("t")) return "t";
                break;
            case 2:
                if (value.SequenceEqual("si")) return "si";
                break;
            case 3:
                if (value.SequenceEqual("sst")) return "sst";
                break;
            case 5:
                if (value.SequenceEqual("count")) return "count";
                break;
            case 11:
                if (value.SequenceEqual("uniqueCount")) return "uniqueCount";
                break;
        }
        return null;
    }
}
