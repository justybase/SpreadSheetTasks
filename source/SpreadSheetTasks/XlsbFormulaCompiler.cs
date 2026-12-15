using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace SpreadSheetTasks;

internal sealed class XlsbCompileStats
{
    public int References { get; set; }
}

internal sealed record XlsbTableInfo(int Id, string Name, IReadOnlyList<string> Columns, string? SheetTitle);

/// <summary>
/// Workbook formula context for XLSB writing: sheet XTI references, defined names,
/// synthetic future-function/LET names and tables structured references.
/// </summary>
internal sealed class XlsbFormulaContext
{
    private const uint NameHiddenFlag = 0x1;
    private const uint FutureFunctionFlags = 0x2000B;
    private const uint LambdaNameFlags = 0x20019;

    private sealed class NameEntry
    {
        public string Name = string.Empty;
        public string? Scope;
        public uint Flags;
        public byte[]? Raw;
        public DefinedName? Definition;
    }

    private readonly Func<IReadOnlyList<string>> _sheets;
    private readonly Func<IReadOnlyList<XlsbTableInfo>>? _tables;
    private readonly List<NameEntry> _names = new();
    private readonly List<object> _xti = new();
    private readonly List<int> _links = new();
    private byte[]? _externalBlock;
    private readonly List<string> _externalRids = new();
    private readonly List<List<string>> _externalNames = new();

    internal readonly record struct XtiTuple(int Link, int First, int Last);

    public XlsbFormulaContext(Func<IReadOnlyList<string>> sheets, Func<IReadOnlyList<XlsbTableInfo>>? tables = null)
    {
        _sheets = sheets;
        _tables = tables;
    }

    /// <summary>
    /// Creates a context seeded from an existing workbook part: defined names
    /// keep their raw payloads, the externals block (links and sheet table)
    /// is preserved and extended by new references.
    /// </summary>
    public static XlsbFormulaContext FromWorkbook(
        byte[] workbook,
        Func<IReadOnlyList<string>> sheets,
        Func<IReadOnlyList<XlsbTableInfo>>? tables = null,
        Func<string, byte[]?>? parts = null)
    {
        var context = new XlsbFormulaContext(sheets, tables);
        context.Seed(workbook, parts);
        return context;
    }

    private void Seed(byte[] workbook, Func<string, byte[]?>? parts)
    {
        int externalStart = -1;
        IReadOnlyList<string> sheetTitles = Sheets;
        foreach (var record in ReadRecords(workbook))
        {
            byte[] payload = workbook.AsSpan(record.DataStart, record.DataEnd - record.DataStart).ToArray();
            switch (record.Id)
            {
                case 0x27:
                    {
                        if (payload.Length < 9)
                            break;
                        uint flags = BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(0, 4));
                        uint scopeValue = BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(5, 4));
                        string name = ReadWideString(payload, 9, out _);
                        string? scope = null;
                        if (scopeValue != 0xFFFFFFFFu && (int)scopeValue < sheetTitles.Count)
                            scope = sheetTitles[(int)scopeValue];
                        _names.Add(new NameEntry { Name = name, Scope = scope, Flags = flags, Raw = payload });
                    }
                    break;
                case 0x161:
                    externalStart = record.HeaderStart;
                    break;
                case 0x162:
                    if (externalStart >= 0)
                    {
                        _externalBlock = workbook.AsSpan(externalStart, record.DataEnd - externalStart).ToArray();
                        externalStart = -1;
                    }
                    break;
                case 0x163:
                case 0x165:
                case 0x166:
                    _links.Add(record.Id);
                    if (record.Id == 0x163 && payload.Length >= 4)
                        _externalRids.Add(ReadWideString(payload, 0, out _));
                    break;
                case 0x16A:
                    {
                        if (payload.Length < 4)
                            throw new ArgumentException("invalid XLSB external sheet table");
                        uint count = BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(0, 4));
                        if (payload.Length != 4 + count * 12)
                            throw new ArgumentException("invalid XLSB external sheet table");
                        _xti.Clear();
                        for (uint i = 0; i < count; i++)
                        {
                            int offset = 4 + (int)i * 12;
                            int link = (int)BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(offset, 4));
                            int first = BinaryPrimitives.ReadInt32LittleEndian(payload.AsSpan(offset + 4, 4));
                            int last = BinaryPrimitives.ReadInt32LittleEndian(payload.AsSpan(offset + 8, 4));
                            _xti.Add(new XtiTuple(link, first, last));
                        }
                    }
                    break;
            }
        }
        if (parts is not null && _externalRids.Count > 0)
            LoadExternalNames(parts);
    }

    private void LoadExternalNames(Func<string, byte[]?> parts)
    {
        byte[]? relsBytes = parts("xl/_rels/workbook.bin.rels");
        var targets = new Dictionary<string, string>(StringComparer.Ordinal);
        if (relsBytes is not null)
        {
            try
            {
                using var relsStream = new MemoryStream(relsBytes);
                XDocument rels = XDocument.Load(relsStream);
                foreach (XElement element in rels.Descendants()
                    .Where(node => node.Name.LocalName == "Relationship"))
                {
                    string? id = element.Attribute("Id")?.Value;
                    string? target = element.Attribute("Target")?.Value;
                    if (id is not null && target is not null)
                        targets[id] = target;
                }
            }
            catch (System.Xml.XmlException)
            {
                // Unreadable relationships: external names fall back to SheetN.
            }
        }
        foreach (string rid in _externalRids)
        {
            string? path = null;
            if (targets.TryGetValue(rid, out string? target) && target.Length > 0)
            {
                string joined = target.StartsWith('/')
                    ? target[1..]
                    : "xl/" + target;
                path = NormalizePartPath(joined);
            }
            _externalNames.Add(path is null ? new List<string>() : ExternalSheetNames(parts(path)));
        }
    }

    internal static string NormalizePartPath(string path)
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

    private static List<string> ExternalSheetNames(byte[]? part)
    {
        var names = new List<string>();
        if (part is null)
            return names;
        foreach (var record in ReadRecords(part))
        {
            if (record.Id != 0x167)
                continue;
            int offset = record.DataStart;
            int end = record.DataEnd;
            if (end - offset < 4)
                return names;
            uint count = BinaryPrimitives.ReadUInt32LittleEndian(part.AsSpan(offset, 4));
            offset += 4;
            for (uint i = 0; i < count && offset + 4 <= end; i++)
            {
                names.Add(ReadWideString(part, offset, out int next));
                offset = next;
            }
            return names;
        }
        return names;
    }

    internal static string ReadWideString(byte[] data, int offset, out int nextOffset)
    {
        uint length = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset, 4));
        if (length == 0xFFFFFFFFu)
        {
            nextOffset = offset + 4;
            return null!;
        }
        string value = Encoding.Unicode.GetString(data, offset + 4, (int)length * 2);
        nextOffset = offset + 4 + (int)length * 2;
        return value;
    }

    internal static List<(int Id, int HeaderStart, int DataStart, int DataEnd)> ReadRecords(byte[] data)
    {
        var records = new List<(int, int, int, int)>();
        int offset = 0;
        while (offset < data.Length)
        {
            int headerStart = offset;
            int id = ReadVarint(data, ref offset);
            int length = ReadVarint(data, ref offset);
            int dataStart = offset;
            int dataEnd = Math.Min(data.Length, dataStart + length);
            records.Add((id, headerStart, dataStart, dataEnd));
            offset = dataEnd;
        }
        return records;
    }

    private static int ReadVarint(byte[] data, ref int offset)
    {
        int value = 0;
        int shift = 0;
        while (offset < data.Length)
        {
            byte b = data[offset++];
            value |= (b & 0x7F) << shift;
            if ((b & 0x80) == 0)
                return value;
            shift += 7;
        }
        return value;
    }

    public IReadOnlyList<string> Sheets => _sheets();

    public IReadOnlyList<NameEntryView> Names => _names
        .Select(entry => new NameEntryView(entry.Name, entry.Scope, entry.Definition))
        .ToArray();

    internal sealed record NameEntryView(string Name, string? Scope, DefinedName? Definition);

    public int SheetReference(string title)
    {
        string? actual = ResolveSheetTitle(title);
        string canonical = actual ?? title;
        IReadOnlyList<string> sheets = Sheets;
        for (int i = 0; i < _xti.Count; i++)
        {
            object entry = _xti[i];
            if (entry is string existing && string.Equals(existing, canonical, StringComparison.Ordinal))
                return i;
            if (entry is XtiTuple tuple
                && tuple.Link < _links.Count
                && _links[tuple.Link] == 0x165
                && tuple.First == tuple.Last
                && tuple.First >= 0
                && tuple.First < sheets.Count
                && string.Equals(sheets[tuple.First], canonical, StringComparison.Ordinal))
            {
                return i;
            }
        }
        _xti.Add(canonical);
        return _xti.Count - 1;
    }

    private string? ResolveSheetTitle(string title)
    {
        foreach (string sheet in Sheets)
        {
            if (string.Equals(sheet, title, StringComparison.OrdinalIgnoreCase))
                return sheet;
        }
        return null;
    }

    private static bool SameScope(string? left, string? right)
    {
        if (left is null || right is null)
            return left is null && right is null;
        return string.Equals(left, right, StringComparison.Ordinal);
    }

    public int NameReference(string title, string? scope, bool qualified)
    {
        string? normalizedScope = null;
        if (scope is not null)
            normalizedScope = ResolveSheetTitle(scope) ?? scope;

        IEnumerable<string?> candidates = normalizedScope is not null
            ? new string?[] { normalizedScope, null }
            : new string?[] { null };
        foreach (string? candidateScope in candidates)
        {
            for (int i = 0; i < _names.Count; i++)
            {
                NameEntry entry = _names[i];
                if (entry.Name.Equals(title, StringComparison.OrdinalIgnoreCase)
                    && SameScope(entry.Scope, candidateScope))
                {
                    return i;
                }
            }
        }

        _names.Add(new NameEntry
        {
            Name = title,
            Scope = qualified ? normalizedScope : null,
        });
        return _names.Count - 1;
    }

    public int FutureFunction(string function)
    {
        string title = FutureFunctionName(function);
        int index = NameReference(title, null, qualified: false);
        NameEntry entry = _names[index];
        if (entry.Raw is null)
        {
            entry.Flags = FutureFunctionFlags;
            entry.Raw = BuildSyntheticNamePayload(title, entry.Flags);
        }
        return index;
    }

    public int LambdaName(string title)
    {
        int index = NameReference(title, null, qualified: false);
        NameEntry entry = _names[index];
        if (entry.Raw is null)
        {
            entry.Flags = LambdaNameFlags;
            entry.Raw = BuildSyntheticNamePayload(title, entry.Flags);
        }
        return index;
    }

    public void SetName(DefinedName definition)
    {
        ArgumentNullException.ThrowIfNull(definition);
        string? scope = definition.Scope is not null
            ? definition.Scope
            : (definition.LocalSheetId is int id && id >= 0 && id < Sheets.Count ? Sheets[id] : null);
        int match = -1;
        for (int i = 0; i < _names.Count; i++)
        {
            NameEntry entry = _names[i];
            if (entry.Name.Equals(definition.Name, StringComparison.OrdinalIgnoreCase)
                && SameScope(entry.Scope, scope))
            {
                match = i;
                break;
            }
        }
        var replacement = new NameEntry
        {
            Name = definition.Name,
            Scope = scope,
            Flags = definition.Hidden == true ? NameHiddenFlag : 0,
            Definition = definition,
        };
        if (match >= 0)
            _names[match] = replacement;
        else
            _names.Add(replacement);
    }

    public bool RemoveName(string title, string? scope)
    {
        for (int index = 0; index < _names.Count; index++)
        {
            NameEntry entry = _names[index];
            if (!entry.Name.Equals(title, StringComparison.OrdinalIgnoreCase)
                || !SameScope(entry.Scope, scope))
            {
                continue;
            }
            string deletedName = $"_xlspy_deleted_{index}_{_names.Count}";
            uint scopeId = 0xFFFFFFFF;
            if (scope is not null)
            {
                int scopeIndex = -1;
                IReadOnlyList<string> sheets = Sheets;
                for (int i = 0; i < sheets.Count; i++)
                {
                    if (string.Equals(sheets[i], scope, StringComparison.Ordinal))
                    {
                        scopeIndex = i;
                        break;
                    }
                }
                if (scopeIndex < 0)
                    throw new ArgumentException($"Worksheet not found: {scope}");
                scopeId = (uint)scopeIndex;
            }
            entry.Name = deletedName;
            entry.Scope = scope;
            entry.Flags = 1;
            entry.Definition = null;
            entry.Raw = BuildNamePayload(1, scopeId, deletedName, ParsedFormula(new byte[] { 0x1c, 0x1d }), null);
            return true;
        }
        return false;
    }

    /// <summary>
    /// Remaps sheet indexes after sheets are added, removed or reordered:
    /// self-referential XTI entries follow <paramref name="mapping"/> (an
    /// entry naming a removed sheet becomes (-1,-1), i.e. #REF!), local
    /// defined names move to their sheet's new index, and names local to a
    /// removed sheet are tombstoned in place so formula name indexes stay
    /// valid. <paramref name="newSheetTitles"/> are the titles in new order.
    /// </summary>
    public void RemapSheetIndexes(IReadOnlyDictionary<int, int> mapping, IReadOnlyList<string> newSheetTitles)
    {
        for (int i = 0; i < _xti.Count; i++)
        {
            if (_xti[i] is not XtiTuple tuple)
                continue;
            int link = tuple.Link;
            int first = tuple.First;
            int last = tuple.Last;
            if (link >= 0 && link < _links.Count && _links[link] == 0x165 && first >= 0 && last >= 0)
            {
                first = mapping.TryGetValue(first, out int mappedFirst) ? mappedFirst : -1;
                last = mapping.TryGetValue(last, out int mappedLast) ? mappedLast : -1;
                if (first < 0 || last < 0)
                {
                    first = last = -1;
                }
                else if (first > last)
                {
                    (first, last) = (last, first);
                }
            }
            _xti[i] = new XtiTuple(link, first, last);
        }

        IReadOnlyList<string> oldTitles = Sheets;
        for (int index = 0; index < _names.Count; index++)
        {
            NameEntry entry = _names[index];
            if (entry.Scope is null)
                continue;
            int oldIndex = -1;
            for (int i = 0; i < oldTitles.Count; i++)
            {
                if (string.Equals(oldTitles[i], entry.Scope, StringComparison.Ordinal))
                {
                    oldIndex = i;
                    break;
                }
            }
            if (oldIndex < 0)
                continue;
            if (!mapping.TryGetValue(oldIndex, out int newIndex))
            {
                string placeholder = $"_xlspy_deleted_{index}_{_names.Count}";
                entry.Name = placeholder;
                entry.Flags = 1;
                entry.Scope = null;
                entry.Definition = null;
                entry.Raw = BuildNamePayload(1, 0xFFFFFFFFu, placeholder,
                    ParsedFormula(new byte[] { 0x1c, 0x1d }), null);
                continue;
            }
            entry.Scope = newIndex < newSheetTitles.Count ? newSheetTitles[newIndex] : entry.Scope;
            if (entry.Raw is not null && entry.Definition is null)
            {
                byte[] raw = entry.Raw.ToArray();
                if (raw.Length >= 9)
                    BinaryPrimitives.WriteUInt32LittleEndian(raw.AsSpan(5, 4), (uint)newIndex);
                entry.Raw = raw;
            }
        }
    }

    /// <summary>Registers a slicer/timeline cache link name (flag 0x10, defined as #N/A).</summary>
    public void AddSlicerName(string cacheName)
    {
        _names.Add(new NameEntry
        {
            Name = cacheName,
            Scope = null,
            Flags = 0x10,
            Definition = new DefinedName(cacheName, "#N/A"),
        });
    }

    public void AddBuiltinName(string name, string scope, uint flags, string formula)
    {
        var definition = new DefinedName(name, formula, scope);
        _names.Add(new NameEntry
        {
            Name = name,
            Scope = scope,
            Flags = flags,
            Definition = definition,
        });
    }

    public bool HasTable(string name)
    {
        IReadOnlyList<XlsbTableInfo>? tables = _tables?.Invoke();
        if (tables is null)
            return false;
        foreach (XlsbTableInfo info in tables)
        {
            if (info.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    public XlsbTableInfo TableForFormula(string name)
    {
        IReadOnlyList<XlsbTableInfo>? tables = _tables?.Invoke();
        if (tables is not null)
        {
            foreach (XlsbTableInfo info in tables)
            {
                if (!info.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (info.SheetTitle is null)
                    throw new UnsupportedFeatureException($"the sheet of table '{name}' is not known");
                return info;
            }
        }
        throw new UnsupportedFeatureException(
            $"table '{name}' is not in the workbook, or its header row is not written yet");
    }

    public byte[] BuildExternalsRecords()
    {
        if (_xti.Count == 0 && _externalBlock is null)
            return Array.Empty<byte>();
        IReadOnlyList<string> sheets = Sheets;
        var links = new List<int>(_links);
        if (_xti.Any(entry => entry is string) && !links.Contains(0x165))
            links.Add(0x165);

        using var tableStream = new MemoryStream();
        WriteUInt32(tableStream, (uint)_xti.Count);
        foreach (object entry in _xti)
        {
            int link;
            int first;
            int last;
            if (entry is string title)
            {
                int sheetIndex = -1;
                for (int s = 0; s < sheets.Count; s++)
                {
                    if (string.Equals(sheets[s], title, StringComparison.OrdinalIgnoreCase))
                    {
                        sheetIndex = s;
                        break;
                    }
                }
                if (sheetIndex < 0)
                    throw new ArgumentException($"formula references unknown worksheet '{title}'");
                link = links.IndexOf(0x165);
                first = sheetIndex;
                last = sheetIndex;
            }
            else
            {
                var tuple = (XtiTuple)entry;
                link = tuple.Link;
                first = tuple.First;
                last = tuple.Last;
            }
            WriteUInt32(tableStream, (uint)link);
            WriteInt32(tableStream, first);
            WriteInt32(tableStream, last);
        }
        byte[] tableRecord = RecordBytes(0x16A, tableStream.ToArray());

        if (_externalBlock is null)
        {
            using var stream = new MemoryStream();
            TableRules.WriteBrtRecord(stream, 0x161, Array.Empty<byte>());
            foreach (int linkKind in links)
                TableRules.WriteBrtRecord(stream, (uint)linkKind, Array.Empty<byte>());
            stream.Write(tableRecord, 0, tableRecord.Length);
            TableRules.WriteBrtRecord(stream, 0x162, Array.Empty<byte>());
            return stream.ToArray();
        }

        byte[] block = _externalBlock;
        if (links.Count > _links.Count)
            block = ReplaceRecords(block, Array.Empty<int>(), RecordBytes(0x165, Array.Empty<byte>()), new[] { 0x16A, 0x162 });
        return ReplaceRecords(block, new[] { 0x16A }, tableRecord, new[] { 0x162 });
    }

    /// <summary>
    /// Rewrites the externals block and defined-name records of an existing
    /// workbook part, preserving every other record byte-for-byte.
    /// </summary>
    public byte[] WriteWorkbook(byte[] original)
    {
        List<byte[]> payloads = BuildNamePayloads();
        byte[] externals = BuildExternalsRecords();
        using var output = new MemoryStream();
        bool externalStart = false;
        bool wroteExternal = false;
        bool wroteNames = false;
        int nameIndex = 0;
        foreach (var record in ReadRecords(original))
        {
            if (record.Id == 0x161)
            {
                output.Write(externals, 0, externals.Length);
                externalStart = true;
                wroteExternal = true;
            }
            else if (externalStart)
            {
                if (record.Id == 0x162)
                    externalStart = false;
            }
            else if (record.Id == 0x27)
            {
                if (!wroteExternal)
                {
                    output.Write(externals, 0, externals.Length);
                    wroteExternal = true;
                }
                if (nameIndex < payloads.Count)
                {
                    byte[] recordBytes = RecordBytes(0x27, payloads[nameIndex++]);
                    output.Write(recordBytes, 0, recordBytes.Length);
                }
                else
                {
                    output.Write(original, record.HeaderStart, record.DataEnd - record.HeaderStart);
                }
            }
            else
            {
                if ((record.Id == 0x9D || record.Id == 0x84) && !wroteNames)
                {
                    if (!wroteExternal)
                    {
                        output.Write(externals, 0, externals.Length);
                        wroteExternal = true;
                    }
                    while (nameIndex < payloads.Count)
                    {
                        byte[] recordBytes = RecordBytes(0x27, payloads[nameIndex++]);
                        output.Write(recordBytes, 0, recordBytes.Length);
                    }
                    wroteNames = true;
                }
                output.Write(original, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
        }
        return output.ToArray();
    }

    /// <summary>Sets `BrtCalcProp` so Excel recalculates every formula on open.</summary>
    public static byte[] PatchRecalculation(byte[] workbook)
    {
        byte[] result = workbook.ToArray();
        foreach (var record in ReadRecords(result))
        {
            if (record.Id != 0x9D)
                continue;
            int length = record.DataEnd - record.DataStart;
            if (length != 26)
                throw new ArgumentException("invalid XLSB calculation properties");
            BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(record.DataStart, 4), 0u);
            BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(record.DataStart + 4, 4), 1u);
            ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(result.AsSpan(record.DataStart + 24, 2));
            BinaryPrimitives.WriteUInt16LittleEndian(
                result.AsSpan(record.DataStart + 24, 2), (ushort)(flags | 0x0001 | 0x0010));
            break;
        }
        return result;
    }

    /// <summary>The workbook's user defined names (built-ins and deleted slots excluded).</summary>
    public List<DefinedName> DefinedNames()
    {
        var result = new List<DefinedName>();
        IReadOnlyList<string> sheets = Sheets;
        foreach (NameEntry entry in _names)
        {
            if ((entry.Flags & (0x20u | 0x20000u)) != 0
                || entry.Name.StartsWith("_xlspy_deleted_", StringComparison.Ordinal))
            {
                continue;
            }
            if (entry.Definition is not null)
            {
                result.Add(ResolveDefinition(entry.Definition));
            }
            else if (entry.Raw is not null)
            {
                string rawName = ReadWideString(entry.Raw, 9, out int offset);
                string formula = XlsbFormulaDecoder.Decode(
                    entry.Raw.AsSpan(offset), this, sheet: entry.Scope, nameFormula: true);
                int? localSheetId = null;
                if (entry.Scope is not null)
                {
                    int index = -1;
                    for (int i = 0; i < sheets.Count; i++)
                    {
                        if (string.Equals(sheets[i], entry.Scope, StringComparison.Ordinal))
                        {
                            index = i;
                            break;
                        }
                    }
                    if (index < 0)
                        throw new ArgumentException($"Worksheet not found: {entry.Scope}");
                    localSheetId = index;
                }
                result.Add(new DefinedName(
                    rawName,
                    formula,
                    entry.Scope,
                    localSheetId: localSheetId,
                    hidden: (entry.Flags & NameHiddenFlag) != 0 ? true : null,
                    comment: NameComment(entry.Raw, offset)));
            }
        }
        return result;
    }

    private static string? NameComment(byte[] raw, int formulaOffset)
    {
        try
        {
            var (_, _, end) = XlsbFormulaDecoder.ReadParsed(raw, formulaOffset);
            if (end + 4 > raw.Length)
                return null;
            uint length = BinaryPrimitives.ReadUInt32LittleEndian(raw.AsSpan(end, 4));
            if (length == 0xFFFFFFFFu)
                return null;
            string comment = ReadWideString(raw, end, out _);
            return comment.Length == 0 ? null : comment;
        }
        catch (Exception ex) when (ex is ArgumentException or IndexOutOfRangeException or OverflowException)
        {
            return null;
        }
    }

    internal string NameLabel(int index, string? sheet)
    {
        if (index < 0 || index >= _names.Count)
            throw new ArgumentException("invalid XLSB name reference index");
        NameEntry entry = _names[index];
        return entry.Scope is not null && entry.Scope != sheet
            ? QuoteSheetName(entry.Scope) + "!" + entry.Name
            : entry.Name;
    }

    internal string SheetLabel(int index)
    {
        if (index < 0 || index >= _xti.Count)
            throw new ArgumentException("invalid XLSB sheet reference index");
        object entry = _xti[index];
        if (entry is string title)
            return QuoteSheetName(title) + "!";
        var tuple = (XtiTuple)entry;
        if (tuple.Link < _links.Count && _links[tuple.Link] == 0x163)
            return ExternalLabel(tuple.Link, tuple.First, tuple.Last);
        if (tuple.Link >= _links.Count || _links[tuple.Link] != 0x165)
            throw new UnsupportedFeatureException("this kind of external reference is not supported");
        if (tuple.First < 0 || tuple.Last < 0)
            return "#REF!";
        IReadOnlyList<string> sheets = Sheets;
        string label = tuple.First == tuple.Last
            ? sheets[tuple.First]
            : sheets[tuple.First] + ":" + sheets[tuple.Last];
        return QuoteSheetName(label) + "!";
    }

    private string ExternalLabel(int link, int first, int last)
    {
        int number = 0;
        for (int i = 0; i <= link && i < _links.Count; i++)
        {
            if (_links[i] == 0x163)
                number++;
        }
        IReadOnlyList<string> names = number - 1 >= 0 && number - 1 < _externalNames.Count
            ? _externalNames[number - 1]
            : Array.Empty<string>();
        string NameAt(int i) => i >= 0 && i < names.Count ? names[i] : $"Sheet{i + 1}";
        if (first < 0 || last < 0)
            return "#REF!";
        string label = first == last ? NameAt(first) : NameAt(first) + ":" + NameAt(last);
        return QuoteSheetName($"[{number}]{label}") + "!";
    }

    internal string TableReferenceText(int ident, int flags, int first, int last)
    {
        IReadOnlyList<XlsbTableInfo>? tables = _tables?.Invoke();
        if (tables is not null)
        {
            foreach (XlsbTableInfo info in tables)
            {
                if (info.Id == ident)
                    return StructuredReferenceText(info.Name, info.Columns, flags, first, last);
            }
        }
        throw new UnsupportedFeatureException(
            $"a formula refers to a table (id {ident}) that the workbook does not hold");
    }

    internal static string StructuredReferenceText(
        string table, IReadOnlyList<string> columns, int flags, int first, int last)
    {
        int mode = flags & 0x3;
        if (mode == 3)
            throw new ArgumentException("invalid XLSB structured reference");
        var parts = new List<string>();
        foreach (var (bit, label) in new[]
        {
            (0x08, "#Headers"), (0x10, "#Data"), (0x20, "#Totals"), (0x04, "#All"), (0x40, "#This Row"),
        })
        {
            if ((flags & bit) != 0)
                parts.Add($"[{label}]");
        }
        if (mode != 0)
        {
            if (first < 0 || first > last || last >= columns.Count)
                throw new ArgumentException("invalid XLSB structured reference column");
            string EscapeColumn(string value)
            {
                var builder = new StringBuilder();
                foreach (char ch in value)
                {
                    if (ch is '\'' or '#' or '[' or ']' or '@')
                        builder.Append('\'');
                    builder.Append(ch);
                }
                return builder.ToString();
            }
            if (mode == 1)
            {
                parts.Add($"[{EscapeColumn(columns[first])}]");
            }
            else
            {
                parts.Add($"[{EscapeColumn(columns[first])}]:[{EscapeColumn(columns[last])}]");
            }
        }
        if (parts.Count == 0)
            return table;
        if (parts.Count == 1)
        {
            string text = parts[0];
            if (mode == 1 && text[1..^1] != text[1..^1].Trim())
                text = $"[{text}]";
            else if (mode == 2)
                text = $"[{text}]";
            return table + text;
        }
        return table + "[" + string.Join(",", parts) + "]";
    }

    internal static string QuoteSheetName(string title)
        => "'" + title.Replace("'", "''") + "'";

    /// <summary>
    /// The tables of a package by id, for structured references: owners come
    /// from each sheet's relationships, names and columns from the table parts.
    /// </summary>
    internal static List<XlsbTableInfo> BuildTableCatalog(
        Func<string, byte[]?> getPart,
        IEnumerable<string> partNames,
        IReadOnlyDictionary<string, string> sheetNameToPath)
    {
        var owners = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (title, sheetPath) in sheetNameToPath)
        {
            byte[]? rels = getPart(SheetRelsPath(sheetPath));
            if (rels is null)
                continue;
            foreach (var (_, type, target) in ParsePackageRelationships(rels))
            {
                if (type.EndsWith("/table", StringComparison.Ordinal))
                    owners[ResolveSheetTarget(sheetPath, target)] = title;
            }
        }

        var result = new List<XlsbTableInfo>();
        foreach (string partName in partNames)
        {
            if (!partName.StartsWith("xl/tables/", StringComparison.OrdinalIgnoreCase)
                || !partName.EndsWith(".bin", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }
            byte[]? data = getPart(partName);
            var parsed = data is null ? null : ParseTablePart(data);
            if (parsed is { } table && table.Name.Length > 0)
            {
                result.Add(new XlsbTableInfo(
                    table.Id,
                    table.Name,
                    table.Columns,
                    owners.TryGetValue(partName, out string? owner) ? owner : null));
            }
        }
        return result;
    }

    internal static string SheetRelsPath(string sheetPath)
    {
        int slash = sheetPath.LastIndexOf('/');
        return slash < 0
            ? "_rels/" + sheetPath + ".rels"
            : sheetPath[..slash] + "/_rels/" + sheetPath[(slash + 1)..] + ".rels";
    }

    internal static string ResolveSheetTarget(string sheetPath, string target)
    {
        if (target.StartsWith('/'))
            return NormalizePartPath(target[1..]);
        int slash = sheetPath.LastIndexOf('/');
        string directory = slash < 0 ? string.Empty : sheetPath[..slash];
        return NormalizePartPath(directory.Length == 0 ? target : directory + "/" + target);
    }

    internal static List<(string Id, string Type, string Target)> ParsePackageRelationships(byte[] relsBytes)
    {
        var result = new List<(string, string, string)>();
        using var stream = new MemoryStream(relsBytes);
        XDocument rels = XDocument.Load(stream);
        foreach (XElement element in rels.Descendants()
            .Where(node => node.Name.LocalName == "Relationship"))
        {
            result.Add((
                element.Attribute("Id")?.Value ?? string.Empty,
                element.Attribute("Type")?.Value ?? string.Empty,
                element.Attribute("Target")?.Value ?? string.Empty));
        }
        return result;
    }

    internal static (int Id, string Name, string[] Columns)? ParseTablePart(byte[] data)
    {
        int tableId = 0;
        string? tableName = null;
        var columns = new List<(int Index, string Name)>();
        foreach (var record in ReadRecords(data))
        {
            int length = record.DataEnd - record.DataStart;
            if (record.Id == 0x157 && length >= 68)
            {
                tableId = (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 20, 4));
                tableName = ReadWideString(data, record.DataStart + 64, out _);
            }
            else if (record.Id == 0x15B && length >= 28)
            {
                int index = (int)BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart, 4));
                _ = ReadWideString(data, record.DataStart + 24, out int next);
                string columnName = next + 4 <= record.DataEnd
                    ? ReadWideString(data, next, out _)
                    : string.Empty;
                columns.Add((index, columnName));
            }
        }
        if (tableName is null)
            return null;
        return (tableId, tableName, columns.OrderBy(column => column.Index).Select(column => column.Name).ToArray());
    }

    private static byte[] RecordBytes(int recordId, byte[] payload)
    {
        using var stream = new MemoryStream();
        TableRules.WriteBrtRecord(stream, (uint)recordId, payload);
        return stream.ToArray();
    }

    internal static byte[] ReplaceRecords(byte[] data, int[] targetIds, byte[] replacement, int[] beforeIds)
    {
        using var output = new MemoryStream();
        bool inserted = false;
        foreach (var record in ReadRecords(data))
        {
            if (targetIds.Contains(record.Id))
            {
                if (!inserted)
                {
                    output.Write(replacement, 0, replacement.Length);
                    inserted = true;
                }
            }
            else
            {
                if (!inserted && beforeIds.Contains(record.Id))
                {
                    output.Write(replacement, 0, replacement.Length);
                    inserted = true;
                }
                output.Write(data, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
        }
        if (!inserted)
            throw new ArgumentException("BIFF12 insertion point was not found");
        return output.ToArray();
    }

    private static void WriteUInt32(Stream stream, uint value)
    {
        Span<byte> bytes = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
        stream.Write(bytes);
    }

    private static void WriteInt32(Stream stream, int value)
    {
        Span<byte> bytes = stackalloc byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(bytes, value);
        stream.Write(bytes);
    }

    public List<byte[]> BuildNamePayloads()
    {
        var payloads = new List<byte[]>();
        int index = 0;
        while (index < _names.Count)
        {
            NameEntry entry = _names[index];
            if (entry.Definition is not null)
            {
                DefinedName definition = ResolveDefinition(entry.Definition);
                int scopeId = definition.LocalSheetId ?? -1;
                uint scopeValue = scopeId < 0 ? 0xFFFFFFFFu : (uint)scopeId;
                byte[] parsed = XlsbFormulaCompiler.Compile(
                    definition.Formula,
                    this,
                    sheet: definition.Scope,
                    nameFormula: true);
                byte[]? comment = string.IsNullOrEmpty(definition.Comment)
                    ? null
                    : WideString(definition.Comment!);
                entry.Raw = BuildNamePayload(
                    entry.Flags,
                    scopeValue,
                    definition.Name,
                    parsed,
                    comment);
            }
            if (entry.Raw is null)
                throw new ArgumentException($"formula references undefined name '{entry.Name}'");
            payloads.Add(entry.Raw);
            index++;
        }
        return payloads;
    }

    internal DefinedName ResolveDefinition(DefinedName definition)
    {
        IReadOnlyList<string> sheets = Sheets;
        if (definition.Scope is null && definition.LocalSheetId is null)
            return definition;
        if (definition.Scope is not null)
        {
            int index = -1;
            for (int i = 0; i < sheets.Count; i++)
            {
                if (string.Equals(sheets[i], definition.Scope, StringComparison.Ordinal))
                {
                    index = i;
                    break;
                }
            }
            if (index < 0)
                throw new KeyNotFoundException($"Worksheet not found: {definition.Scope}");
            if (definition.LocalSheetId is int local && local != index)
                throw new ArgumentException($"scope '{definition.Scope}' is not sheet number {local}");
            return new DefinedName(
                definition.Name,
                definition.Formula,
                definition.Scope,
                localSheetId: index,
                definition.Hidden,
                definition.Comment);
        }
        int sheetId = definition.LocalSheetId!.Value;
        if (sheetId >= sheets.Count)
            throw new KeyNotFoundException($"Worksheet not found: number {sheetId}");
        return new DefinedName(
            definition.Name,
            definition.Formula,
            sheets[sheetId],
            localSheetId: sheetId,
            definition.Hidden,
            definition.Comment);
    }

    public static string FutureFunctionName(string name)
    {
        string bare = name;
        if (bare.StartsWith("_XLFN.", StringComparison.Ordinal))
            bare = bare[6..];
        else if (bare.StartsWith("_xlfn.", StringComparison.Ordinal))
            bare = bare[6..];
        if (bare.StartsWith("_xlws.", StringComparison.Ordinal))
            bare = bare[6..];
        else if (bare.StartsWith("_XLWS.", StringComparison.Ordinal))
            bare = bare[6..];
        if (XlsbFormulaFunctions.XlwsFunctions.Contains(bare.ToUpperInvariant()))
            return "_xlfn._xlws." + bare;
        return "_xlfn." + bare;
    }

    private static byte[] BuildSyntheticNamePayload(string name, uint flags)
    {
        byte[] parsed = ParsedFormula(new byte[] { 0x1c, 0x1d });
        using var payload = new MemoryStream();
        payload.Write(BitConverter.GetBytes(flags));
        payload.WriteByte(0);
        payload.Write(BitConverter.GetBytes(0xFFFFFFFFu));
        byte[] wideName = WideString(name);
        payload.Write(wideName, 0, wideName.Length);
        payload.Write(parsed, 0, parsed.Length);
        for (int i = 0; i < 20; i++)
            payload.WriteByte(0xFF);
        return payload.ToArray();
    }

    internal static byte[] BuildNamePayload(uint flags, uint scope, string name, byte[] parsed, byte[]? comment)
    {
        using var payload = new MemoryStream();
        payload.Write(BitConverter.GetBytes(flags));
        payload.WriteByte(0);
        payload.Write(BitConverter.GetBytes(scope));
        byte[] wideName = WideString(name);
        payload.Write(wideName, 0, wideName.Length);
        payload.Write(parsed, 0, parsed.Length);
        if (comment is null)
        {
            payload.Write(BitConverter.GetBytes(0xFFFFFFFFu));
        }
        else
        {
            payload.Write(comment, 0, comment.Length);
        }
        return payload.ToArray();
    }

    internal static byte[] WideString(string value)
    {
        byte[] encoded = Encoding.Unicode.GetBytes(value);
        byte[] result = new byte[4 + encoded.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(0, 4), (uint)value.Length);
        encoded.CopyTo(result.AsSpan(4));
        return result;
    }

    internal static byte[] ParsedFormula(byte[] tokens, byte[]? extra = null)
    {
        extra ??= Array.Empty<byte>();
        if (tokens.Length == 0 || tokens.Length > 16384)
            throw new ArgumentException("XLSB formula token length exceeds the BIFF12 limit");
        byte[] result = new byte[4 + tokens.Length + 4 + extra.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(0, 4), (uint)tokens.Length);
        tokens.CopyTo(result.AsSpan(4));
        BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(4 + tokens.Length, 4), (uint)extra.Length);
        extra.CopyTo(result.AsSpan(8 + tokens.Length));
        return result;
    }
}

/// <summary>Compiles formula text into BIFF12 parsed formula tokens (MS-XLSB).</summary>
internal static class XlsbFormulaCompiler
{
    private const int MaxFormulaLength = 8192;

    private static readonly Regex LexRegex = new(
        "\\G\\s+"
        + "|\"(?:[^\"]|\"\")*\""
        + "|'(?:[^']|'')*'"
        + "|#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\\?|NUM!|N/A|GETTING_DATA)"
        + "|(?:(?:\\$?[A-Za-z]{1,3}\\$?[1-9]\\d*(?::\\$?[A-Za-z]{1,3}\\$?[1-9]\\d*)?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?[1-9]\\d*:\\$?[1-9]\\d*))(?!\\w|\\.)"
        + "|(?:(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[Ee][+-]?\\d+)?)"
        + "|(?:[^\\W\\d][\\w.]*)"
        + "|(?:\\\\[\\w.]*)"
        + "|(?:<>|<=|>=|[+\\-*/^&%=<>(),!:])",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly Regex TableNameRegex = new(@"\A[^\W\d][\w.]*\z", RegexOptions.CultureInvariant);
    private static readonly Regex AddressRegex = new(
        @"\A(?:\$?[A-Za-z]{1,3}\$?[1-9]\d*(?::\$?[A-Za-z]{1,3}\$?[1-9]\d*)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9]\d*:\$?[1-9]\d*)\z",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex NumberRegex = new(
        @"\A(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?\z",
        RegexOptions.CultureInvariant);
    private static readonly Regex CellPartRegex = new(
        @"\A(\$?)([A-Za-z]+)(\$?)(\d+)\z",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex RelativePartRegex = new(
        @"\A(\$?)([A-Za-z]*)(\$?)(\d*)\z",
        RegexOptions.CultureInvariant);

    private static readonly Dictionary<string, byte> ErrorCodeByName = new(StringComparer.Ordinal)
    {
        ["#NULL!"] = 0,
        ["#DIV/0!"] = 7,
        ["#VALUE!"] = 15,
        ["#REF!"] = 23,
        ["#NAME?"] = 29,
        ["#NUM!"] = 36,
        ["#N/A"] = 42,
        ["#GETTING_DATA"] = 43,
    };
    private static readonly Dictionary<string, int> Precedence = new(StringComparer.Ordinal)
    {
        [","] = 1,
        ["="] = 2,
        ["<"] = 2,
        [">"] = 2,
        ["<="] = 2,
        [">="] = 2,
        ["<>"] = 2,
        ["&"] = 3,
        ["+"] = 4,
        ["-"] = 4,
        ["*"] = 5,
        ["/"] = 5,
        ["^"] = 6,
        [" "] = 9,
        [":"] = 10,
    };
    private static readonly Dictionary<string, byte> BinaryOpIds = new(StringComparer.Ordinal)
    {
        ["+"] = 3,
        ["-"] = 4,
        ["*"] = 5,
        ["/"] = 6,
        ["^"] = 7,
        ["&"] = 8,
        ["<"] = 9,
        ["<="] = 10,
        ["="] = 11,
        [">="] = 12,
        [">"] = 13,
        ["<>"] = 14,
        [" "] = 15,
        [","] = 16,
        [":"] = 17,
    };

    private abstract record Node;
    private sealed record NumberNode(string Text) : Node;
    private sealed record StringNode(string Text) : Node;
    private sealed record BoolNode(bool Value) : Node;
    private sealed record ErrorNode(string Label) : Node;
    private sealed record MissingNode : Node;
    private sealed record ReferenceNode(string Reference, string? Sheet) : Node;
    private sealed record TableNode(string Name, string Spec) : Node;
    private sealed record NameNode(string Name, string? Sheet) : Node;
    private sealed record ParenNode(Node Inner) : Node;
    private sealed record PercentNode(Node Inner) : Node;
    private sealed record UnaryNode(string Operator, Node Operand) : Node;
    private sealed record BinaryNode(string Operator, Node Left, Node Right) : Node;
    private sealed record FunctionNode(string Name, List<Node> Arguments) : Node;
    private sealed record CallNode(Node Callee, List<Node> Arguments) : Node;

    private enum LexTokenKind
    {
        String,
        Sheet,
        Error,
        Word,
        Operator,
        Structured,
    }

    private sealed record LexToken(
        LexTokenKind Kind,
        string Text,
        string? TableName = null,
        string? TableSpec = null);

    private sealed class Parser
    {
        private readonly string _text;
        private readonly List<LexToken> _tokens = new();
        private readonly int _sentinelIndex;
        private int _index;

        public Parser(string text)
        {
            _text = text.StartsWith('=') ? text[1..] : text;
            int position = 0;
            while (position < _text.Length)
            {
                Match match = LexRegex.Match(_text, position);
                if (!match.Success || match.Length == 0)
                    throw SyntaxError(_text, position);
                string token = match.Value;
                position += token.Length;
                if (char.IsWhiteSpace(token[0]))
                    continue;

                if (position < _text.Length && _text[position] == '[' && TableNameRegex.IsMatch(token))
                {
                    string spec = ScanGroup(_text, position, out int after);
                    position = after;
                    _tokens.Add(new LexToken(LexTokenKind.Structured, token, token, spec));
                    continue;
                }

                if (token.StartsWith('"'))
                    _tokens.Add(new LexToken(LexTokenKind.String, token));
                else if (token.StartsWith('\''))
                    _tokens.Add(new LexToken(LexTokenKind.Sheet, token));
                else if (token.StartsWith('#'))
                    _tokens.Add(new LexToken(LexTokenKind.Error, token.ToUpperInvariant()));
                else if (IsOperatorToken(token))
                    _tokens.Add(new LexToken(LexTokenKind.Operator, token));
                else
                    _tokens.Add(new LexToken(LexTokenKind.Word, token));
            }
            _sentinelIndex = _tokens.Count;
        }

        private static bool IsOperatorToken(string token) => token switch
        {
            "<>" or "<=" or ">=" or "+" or "-" or "*" or "/" or "^" or "&" or "%" or "=" or "<" or ">"
                or "(" or ")" or "," or "!" or ":" => true,
            _ => false,
        };

        private static string ScanGroup(string text, int start, out int after)
        {
            int depth = 0;
            int index = start;
            while (index < text.Length)
            {
                char ch = text[index];
                if (ch == '\'')
                {
                    index += 2;
                    continue;
                }
                if (ch == '[')
                    depth++;
                else if (ch == ']')
                {
                    depth--;
                    if (depth == 0)
                    {
                        after = index + 1;
                        return text.Substring(start + 1, index - start - 1);
                    }
                }
                index++;
            }
            throw SyntaxError(text, start);
        }

        private static UnsupportedFeatureException SyntaxError(string text, int end)
        {
            int start = Math.Min(Math.Max(end, 0), text.Length);
            string snippet = text.Substring(start, Math.Min(24, text.Length - start));
            string message = $"unsupported XLSB formula syntax near '{snippet}'";
            int hintStart = Math.Max(end - 1, 0);
            string hintSnippet = text.Substring(hintStart, Math.Min(24, text.Length - hintStart));
            if (hintSnippet.Contains('['))
            {
                message += " (a structured reference is written Table[Column], " +
                    "Table[[#Totals],[Column]] or Table[@Column]: a bare [Column] needs its table name)";
            }
            return new UnsupportedFeatureException(message);
        }

        private LexToken? Peek() => _index < _sentinelIndex ? _tokens[_index] : null;

        private LexToken Pop()
        {
            LexToken? token = Peek();
            if (token is null)
                throw new ArgumentException("unexpected end of XLSB formula");
            _index++;
            return token;
        }

        public Node Parse()
        {
            Node tree = Expression(0);
            LexToken? rest = Peek();
            if (rest is not null)
                throw new UnsupportedFeatureException($"unsupported XLSB formula token '{rest.Text}'");
            return tree;
        }

        private Node Expression(int minimum = 0)
        {
            Node left = Primary();
            while (Peek() is { Kind: LexTokenKind.Operator, Text: "(" })
            {
                Pop();
                left = new CallNode(left, ArgumentList());
            }
            while (true)
            {
                LexToken? token = Peek();
                if (token is { Kind: LexTokenKind.Operator, Text: "%" })
                {
                    Pop();
                    left = new PercentNode(left);
                    continue;
                }
                int precedence = token is not null && token.Kind == LexTokenKind.Operator
                    && Precedence.TryGetValue(token.Text, out int found)
                    ? found
                    : -1;
                if (precedence < minimum)
                    break;
                string op = Pop().Text;
                Node right = Expression(precedence + 1);
                left = new BinaryNode(op, left, right);
            }
            return left;
        }

        private Node Primary()
        {
            LexToken token = Pop();
            if (token.Kind == LexTokenKind.Structured)
                return new TableNode(token.TableName!, token.TableSpec!);
            if (token.Kind == LexTokenKind.Operator && token.Text is "+" or "-")
                return new UnaryNode(token.Text, Expression(7));
            if (token.Kind == LexTokenKind.Operator && token.Text == "(")
            {
                Node inner = Expression(0);
                LexToken close = Pop();
                if (close.Kind != LexTokenKind.Operator || close.Text != ")")
                    throw new ArgumentException("missing closing parenthesis");
                return new ParenNode(inner);
            }
            if (token.Kind == LexTokenKind.String)
                return new StringNode(token.Text[1..^1].Replace("\"\"", "\""));
            if (token.Kind == LexTokenKind.Error)
                return new ErrorNode(token.Text.ToUpperInvariant());
            return NameOrValue(token);
        }

        private Node NameOrValue(LexToken token)
        {
            string? sheet = null;
            if (Peek() is { Kind: LexTokenKind.Operator, Text: "!" })
            {
                Pop();
                sheet = token.Kind == LexTokenKind.Sheet
                    ? token.Text[1..^1].Replace("''", "'")
                    : token.Text;
                token = Pop();
            }
            if (sheet is null && Peek() is { Kind: LexTokenKind.Operator, Text: "(" })
            {
                Pop();
                return new FunctionNode(token.Text.ToUpperInvariant(), ArgumentList());
            }
            if (AddressRegex.IsMatch(token.Text))
                return new ReferenceNode(token.Text, sheet);
            if (NumberRegex.IsMatch(token.Text))
                return new NumberNode(token.Text);
            if (sheet is null
                && (token.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase)
                    || token.Text.Equals("FALSE", StringComparison.OrdinalIgnoreCase)))
            {
                return new BoolNode(token.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase));
            }
            return new NameNode(token.Text, sheet);
        }

        private List<Node> ArgumentList()
        {
            var args = new List<Node>();
            if (!(Peek() is { Kind: LexTokenKind.Operator, Text: ")" }))
            {
                while (true)
                {
                    LexToken? next = Peek();
                    if (next is { Kind: LexTokenKind.Operator, Text: "," or ")" })
                        args.Add(new MissingNode());
                    else
                        args.Add(Expression(2));
                    if (!(Peek() is { Kind: LexTokenKind.Operator, Text: "," }))
                        break;
                    Pop();
                }
            }
            LexToken close = Pop();
            if (close.Kind != LexTokenKind.Operator || close.Text != ")")
                throw new ArgumentException("invalid function argument list");
            return args;
        }
    }

    public static byte[] Compile(
        string text,
        XlsbFormulaContext context,
        string? sheet = null,
        int originColumn = 0,
        int originRow = 0,
        bool nameFormula = false,
        bool cellRelative = false,
        string? operand = null,
        XlsbCompileStats? stats = null)
    {
        if (text is null || text.Length == 0 || text.Length > MaxFormulaLength)
            throw new ArgumentException("invalid XLSB formula text or length");
        Node tree = new Parser(text).Parse();
        var compiler = new Compiler(
            context,
            sheet,
            (originColumn, originRow),
            nameFormula,
            cellRelative);
        byte[] tokens = compiler.Compile(tree, operand);
        if (stats is not null)
            stats.References = compiler.References;
        return XlsbFormulaContext.ParsedFormula(tokens);
    }

    private sealed class Compiler
    {
        private readonly XlsbFormulaContext _context;
        private readonly string? _sheet;
        private readonly (int Column, int Row) _origin;
        private readonly bool _nameFormula;
        private readonly bool _cellRelative;
        private bool _volatile;

        public int References { get; private set; }

        public Compiler(
            XlsbFormulaContext context,
            string? sheet,
            (int Column, int Row) origin,
            bool nameFormula,
            bool cellRelative)
        {
            _context = context;
            _sheet = sheet;
            _origin = origin;
            _nameFormula = nameFormula;
            _cellRelative = cellRelative;
        }

        public byte[] Compile(Node tree, string? operand)
        {
            string top = operand ?? (_nameFormula ? "R" : "V");
            byte[] tokens = Emit(tree, top);
            if (_volatile)
            {
                byte[] prefixed = new byte[4 + tokens.Length];
                prefixed[0] = 0x19;
                prefixed[1] = 0x01;
                tokens.CopyTo(prefixed, 4);
                tokens = prefixed;
            }
            return tokens;
        }

        private byte[] Emit(Node node, string operand = "V")
        {
            switch (node)
            {
                case NumberNode number:
                    return EmitNumber(number.Text);
                case StringNode str:
                    return EmitString(str.Text);
                case BoolNode boolean:
                    return new byte[] { 0x1d, (byte)(boolean.Value ? 1 : 0) };
                case ErrorNode error:
                    return EmitError(error.Label);
                case MissingNode:
                    return new byte[] { 0x16 };
                case ReferenceNode reference:
                    References++;
                    return EncodeReference(
                        reference.Reference,
                        reference.Sheet,
                        _context,
                        operand,
                        _origin,
                        _nameFormula,
                        _cellRelative);
                case TableNode table:
                    return TableToken(table.Name, table.Spec, operand);
                case NameNode name:
                    return EmitName(name, operand);
                case ParenNode paren:
                    return Join(Emit(paren.Inner, operand), new byte[] { 0x15 });
                case PercentNode percent:
                    return Join(Emit(percent.Inner), new byte[] { 0x14 });
                case UnaryNode unary:
                    return Join(Emit(unary.Operand), new byte[] { unary.Operator == "+" ? (byte)0x12 : (byte)0x13 });
                case BinaryNode binary:
                    string argType = binary.Operator is "," or " " or ":" ? "R" : "V";
                    return Join(
                        Emit(binary.Left, argType),
                        Emit(binary.Right, argType),
                        new byte[] { BinaryOpIds[binary.Operator] });
                case FunctionNode function:
                    return EmitFunction(function, operand);
                case CallNode call:
                    return EmitCall(call, operand);
                default:
                    throw new UnsupportedFeatureException("unsupported XLSB formula node");
            }
        }

        private byte[] TableToken(string table, string? spec, string operand)
        {
            References++;
            if (_nameFormula)
            {
                throw new UnsupportedFeatureException(
                    "a defined name cannot refer to a table: Excel does not accept a structured reference in a name");
            }
            return EncodeTable(table, spec, _context, operand);
        }

        private static byte[] EmitNumber(string text)
        {
            double value = double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);
            if (!double.IsFinite(value))
                throw new ArgumentException("XLSB formula numeric constants must be finite");
            if (value >= 0 && value <= 65535 && value == Math.Truncate(value))
            {
                byte[] result = new byte[3];
                result[0] = 0x1e;
                BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(1, 2), (ushort)value);
                return result;
            }
            byte[] number = new byte[9];
            number[0] = 0x1f;
            BinaryPrimitives.WriteDoubleLittleEndian(number.AsSpan(1, 8), value);
            return number;
        }

        private static byte[] EmitString(string text)
        {
            byte[] data = Encoding.Unicode.GetBytes(text);
            int units = data.Length / 2;
            if (units > 255)
                throw new ArgumentException("XLSB formula string literals are limited to 255 UTF-16 units");
            byte[] result = new byte[3 + data.Length];
            result[0] = 0x17;
            BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(1, 2), (ushort)units);
            data.CopyTo(result.AsSpan(3));
            return result;
        }

        private static byte[] EmitError(string label)
        {
            if (!ErrorCodeByName.TryGetValue(label, out byte code))
                throw new ArgumentException($"unsupported error literal '{label}'");
            return new byte[] { 0x1c, code };
        }

        private byte[] EmitName(NameNode node, string operand)
        {
            if (node.Sheet is null && _context.HasTable(node.Name))
                return TableToken(node.Name, null, operand);
            int index;
            if (node.Sheet is null && node.Name.StartsWith("_xlpm.", StringComparison.Ordinal))
            {
                index = _context.LambdaName(node.Name);
            }
            else
            {
                index = _context.NameReference(
                    node.Name,
                    node.Sheet ?? _sheet,
                    qualified: node.Sheet is not null);
            }
            byte token = operand == "R" ? (byte)0x23 : operand == "A" ? (byte)0x63 : (byte)0x43;
            byte[] result = new byte[5];
            result[0] = token;
            BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(1, 4), (uint)(index + 1));
            return result;
        }

        private static int ResultClass(string operand) => operand == "R" ? 0x20 : operand == "A" ? 0x60 : 0x40;

        private byte[] EmitFunction(FunctionNode node, string operand)
        {
            string function = node.Name;
            List<Node> args = node.Arguments;
            string baseName = function.StartsWith("_XLFN.", StringComparison.Ordinal) ? function[6..] : function;
            int resultClass = ResultClass(operand);
            if (!XlsbFormulaFunctions.ByName.TryGetValue(baseName, out XlsbFormulaFunctions.FunctionInfo info))
                return EmitFutureFunction(function, baseName, args, resultClass);

            if (XlsbFormulaFunctions.VolatileFunctions.Contains(baseName))
                _volatile = true;
            if (args.Count < info.MinArgs || args.Count > info.MaxArgs)
            {
                throw new ArgumentException(
                    $"{function} expects {info.MinArgs}..{info.MaxArgs} arguments");
            }
            var encoded = new List<byte[]>(args.Count);
            for (int index = 0; index < args.Count; index++)
            {
                encoded.Add(Emit(args[index], ArgumentClass(info.Id, index, info.Classes)));
            }
            byte[] ending;
            if (info.FixedArgs is int fixedArgs)
            {
                ending = new byte[3];
                ending[0] = (byte)(resultClass | 1);
                BinaryPrimitives.WriteUInt16LittleEndian(ending.AsSpan(1, 2), (ushort)info.Id);
            }
            else
            {
                ending = new byte[4];
                ending[0] = (byte)(resultClass | 2);
                ending[1] = (byte)args.Count;
                BinaryPrimitives.WriteUInt16LittleEndian(ending.AsSpan(2, 2), (ushort)info.Id);
            }
            if (info.Id == 1)
                return EmitIf(encoded, ending);
            if (info.Id == 480)
                return EmitIfError(encoded, ending);
            if (info.Id == 100)
                return EmitChoose(encoded, ending);
            return Join(encoded.Append(ending));
        }

        private byte[] EmitFutureFunction(string function, string baseName, List<Node> args, int resultClass)
        {
            if (!XlsbFormulaFunctions.FutureFunctions.Contains(baseName))
                throw new UnsupportedFeatureException($"unsupported XLSB function '{function}'");
            int index = _context.FutureFunction(function);
            if (args.Count > 254)
                throw new ArgumentException("too many XLSB function arguments");
            using var stream = new MemoryStream();
            stream.WriteByte(0x23);
            Span<byte> indexBytes = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(indexBytes, (uint)(index + 1));
            stream.Write(indexBytes);
            foreach (Node arg in args)
            {
                byte[] bytes = Emit(arg, "R");
                stream.Write(bytes, 0, bytes.Length);
            }
            stream.WriteByte((byte)(resultClass | 2));
            stream.WriteByte((byte)(args.Count + 1));
            stream.WriteByte(0xFF);
            stream.WriteByte(0x00);
            return stream.ToArray();
        }

        private static string ArgumentClass(int identifier, int index, string classes)
        {
            if (identifier == 481)
                return index % 2 == 0 ? "R" : "V";
            if (identifier is 482 or 484)
                return index == 0 || index % 2 != 0 ? "R" : "V";
            if (string.IsNullOrEmpty(classes))
                return "V";
            return classes[Math.Min(index, classes.Length - 1)].ToString();
        }

        private static byte[] EmitIf(List<byte[]> encoded, byte[] ending)
        {
            byte[] yes = encoded[1];
            byte[] no = encoded.Count == 3 ? encoded[2] : Array.Empty<byte>();
            using var firstGoto = new MemoryStream();
            firstGoto.WriteByte(0x19);
            firstGoto.WriteByte(0x08);
            int offset = no.Length + (no.Length > 0 ? 4 : 0) + ending.Length - 1;
            firstGoto.WriteByte((byte)(offset & 0xFF));
            firstGoto.WriteByte((byte)((offset >> 8) & 0xFF));
            byte[] lastGoto;
            if (no.Length > 0)
            {
                lastGoto = new byte[4];
                lastGoto[0] = 0x19;
                lastGoto[1] = 0x08;
                BinaryPrimitives.WriteUInt16LittleEndian(lastGoto.AsSpan(2, 2), (ushort)(ending.Length - 1));
            }
            else
            {
                lastGoto = Array.Empty<byte>();
            }
            using var yesJump = new MemoryStream();
            yesJump.WriteByte(0x19);
            yesJump.WriteByte(0x02);
            int yesOffset = yes.Length + 4;
            yesJump.WriteByte((byte)(yesOffset & 0xFF));
            yesJump.WriteByte((byte)((yesOffset >> 8) & 0xFF));
            return Join(new[]
            {
                encoded[0],
                yesJump.ToArray(),
                yes,
                firstGoto.ToArray(),
                no,
                lastGoto,
                ending,
            });
        }

        private static byte[] EmitIfError(List<byte[]> encoded, byte[] ending)
        {
            using var stream = new MemoryStream();
            stream.Write(encoded[0], 0, encoded[0].Length);
            stream.WriteByte(0x19);
            stream.WriteByte(0x80);
            stream.WriteByte((byte)(encoded[1].Length & 0xFF));
            stream.WriteByte((byte)((encoded[1].Length >> 8) & 0xFF));
            stream.Write(encoded[1], 0, encoded[1].Length);
            stream.WriteByte(0x19);
            stream.WriteByte(0x08);
            int offset = ending.Length - 1;
            stream.WriteByte((byte)(offset & 0xFF));
            stream.WriteByte((byte)((offset >> 8) & 0xFF));
            stream.Write(ending, 0, ending.Length);
            return stream.ToArray();
        }

        private static byte[] EmitChoose(List<byte[]> encoded, byte[] ending)
        {
            List<byte[]> alternatives = encoded.GetRange(1, encoded.Count - 1);
            var offsets = new List<int> { 2 * (alternatives.Count + 1) };
            foreach (byte[] branch in alternatives)
                offsets.Add(offsets[^1] + branch.Length + 4);
            using var stream = new MemoryStream();
            stream.Write(encoded[0], 0, encoded[0].Length);
            stream.WriteByte(0x19);
            stream.WriteByte(0x04);
            stream.WriteByte((byte)(alternatives.Count & 0xFF));
            stream.WriteByte((byte)((alternatives.Count >> 8) & 0xFF));
            foreach (int offset in offsets)
            {
                stream.WriteByte((byte)(offset & 0xFF));
                stream.WriteByte((byte)((offset >> 8) & 0xFF));
            }
            for (int index = 0; index < alternatives.Count; index++)
            {
                byte[] branch = alternatives[index];
                int remaining = ending.Length - 1;
                for (int next = index + 1; next < alternatives.Count; next++)
                    remaining += alternatives[next].Length + 4;
                stream.Write(branch, 0, branch.Length);
                stream.WriteByte(0x19);
                stream.WriteByte(0x08);
                stream.WriteByte((byte)(remaining & 0xFF));
                stream.WriteByte((byte)((remaining >> 8) & 0xFF));
            }
            stream.Write(ending, 0, ending.Length);
            return stream.ToArray();
        }

        private byte[] EmitCall(CallNode node, string operand)
        {
            int resultClass = ResultClass(operand);
            if (node.Arguments.Count + 1 > 254)
                throw new ArgumentException("too many XLSB function arguments");
            using var stream = new MemoryStream();
            byte[] callee = Emit(node.Callee, "R");
            stream.Write(callee, 0, callee.Length);
            foreach (Node arg in node.Arguments)
            {
                byte[] bytes = Emit(arg, "R");
                stream.Write(bytes, 0, bytes.Length);
            }
            stream.WriteByte((byte)(resultClass | 2));
            stream.WriteByte((byte)(node.Arguments.Count + 1));
            stream.WriteByte(0xFF);
            stream.WriteByte(0x00);
            return stream.ToArray();
        }
    }

    private static byte[] Join(params byte[][] parts)
        => Join((IEnumerable<byte[]>)parts);

    private static byte[] Join(IEnumerable<byte[]> parts)
    {
        using var stream = new MemoryStream();
        foreach (byte[] part in parts)
            stream.Write(part, 0, part.Length);
        return stream.ToArray();
    }

    private static byte[] EncodeReference(
        string reference,
        string? sheet,
        XlsbFormulaContext context,
        string operand,
        (int Column, int Row) origin,
        bool nameFormula,
        bool cellRelative)
    {
        byte kind = operand == "R" ? (byte)0x20 : operand == "A" ? (byte)0x60 : (byte)0x40;
        bool relativeToken = cellRelative && sheet is null && IsRelative(reference);
        bool offsets = nameFormula || relativeToken;
        if (reference.Contains(':'))
        {
            string[] parts = reference.Split(':');
            if (parts.Length != 2)
                throw new ArgumentException($"invalid cell reference '{reference}'");
            string a = parts[0];
            string b = parts[1];
            if (!a.Any(char.IsAsciiDigit))
            {
                a += "$1";
                b += "$1048576";
            }
            else if (!a.Any(char.IsAsciiLetter))
            {
                a = "$A" + a;
                b = "$XFD" + b;
            }
            (int firstRow, ushort firstColumn) = Location(a, offsets, origin);
            (int lastRow, ushort lastColumn) = Location(b, offsets, origin);
            byte areaToken = (byte)(kind | (sheet is not null ? 0x1B : relativeToken ? 0x0D : 0x05));
            using var stream = new MemoryStream();
            stream.WriteByte(areaToken);
            if (sheet is not null)
            {
                Span<byte> sheetIndex = stackalloc byte[2];
                BinaryPrimitives.WriteUInt16LittleEndian(sheetIndex, (ushort)context.SheetReference(sheet));
                stream.Write(sheetIndex);
            }
            Span<byte> payload = stackalloc byte[12];
            BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(0, 4), firstRow);
            BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(4, 4), lastRow);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(8, 2), firstColumn);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(10, 2), lastColumn);
            stream.Write(payload);
            return stream.ToArray();
        }
        else
        {
            (int row, ushort column) = Location(reference, offsets, origin);
            byte cellToken = (byte)(kind | (sheet is not null ? 0x1A : relativeToken ? 0x0C : 0x04));
            using var stream = new MemoryStream();
            stream.WriteByte(cellToken);
            if (sheet is not null)
            {
                Span<byte> sheetIndex = stackalloc byte[2];
                BinaryPrimitives.WriteUInt16LittleEndian(sheetIndex, (ushort)context.SheetReference(sheet));
                stream.Write(sheetIndex);
            }
            Span<byte> payload = stackalloc byte[6];
            BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(0, 4), row);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(4, 2), column);
            stream.Write(payload);
            return stream.ToArray();
        }
    }

    private static bool IsRelative(string reference)
    {
        foreach (string part in reference.Split(':'))
        {
            Match match = RelativePartRegex.Match(part);
            if (!match.Success)
                throw new ArgumentException($"not an A1 reference: '{reference}'");
            if ((match.Groups[2].Length > 0 && match.Groups[1].Length == 0)
                || (match.Groups[4].Length > 0 && match.Groups[3].Length == 0))
            {
                return true;
            }
        }
        return false;
    }

    private static (int Row, ushort ColumnWithFlags) Location(
        string reference,
        bool relativeOffsets,
        (int Column, int Row) origin)
    {
        Match match = CellPartRegex.Match(reference);
        if (!match.Success)
            throw new ArgumentException($"invalid cell reference '{reference}'");
        string letters = match.Groups[2].Value;
        if (letters.Length is 0 or > 3)
            throw new ArgumentException($"invalid cell reference '{reference}'");
        long column = 0;
        foreach (char ch in letters)
            column = column * 26 + (char.ToUpperInvariant(ch) - 'A' + 1);
        if (column < 1 || column > 16384)
            throw new ArgumentException($"invalid cell reference '{reference}'");
        if (!int.TryParse(match.Groups[4].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int row)
            || row < 1 || row > 1_048_576)
        {
            throw new ArgumentException($"invalid cell reference '{reference}'");
        }
        int col = checked((int)column - 1);
        row -= 1;
        bool colRelative = match.Groups[1].Length == 0;
        bool rowRelative = match.Groups[3].Length == 0;
        if (relativeOffsets)
        {
            if (colRelative)
                col = (col - origin.Column) & 0x3FFF;
            if (rowRelative)
                row = (row - origin.Row) & 0xFFFFF;
        }
        int flags = (colRelative ? 1 << 14 : 0) | (rowRelative ? 1 << 15 : 0);
        return (row, (ushort)(col | flags));
    }

    private static byte[] EncodeTable(
        string table,
        string? spec,
        XlsbFormulaContext context,
        string operand)
    {
        XlsbTableInfo info = context.TableForFormula(table);
        List<string> columns = info.Columns.ToList();
        List<string> keywords;
        List<string>? names;
        if (spec is not null)
            (keywords, names) = ParseSpec(spec);
        else
            (keywords, names) = (new List<string>(), null);

        int mode = 0;
        int first = 0;
        int last = 0;
        if (names is not null)
        {
            var positions = new List<int>();
            foreach (string column in names)
            {
                int index = -1;
                for (int i = 0; i < columns.Count; i++)
                {
                    if (columns[i].Equals(column, StringComparison.OrdinalIgnoreCase))
                    {
                        index = i;
                        break;
                    }
                }
                if (index < 0)
                    throw new ArgumentException($"table '{table}' has no column '{column}'");
                positions.Add(index);
            }
            if (positions.Count == 1)
            {
                mode = 1;
                first = last = positions[0];
            }
            else
            {
                if (positions[0] > positions[1])
                    throw new ArgumentException($"the columns of {table}[{spec}] are out of order");
                mode = 2;
                first = positions[0];
                last = positions[1];
            }
        }

        int flags = mode;
        foreach (string keyword in keywords)
            flags |= KeywordBits[keyword];
        if (keywords.Contains("#THIS ROW"))
            flags |= 0x0200;
        if (operand != "R")
            flags |= 0x0400;

        using var stream = new MemoryStream();
        stream.WriteByte(0x18);
        stream.WriteByte(0x19);
        Span<byte> payload = stackalloc byte[12];
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(0, 2), (ushort)context.SheetReference(info.SheetTitle!));
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(2, 2), (ushort)flags);
        BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(4, 4), info.Id);
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(8, 2), (ushort)first);
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(10, 2), (ushort)last);
        stream.Write(payload);
        return stream.ToArray();
    }

    private static readonly Dictionary<string, int> KeywordBits = new(StringComparer.Ordinal)
    {
        ["#ALL"] = 0x04,
        ["#HEADERS"] = 0x08,
        ["#DATA"] = 0x10,
        ["#TOTALS"] = 0x20,
        ["#THIS ROW"] = 0x40,
    };

    private static (List<string> Keywords, List<string>? Columns) ParseSpec(string spec)
    {
        string body = spec;
        bool thisRow = body.StartsWith('@');
        if (thisRow)
            body = body[1..];
        var keywords = new List<string>();
        if (thisRow)
            keywords.Add("#THIS ROW");
        if (body.Length == 0)
        {
            if (thisRow)
                return (keywords, null);
            throw new ArgumentException("an empty structured reference");
        }
        List<List<string>> groups = body.StartsWith('[') ? BracketGroups(body) : new List<List<string>> { new() { body } };
        List<string>? columns = null;
        foreach (List<string> group in groups)
        {
            if (group.Count == 1 && group[0].StartsWith('#'))
            {
                string keyword = group[0].ToUpperInvariant();
                if (!KeywordBits.ContainsKey(keyword))
                    throw new ArgumentException($"unknown keyword '{group[0]}' in a structured reference");
                if (!keywords.Contains(keyword))
                    keywords.Add(keyword);
                continue;
            }
            if (group.Any(item => item.StartsWith('#')))
                throw new ArgumentException($"a keyword cannot be part of a range of columns: [{body}]");
            if (columns is not null)
                throw new ArgumentException("a structured reference names one column, or one range of columns");
            columns = group.Select(UnescapeColumn).ToList();
        }
        CheckRowKeywords(keywords, body);
        return (keywords, columns);
    }

    private static void CheckRowKeywords(List<string> keywords, string spec)
    {
        var unique = new HashSet<string>(keywords, StringComparer.Ordinal);
        if (unique.Contains("#ALL") && unique.Count > 1)
            throw new ArgumentException($"#All cannot be combined with another row keyword: [{spec}]");
        if (unique.Contains("#THIS ROW") && unique.Count > 1)
            throw new ArgumentException($"#This Row cannot be combined with another row keyword: [{spec}]");
        if (unique.Contains("#HEADERS") && unique.Contains("#TOTALS"))
            throw new ArgumentException($"#Headers and #Totals need #Data between them: [{spec}]");
    }

    private static string UnescapeColumn(string raw)
    {
        const string escapable = "'#[]@";
        var builder = new StringBuilder();
        int index = 0;
        while (index < raw.Length)
        {
            char ch = raw[index];
            if (ch == '\'')
            {
                if (index + 1 >= raw.Length || !escapable.Contains(raw[index + 1]))
                    throw new ArgumentException($"invalid escape in the structured reference column '{raw}'");
                builder.Append(raw[index + 1]);
                index += 2;
                continue;
            }
            if (ch is '[' or ']')
                throw new ArgumentException($"a bracket in the structured reference column '{raw}' must be escaped");
            builder.Append(ch);
            index++;
        }
        if (builder.Length == 0)
            throw new ArgumentException("an empty column name in a structured reference");
        return builder.ToString();
    }

    private static List<List<string>> BracketGroups(string text)
    {
        var groups = new List<List<string>>();
        int position = 0;
        while (true)
        {
            if (position >= text.Length || text[position] != '[')
                throw new ArgumentException($"invalid structured reference [{text}]");
            string item = ScanGroupAt(text, position, out position);
            var group = new List<string> { item };
            if (position < text.Length && text[position] == ':')
            {
                if (position + 1 >= text.Length || text[position + 1] != '[')
                    throw new ArgumentException($"invalid structured reference [{text}]");
                item = ScanGroupAt(text, position + 1, out position);
                group.Add(item);
            }
            groups.Add(group);
            if (position == text.Length)
                return groups;
            if (text[position] != ',')
                throw new ArgumentException($"invalid structured reference [{text}]");
            position++;
        }
    }

    private static string ScanGroupAt(string text, int start, out int after)
    {
        int depth = 0;
        int index = start;
        while (index < text.Length)
        {
            char ch = text[index];
            if (ch == '\'')
            {
                index += 2;
                continue;
            }
            if (ch == '[')
                depth++;
            else if (ch == ']')
            {
                depth--;
                if (depth == 0)
                {
                    after = index + 1;
                    return text.Substring(start + 1, index - start - 1);
                }
            }
            index++;
        }
        throw new ArgumentException($"invalid structured reference [{text}]");
    }
}

/// <summary>
/// Decodes BIFF12 parsed-formula tokens back into formula text, ported from
/// xlspy's `_Decoder`. Used to read defined names from existing workbooks.
/// </summary>
internal static class XlsbFormulaDecoder
{
    private static readonly Dictionary<byte, string> Ops = new()
    {
        [3] = "+", [4] = "-", [5] = "*", [6] = "/", [7] = "^", [8] = "&",
        [9] = "<", [10] = "<=", [11] = "=", [12] = ">=", [13] = ">", [14] = "<>",
        [15] = " ", [16] = ",", [17] = ":",
    };

    private static readonly Dictionary<string, int> Precedence = new(StringComparer.Ordinal)
    {
        [","] = 1,
        ["="] = 2, ["<"] = 2, [">"] = 2, ["<="] = 2, [">="] = 2, ["<>"] = 2,
        ["&"] = 3,
        ["+"] = 4, ["-"] = 4,
        ["*"] = 5, ["/"] = 5,
        ["^"] = 6,
        [" "] = 9,
        [":"] = 10,
    };

    private static readonly Dictionary<byte, string> Errors = new()
    {
        [0] = "#NULL!",
        [7] = "#DIV/0!",
        [15] = "#VALUE!",
        [23] = "#REF!",
        [29] = "#NAME?",
        [36] = "#NUM!",
        [42] = "#N/A",
        [43] = "#GETTING_DATA",
    };

    private static readonly Dictionary<int, (string Name, int? FixedArgs)> ById = BuildById();

    private static Dictionary<int, (string, int?)> BuildById()
    {
        var result = new Dictionary<int, (string, int?)>();
        foreach (var pair in XlsbFormulaFunctions.ByName)
            result[pair.Value.Id] = (pair.Key, pair.Value.FixedArgs);
        return result;
    }

    internal static (byte[] Tokens, byte[] Extra, int End) ReadParsed(ReadOnlySpan<byte> data, int offset)
    {
        if (offset + 4 > data.Length)
            throw new ArgumentException("Truncated XLSB formula length");
        uint length = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(offset, 4));
        int end = offset + 4 + (int)length;
        if (length == 0 || length > 16384 || end + 4 > data.Length)
            throw new ArgumentException("Invalid XLSB formula token length");
        uint extraLength = BinaryPrimitives.ReadUInt32LittleEndian(data.Slice(end, 4));
        if (end + 4 + extraLength > data.Length)
            throw new ArgumentException("Truncated XLSB formula extra data");
        return (data.Slice(offset + 4, (int)length).ToArray(),
            data.Slice(end + 4, (int)extraLength).ToArray(),
            end + 4 + (int)extraLength);
    }

    public static string Decode(byte[] parsed, XlsbFormulaContext context, string? sheet = null,
        (int Column, int Row) origin = default, bool nameFormula = false)
        => Decode(parsed.AsSpan(), context, sheet, origin, nameFormula);

    public static string Decode(ReadOnlySpan<byte> parsed, XlsbFormulaContext context, string? sheet = null,
        (int Column, int Row) origin = default, bool nameFormula = false)
    {
        byte[] tokens = ReadParsed(parsed, 0).Tokens;
        var decoder = new Decoder(tokens, context, sheet, origin, nameFormula);
        return decoder.DecodeText();
    }

    private sealed class Decoder
    {
        private readonly byte[] _tokens;
        private readonly XlsbFormulaContext _context;
        private readonly string? _sheet;
        private readonly (int Column, int Row) _origin;
        private readonly bool _nameFormula;
        private readonly List<(string Text, int Precedence)> _stack = new();
        private int _position;

        public Decoder(byte[] tokens, XlsbFormulaContext context, string? sheet,
            (int Column, int Row) origin, bool nameFormula)
        {
            _tokens = tokens;
            _context = context;
            _sheet = sheet;
            _origin = origin;
            _nameFormula = nameFormula;
        }

        public string DecodeText()
        {
            while (_position < _tokens.Length)
                Step();
            if (_stack.Count != 1)
                throw new ArgumentException("invalid XLSB formula stack result");
            return _stack[0].Text;
        }

        private void Push(string text, int precedence = 100) => _stack.Add((text, precedence));

        private (string Text, int Precedence) Pop()
        {
            if (_stack.Count == 0)
                throw new ArgumentException("invalid XLSB formula operand stack");
            var value = _stack[^1];
            _stack.RemoveAt(_stack.Count - 1);
            return value;
        }

        private ReadOnlySpan<byte> Take(int size)
        {
            int end = _position + size;
            if (end > _tokens.Length)
                throw new ArgumentException("truncated XLSB formula token");
            var value = _tokens.AsSpan(_position, size);
            _position = end;
            return value;
        }

        private void Step()
        {
            byte token = Take(1)[0];
            if (Ops.ContainsKey(token))
                Binary(token);
            else if (token < 0x18)
                Small(token);
            else if (token is 0x18 or 0x19)
                Extended(token);
            else if (token <= 0x1F)
                Constant(token);
            else
                Reference(token);
        }

        private void Binary(byte token)
        {
            var (right, rightPrecedence) = Pop();
            var (left, leftPrecedence) = Pop();
            string op = Ops[token];
            int precedence = Precedence[op];
            if (leftPrecedence < precedence)
                left = "(" + left + ")";
            if (rightPrecedence < precedence
                || (rightPrecedence == precedence && op is "-" or "/" or "^" or "<" or ">" or "=" or "<=" or ">=" or "<>"))
            {
                right = "(" + right + ")";
            }
            Push(left + op + right, precedence);
        }

        private void Small(byte token)
        {
            switch (token)
            {
                case 0x12:
                case 0x13:
                    {
                        var (text, precedence) = Pop();
                        string sign = token == 0x12 ? "+" : "-";
                        Push(sign + (precedence < 7 ? "(" + text + ")" : text), 7);
                    }
                    break;
                case 0x14:
                    {
                        var (text, precedence) = Pop();
                        Push((precedence < 8 ? "(" + text + ")" : text) + "%", 8);
                    }
                    break;
                case 0x15:
                    Push("(" + Pop().Text + ")");
                    break;
                case 0x16:
                    Push("");
                    break;
                case 0x17:
                    {
                        int length = BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
                        string text = Encoding.Unicode.GetString(Take(length * 2));
                        Push("\"" + text.Replace("\"", "\"\"") + "\"");
                    }
                    break;
                default:
                    throw new UnsupportedFeatureException($"unsupported XLSB formula token 0x{token:x2}");
            }
        }

        private void Constant(byte token)
        {
            switch (token)
            {
                case 0x1C:
                    Push(Errors.GetValueOrDefault(Take(1)[0], "#VALUE!"));
                    break;
                case 0x1D:
                    Push(Take(1)[0] != 0 ? "TRUE" : "FALSE");
                    break;
                case 0x1E:
                    Push(BinaryPrimitives.ReadUInt16LittleEndian(Take(2)).ToString(CultureInfo.InvariantCulture));
                    break;
                case 0x1F:
                    Push(FormatG15(BinaryPrimitives.ReadDoubleLittleEndian(Take(8))));
                    break;
                default:
                    throw new UnsupportedFeatureException($"unsupported XLSB formula token 0x{token:x2}");
            }
        }

        private static string FormatG15(double value)
        {
            string text = value.ToString("G15", CultureInfo.InvariantCulture);
            int eIndex = text.IndexOf('E');
            if (eIndex < 0)
                return text;
            string mantissa = text[..eIndex];
            string exponent = text[(eIndex + 1)..];
            string sign = exponent.StartsWith('-') ? "-" : "+";
            string digits = exponent.TrimStart('+', '-').TrimStart('0');
            if (digits.Length == 0)
                digits = "0";
            return mantissa + "e" + sign + digits.PadLeft(2, '0');
        }

        private void Extended(byte token)
        {
            if (token == 0x18)
            {
                if (Take(1)[0] != 0x19)
                    throw new UnsupportedFeatureException("unsupported XLSB formula token 0x18");
                ReadOnlySpan<byte> payload = Take(12);
                int ident = BinaryPrimitives.ReadInt32LittleEndian(payload.Slice(4, 4));
                ushort flags = BinaryPrimitives.ReadUInt16LittleEndian(payload.Slice(2, 2));
                ushort first = BinaryPrimitives.ReadUInt16LittleEndian(payload.Slice(8, 2));
                ushort last = BinaryPrimitives.ReadUInt16LittleEndian(payload.Slice(10, 2));
                Push(_context.TableReferenceText(ident, flags, first, last));
                return;
            }
            byte flagsByte = Take(1)[0];
            ushort value = BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
            if ((flagsByte & 0x04) != 0)
            {
                Take(2 * (value + 1));
            }
            else if ((flagsByte & 0x10) != 0)
            {
                Push("SUM(" + Pop().Text + ")");
            }
        }

        private void Reference(byte token)
        {
            byte tokenBase = token >= 0x20 ? (byte)((token & 0x1F) | 0x20) : token;
            switch (tokenBase)
            {
                case 0x24:
                case 0x2C:
                case 0x3A:
                    Cell(tokenBase);
                    break;
                case 0x25:
                case 0x2D:
                case 0x3B:
                    Area(tokenBase);
                    break;
                case 0x23:
                    {
                        uint index = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
                        Push(_context.NameLabel((int)index - 1, _sheet));
                    }
                    break;
                case 0x21:
                case 0x22:
                    Function(tokenBase);
                    break;
                case 0x2A:
                case 0x2B:
                case 0x3C:
                case 0x3D:
                    Take((tokenBase is 0x3C or 0x3D ? 2 : 0) + (tokenBase is 0x2A or 0x3C ? 6 : 12));
                    Push("#REF!");
                    break;
                case 0x26:
                case 0x27:
                case 0x28:
                    Take(6);
                    break;
                case 0x29:
                    Take(2);
                    break;
                default:
                    throw new UnsupportedFeatureException($"unsupported XLSB formula token 0x{token:x2}");
            }
        }

        private void Cell(byte tokenBase)
        {
            string qualifier = tokenBase == 0x3A
                ? _context.SheetLabel(BinaryPrimitives.ReadUInt16LittleEndian(Take(2)))
                : string.Empty;
            ReadOnlySpan<byte> payload = Take(6);
            int row = BinaryPrimitives.ReadInt32LittleEndian(payload.Slice(0, 4));
            ushort column = BinaryPrimitives.ReadUInt16LittleEndian(payload.Slice(4, 2));
            Push(qualifier + DecodeRef(row, column, _nameFormula || tokenBase == 0x2C));
        }

        private void Area(byte tokenBase)
        {
            string qualifier = tokenBase == 0x3B
                ? _context.SheetLabel(BinaryPrimitives.ReadUInt16LittleEndian(Take(2)))
                : string.Empty;
            ReadOnlySpan<byte> payload = Take(12);
            int r1 = BinaryPrimitives.ReadInt32LittleEndian(payload.Slice(0, 4));
            int r2 = BinaryPrimitives.ReadInt32LittleEndian(payload.Slice(4, 4));
            ushort c1 = BinaryPrimitives.ReadUInt16LittleEndian(payload.Slice(8, 2));
            ushort c2 = BinaryPrimitives.ReadUInt16LittleEndian(payload.Slice(10, 2));
            bool relative = _nameFormula || tokenBase == 0x2D;
            string first = DecodeRef(r1, c1, relative);
            string last = DecodeRef(r2, c2, relative);
            if (r1 == 0 && r2 == 1048575 && (c1 & 0x8000) == 0 && (c2 & 0x8000) == 0)
            {
                first = Regex.Replace(first, @"\$?\d+$", string.Empty);
                last = Regex.Replace(last, @"\$?\d+$", string.Empty);
            }
            else if ((c1 & 0x3FFF) == 0 && (c2 & 0x3FFF) == 16383 && (c1 & 0x4000) == 0 && (c2 & 0x4000) == 0)
            {
                first = Regex.Replace(first, @"^\$?[A-Za-z]+", string.Empty);
                last = Regex.Replace(last, @"^\$?[A-Za-z]+", string.Empty);
            }
            Push(qualifier + first + ":" + last);
        }

        private string DecodeRef(int row, ushort column, bool relativeOffsets)
        {
            int col = column & 0x3FFF;
            bool colRelative = (column & 0x4000) != 0;
            bool rowRelative = (column & 0x8000) != 0;
            if (relativeOffsets)
            {
                if (colRelative)
                    col = Mod(_origin.Column + ((col & 0x2000) != 0 ? col - 0x4000 : col), 16384);
                if (rowRelative)
                    row = Mod(_origin.Row + ((row & 0x80000) != 0 ? row - 0x100000 : row), 1048576);
            }
            if (row > 1048575)
                return "#REF!";
            return (colRelative ? string.Empty : "$")
                + UpdaterXmlUtils.ColumnToLetters(col)
                + (rowRelative ? string.Empty : "$")
                + (row + 1).ToString(CultureInfo.InvariantCulture);
        }

        private static int Mod(int value, int modulus)
        {
            int result = value % modulus;
            return result < 0 ? result + modulus : result;
        }

        private void Function(byte tokenBase)
        {
            int? count = tokenBase == 0x22 ? Take(1)[0] & 0x7F : null;
            int identifier = BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
            if (identifier != 255 && !ById.ContainsKey(identifier))
                throw new UnsupportedFeatureException($"unsupported XLSB function ID {identifier}");
            string function;
            List<string> args;
            if (identifier == 255)
            {
                if (count is null or < 1)
                    throw new ArgumentException("invalid XLSB future function");
                args = PopMany(count.Value);
                function = args[0];
                args = args.Skip(1).ToList();
            }
            else
            {
                var (name, fixedArgs) = ById[identifier];
                function = name;
                count ??= fixedArgs ?? throw new ArgumentException("variable-argument function used as fixed");
                args = PopMany(count.Value);
            }
            Push(function + "(" + string.Join(",", args) + ")");
        }

        private List<string> PopMany(int count)
        {
            var values = new List<string>(count);
            for (int i = 0; i < count; i++)
                values.Add(Pop().Text);
            values.Reverse();
            return values;
        }
    }
}
