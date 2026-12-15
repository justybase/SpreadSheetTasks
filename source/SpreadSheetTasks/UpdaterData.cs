using System.Collections;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace SpreadSheetTasks;

internal sealed class UpdaterRows
{
    private UpdaterRows(object?[][] rows, IReadOnlyList<string>? headers)
    {
        Rows = rows;
        Headers = headers;
    }

    internal object?[][] Rows { get; }

    internal IReadOnlyList<string>? Headers { get; }

    internal int DataRowCount => Rows.Length;

    internal int TotalRowCount => Rows.Length + (Headers is null ? 0 : 1);

    internal int LastColumnIndex
    {
        get
        {
            int max = Headers?.Count ?? 0;
            foreach (var row in Rows)
            {
                if (row is not null && row.Length > max)
                    max = row.Length;
            }
            return max - 1;
        }
    }

    internal static UpdaterRows FromReader(IDataReader reader, ReplaceSheetDataOptions? options)
    {
        ArgumentNullException.ThrowIfNull(reader);
        var rows = new List<object?[]>();
        int fieldCount = reader.FieldCount;

        while (reader.Read())
        {
            var row = new object?[fieldCount];
            for (int column = 0; column < fieldCount; column++)
            {
                object value = reader.GetValue(column);
                row[column] = value == DBNull.Value ? null : value;
            }
            rows.Add(row);
        }

        return Create(rows, options?.Headers);
    }

    internal static UpdaterRows FromRows(List<object?[]> rows, ReplaceSheetDataOptions? options)
    {
        ArgumentNullException.ThrowIfNull(rows);
        return Create(rows, options?.Headers);
    }

    internal static List<object?[]> ReadReaderPrefix(IDataReader reader, int maximumRows, out bool hasMore)
    {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentOutOfRangeException.ThrowIfNegative(maximumRows);

        int fieldCount = reader.FieldCount;
        var rows = new List<object?[]>();
        while (rows.Count <= maximumRows && reader.Read())
        {
            var row = new object?[fieldCount];
            for (int column = 0; column < fieldCount; column++)
            {
                object value = reader.GetValue(column);
                row[column] = value == DBNull.Value ? null : value;
            }
            rows.Add(row);
        }

        hasMore = rows.Count > maximumRows;
        return rows;
    }

    internal static UpdaterRows FromDataTable(DataTable table, ReplaceSheetDataOptions? options)
    {
        ArgumentNullException.ThrowIfNull(table);
        using var reader = table.CreateDataReader();
        return FromReader(reader, options);
    }

    internal static UpdaterRows FromArray(object?[][] rows, ReplaceSheetDataOptions? options)
    {
        ArgumentNullException.ThrowIfNull(rows);
        return Create(rows, options?.Headers);
    }

    internal static UpdaterRows FromList(IReadOnlyList<object?[]> rows, ReplaceSheetDataOptions? options)
    {
        ArgumentNullException.ThrowIfNull(rows);
        var copy = new object?[rows.Count][];
        for (int i = 0; i < rows.Count; i++)
            copy[i] = rows[i] ?? Array.Empty<object?>();
        return Create(copy, options?.Headers);
    }

    private static UpdaterRows Create(IEnumerable<object?[]> rows, IReadOnlyList<string>? headers)
    {
        var materialized = rows
            .Select(row => row ?? Array.Empty<object?>())
            .ToList();

        int end = materialized.Count;
        while (end > 0 && IsEmptyRow(materialized[end - 1]))
            end--;

        if (end != materialized.Count)
            materialized.RemoveRange(end, materialized.Count - end);

        if (headers is not null)
        {
            for (int i = 0; i < headers.Count; i++)
                ArgumentNullException.ThrowIfNull(headers[i]);
        }

        return new UpdaterRows(materialized.ToArray(), headers);
    }

    internal static object? Unwrap(object? value)
    {
        if (value is FormattedCell formatted)
            return formatted.Value;
        return value;
    }

    /// <summary>Sentinel for a style-only edit (the cell keeps its value).</summary>
    internal static readonly object CellEditKeep = new();

    internal readonly record struct CellEdit(object? Value, int? Style)
    {
        internal bool Keep => ReferenceEquals(Value, CellEditKeep);
    }

    /// <summary>
    /// Canonicalizes point-edit references and style indexes, mirroring xlspy's
    /// `_normalize_cell_edits`: single cells only, duplicates after
    /// canonicalization refused, style-only addresses keep their value.
    /// </summary>
    internal static (
        Dictionary<string, (int Column, int Row)> Coords,
        Dictionary<string, object?> Values,
        Dictionary<string, CellEdit> Targets)
        NormalizeCellEdits(
            IReadOnlyDictionary<string, object?> cells,
            IReadOnlyDictionary<string, int>? styles,
            string duplicateMessage)
    {
        var coords = new Dictionary<string, (int, int)>(StringComparer.Ordinal);
        var values = new Dictionary<string, object?>(StringComparer.Ordinal);
        var styleIds = new Dictionary<string, int>(StringComparer.Ordinal);

        string CanonicalRef(string reference, out int column, out int row)
        {
            var bounds = A1Reference.ParseRangeBounds(reference);
            if (bounds.FirstColumn != bounds.LastColumn || bounds.FirstRow != bounds.LastRow)
                throw new ArgumentException("a single cell reference is required");
            column = bounds.FirstColumn;
            row = bounds.FirstRow;
            return UpdaterXmlUtils.ColumnToLetters(column) + (row + 1).ToString(CultureInfo.InvariantCulture);
        }

        foreach (var (reference, value) in cells)
        {
            string canonical = CanonicalRef(reference, out int column, out int row);
            if (!coords.TryAdd(canonical, (column, row)))
                throw new ArgumentException(duplicateMessage.Replace("{ref}", canonical));
            values[canonical] = Unwrap(value);
        }

        if (styles is not null)
        {
            foreach (var (reference, xf) in styles)
            {
                string canonical = CanonicalRef(reference, out int column, out int row);
                if (xf < 0 || xf >= 0xFFFFFF)
                    throw new ArgumentException($"invalid cell style index {xf} for {canonical}");
                coords.TryAdd(canonical, (column, row));
                styleIds[canonical] = xf;
            }
        }

        var targets = new Dictionary<string, CellEdit>(StringComparer.Ordinal);
        foreach (var (reference, value) in values)
            targets[reference] = new CellEdit(value, styleIds.TryGetValue(reference, out int xf) ? xf : null);
        foreach (var (reference, xf) in styleIds)
        {
            if (!targets.ContainsKey(reference))
                targets[reference] = new CellEdit(CellEditKeep, xf);
        }
        return (coords, values, targets);
    }

    internal static bool IsEmpty(object? value)
    {
        value = Unwrap(value);
        return value is null || value == DBNull.Value;
    }

    internal static bool IsEmptyRow(IReadOnlyList<object?> row)
    {
        for (int i = 0; i < row.Count; i++)
        {
            if (!IsEmpty(row[i]))
                return false;
        }
        return true;
    }

    internal static void ValidateHeaders(IReadOnlyList<string>? headers)
    {
        if (headers is null)
            return;

        for (int i = 0; i < headers.Count; i++)
            ArgumentNullException.ThrowIfNull(headers[i]);
    }
}

/// <summary>
/// Streams an <see cref="IEnumerable{T}"/> of rows through the
/// <see cref="IDataReader"/> replace paths (which stage large inputs).
/// The field count is the header count when supplied, otherwise the first
/// row's length (peeked); shorter rows are padded with nulls and longer
/// rows are truncated to the field count.
/// </summary>
internal sealed class EnumerableRowsReader : DbDataReader
{
    private readonly IEnumerator<object?[]> _rows;
    private object?[]? _current;
    private bool _hasBuffered;
    private bool _ended;
    private bool _disposed;

    internal EnumerableRowsReader(IEnumerable<object?[]> rows, int? fieldCount)
    {
        _rows = rows.GetEnumerator();
        if (fieldCount is { } count)
        {
            _fieldCount = count;
        }
        else if (_rows.MoveNext())
        {
            _current = _rows.Current;
            _hasBuffered = true;
            _fieldCount = _current?.Length ?? 0;
        }
        else
        {
            _ended = true;
            _fieldCount = 0;
        }
    }

    private readonly int _fieldCount;

    public override int FieldCount => _fieldCount;

    public override bool HasRows => _hasBuffered || !_ended;

    public override bool IsClosed => _disposed;

    public override int Depth => 0;

    public override int RecordsAffected => -1;

    public override object this[int ordinal] => GetValue(ordinal);

    public override object this[string name] => GetValue(GetOrdinal(name));

    public override bool Read()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (_hasBuffered)
        {
            _hasBuffered = false;
            return true;
        }
        if (_ended)
            return false;
        if (_rows.MoveNext())
        {
            _current = _rows.Current;
            return true;
        }
        _current = null;
        _ended = true;
        return false;
    }

    public override bool NextResult() => false;

    public override object GetValue(int ordinal)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        object?[] row = _current ?? throw new InvalidOperationException("No current row; call Read first.");
        if ((uint)ordinal >= (uint)_fieldCount)
            throw new IndexOutOfRangeException(nameof(ordinal));
        object? value = ordinal < row.Length ? row[ordinal] : null;
        return value ?? DBNull.Value;
    }

    public override int GetValues(object[] values)
    {
        ArgumentNullException.ThrowIfNull(values);
        int count = Math.Min(values.Length, _fieldCount);
        for (int i = 0; i < count; i++)
            values[i] = GetValue(i);
        return count;
    }

    public override bool IsDBNull(int ordinal) => GetValue(ordinal) is DBNull;

    public override string GetName(int ordinal)
    {
        if ((uint)ordinal >= (uint)_fieldCount)
            throw new IndexOutOfRangeException(nameof(ordinal));
        return "C" + ordinal.ToString(CultureInfo.InvariantCulture);
    }

    public override int GetOrdinal(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        for (int i = 0; i < _fieldCount; i++)
        {
            if (string.Equals(GetName(i), name, StringComparison.OrdinalIgnoreCase))
                return i;
        }
        throw new IndexOutOfRangeException(name);
    }

    public override string GetDataTypeName(int ordinal) => typeof(object).Name;

    [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
    public override Type GetFieldType(int ordinal) => typeof(object);

    public override bool GetBoolean(int ordinal) => (bool)GetValue(ordinal);

    public override byte GetByte(int ordinal) => (byte)GetValue(ordinal);

    public override long GetBytes(int ordinal, long dataOffset, byte[] buffer, int bufferOffset, int length)
        => throw new NotSupportedException();

    public override char GetChar(int ordinal) => (char)GetValue(ordinal);

    public override long GetChars(int ordinal, long dataOffset, char[] buffer, int bufferOffset, int length)
        => throw new NotSupportedException();

    public override DateTime GetDateTime(int ordinal) => (DateTime)GetValue(ordinal);

    public override decimal GetDecimal(int ordinal) => (decimal)GetValue(ordinal);

    public override double GetDouble(int ordinal) => (double)GetValue(ordinal);

    public override float GetFloat(int ordinal) => (float)GetValue(ordinal);

    public override Guid GetGuid(int ordinal) => (Guid)GetValue(ordinal);

    public override short GetInt16(int ordinal) => (short)GetValue(ordinal);

    public override int GetInt32(int ordinal) => (int)GetValue(ordinal);

    public override long GetInt64(int ordinal) => (long)GetValue(ordinal);

    public override string GetString(int ordinal) => (string)GetValue(ordinal);

    public override DataTable? GetSchemaTable() => null;

    public override IEnumerator GetEnumerator() => throw new NotSupportedException();

    protected override void Dispose(bool disposing)
    {
        if (!_disposed)
        {
            _disposed = true;
            if (disposing)
                _rows.Dispose();
        }
        base.Dispose(disposing);
    }
}
