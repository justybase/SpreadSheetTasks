using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks;

/// <summary>One pivot value field: a source column summarised with an aggregation function.</summary>
public sealed class PivotValue
{
    private static readonly HashSet<string> Functions = new(StringComparer.Ordinal)
    {
        "sum", "count", "average", "min", "max",
    };

    private static readonly Dictionary<string, string> FunctionLabels = new(StringComparer.Ordinal)
    {
        ["sum"] = "Sum of",
        ["count"] = "Count of",
        ["average"] = "Average of",
        ["min"] = "Min of",
        ["max"] = "Max of",
    };

    public PivotValue(string field, string function = "sum", string? name = null, string? numberFormat = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(field, nameof(field));
        ArgumentNullException.ThrowIfNull(function);
        string folded = function.ToLowerInvariant();
        if (!Functions.Contains(folded))
        {
            throw new ArgumentException(
                $"pivot value function must be one of average, count, max, min, sum, got '{function}'", nameof(function));
        }
        if (name is not null && name.Length == 0)
            throw new ArgumentException("pivot value name must be a non-empty string or null", nameof(name));
        if (numberFormat is not null && numberFormat.Length == 0)
            throw new ArgumentException("pivot value number_format must be a non-empty string or null", nameof(numberFormat));
        Field = field;
        Function = folded;
        Name = name;
        NumberFormat = numberFormat;
    }

    public string Field { get; }
    public string Function { get; }
    public string? Name { get; }
    public string? NumberFormat { get; }

    /// <summary>The field caption: <see cref="Name"/>, or e.g. <c>"Sum of Sales"</c>.</summary>
    public string Caption => Name ?? $"{FunctionLabels[Function]} {Field}";
}

/// <summary>
/// A compact-layout pivot table over an <see cref="ExcelTable"/> written by
/// the same <c>WriteSheet</c> call. The pivot aggregates the table's rows as
/// they stream past, renders its own cells and writes a pivot cache with
/// <c>saveData="0"</c> and <c>refreshOnLoad="1"</c>, so Excel rebuilds the
/// report from the source table when the file opens. One row field, at most
/// one column field, optional page (filter) fields and any number of value
/// fields are supported. <c>location</c> is the top-left cell and may name
/// its sheet (<c>"Summary!A3"</c>); when <see cref="Sheet"/> is omitted the
/// pivot lands on the source sheet below its data, otherwise the target
/// sheet must be written after the source sheet.
/// </summary>
public sealed class PivotTable
{
    private static readonly Regex NamePattern = new(@"\A[A-Za-z_][A-Za-z0-9_.]*\z", RegexOptions.CultureInvariant);

    public PivotTable(
        ExcelTable source,
        object rows,
        IEnumerable<PivotValue> values,
        string location = "A3",
        object? columns = null,
        object? filters = null,
        string? sheet = null,
        string? name = null,
        string style = "PivotStyleLight16",
        string dataCaption = "Values",
        bool autofitColumns = false)
        : this(source.DisplayName, rows, values, location, columns, filters, sheet, name, style, dataCaption, autofitColumns)
    {
    }

    public PivotTable(
        string source,
        object rows,
        IEnumerable<PivotValue> values,
        string location = "A3",
        object? columns = null,
        object? filters = null,
        string? sheet = null,
        string? name = null,
        string style = "PivotStyleLight16",
        string dataCaption = "Values",
        bool autofitColumns = false)
    {
        ArgumentException.ThrowIfNullOrEmpty(source, nameof(source));
        string[] rowFields = AxisFields(rows, "rows");
        if (rowFields.Length != 1)
            throw new ArgumentException("the compact pivot layout needs exactly one row field", nameof(rows));
        string[] columnFields = AxisFields(columns, "columns");
        if (columnFields.Length > 1)
            throw new ArgumentException("the compact pivot layout accepts at most one column field", nameof(columns));
        string[] filterFields = AxisFields(filters, "filters");
        if ((rowFields.Intersect(columnFields).Any())
            || (rowFields.Concat(columnFields).Intersect(filterFields).Any()))
        {
            throw new ArgumentException("a pivot field cannot be on two axes at once");
        }
        PivotValue[] valueSpecs = ValueSpecs(values);
        (string? locationSheet, string cell) = SplitLocation(location);
        if (sheet is not null && sheet.Length == 0)
            throw new ArgumentException("pivot sheet must be a non-empty string or null", nameof(sheet));
        if (locationSheet is not null)
        {
            if (sheet is not null && !string.Equals(sheet, locationSheet, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("pivot location names one sheet but sheet= names another");
            sheet = locationSheet;
        }
        if (name is not null && !NamePattern.IsMatch(name))
        {
            throw new ArgumentException(
                $"invalid pivot table name '{name}'; use letters, digits, underscores and periods, starting with a letter or underscore",
                nameof(name));
        }
        ArgumentException.ThrowIfNullOrEmpty(style, nameof(style));
        ArgumentException.ThrowIfNullOrEmpty(dataCaption, nameof(dataCaption));

        Source = source;
        Rows = rowFields;
        Columns = columnFields;
        Filters = filterFields;
        Values = valueSpecs;
        Location = cell;
        Sheet = sheet;
        Name = name;
        Style = style;
        DataCaption = dataCaption;
        AutofitColumns = autofitColumns;
    }

    private static string[] AxisFields(object? value, string name)
    {
        if (value is null)
            return [];
        string[] items = value switch
        {
            string text => [text],
            IEnumerable<string> sequence => sequence.ToArray(),
            _ => throw new ArgumentException($"pivot {name} must be a field name or a sequence of names", name),
        };
        if (items.Any(item => string.IsNullOrEmpty(item)))
            throw new ArgumentException($"pivot {name} entries must be non-empty strings", name);
        return items;
    }

    private static PivotValue[] ValueSpecs(IEnumerable<PivotValue>? value)
    {
        if (value is null)
            throw new ArgumentException("a pivot table needs at least one value field");
        PivotValue[] specs = value.ToArray();
        if (specs.Length == 0)
            throw new ArgumentException("a pivot table needs at least one value field");
        if (specs.Any(spec => spec is null))
            throw new ArgumentException("pivot values must be PivotValue instances");
        return specs;
    }

    private static (string? Sheet, string Cell) SplitLocation(string location)
    {
        ArgumentNullException.ThrowIfNull(location);
        string? sheet = null;
        string cell = location;
        int bang = location.LastIndexOf('!');
        if (bang >= 0)
        {
            sheet = location[..bang];
            cell = location[(bang + 1)..];
            if (sheet.Length >= 2 && sheet[0] == '\'' && sheet[^1] == '\'')
                sheet = sheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
            if (sheet.Length == 0)
                throw new ArgumentException($"invalid pivot location '{location}'", nameof(location));
        }
        var bounds = A1Reference.ParseRangeBounds(cell);
        if (bounds.FirstColumn != bounds.LastColumn || bounds.FirstRow != bounds.LastRow)
            throw new ArgumentException($"pivot location must be a single cell, got '{location}'", nameof(location));
        return (sheet, cell);
    }

    /// <summary>The source table's display name.</summary>
    public string Source { get; }

    /// <summary>The single row field name.</summary>
    public IReadOnlyList<string> Rows { get; }

    /// <summary>The column field names (empty, or one field).</summary>
    public IReadOnlyList<string> Columns { get; }

    /// <summary>The page (filter) field names.</summary>
    public IReadOnlyList<string> Filters { get; }

    /// <summary>The value fields to aggregate.</summary>
    public IReadOnlyList<PivotValue> Values { get; }

    /// <summary>The top-left cell of the pivot (without any sheet prefix).</summary>
    public string Location { get; }

    /// <summary>Target sheet name, or null for the source sheet.</summary>
    public string? Sheet { get; }

    /// <summary>Pivot table name, or null to generate one (<c>PivotTable1</c>, …).</summary>
    public string? Name { get; }

    public string Style { get; }
    public string DataCaption { get; }
    public bool AutofitColumns { get; }
}

/// <summary>A validated pivot ready to feed: resolved table, target sheet and name.</summary>
internal sealed class PivotPlan
{
    internal required PivotTable Pivot { get; init; }
    internal required ExcelTable Table { get; init; }
    internal required string TargetSheet { get; init; }
    internal required string Name { get; init; }
    internal required int StartColumn { get; init; }
    internal required int StartRow { get; init; }
}

/// <summary>The rendered pivot: overlay cells plus everything its XML parts need.</summary>
internal sealed class PivotRender
{
    internal required PivotPlan Plan { get; init; }
    internal required List<(int Row, int Column, object? Value)> Cells { get; init; }
    internal required string Ref { get; init; }
    internal required int RowField { get; init; }
    internal required int? ColField { get; init; }
    internal required List<int> ValueIndices { get; init; }
    internal required List<string> ValueCaptions { get; init; }
    internal required List<int> FilterIndices { get; init; }
    internal required List<string> FilterNames { get; init; }
    internal required List<int> RowItems { get; init; }
    internal required List<int> ColItems { get; init; }
    internal required List<object> RowDisplay { get; init; }
    internal required List<object> ColDisplay { get; init; }
    internal required Dictionary<int, List<object>> SharedItems { get; init; }
    internal required List<string> ColumnNames { get; init; }
    internal required Dictionary<int, PivotStats> ValueStats { get; init; }
    internal required int Records { get; init; }
    internal required int FirstHeaderRow { get; init; }
    internal required int FirstDataRow { get; init; }
    internal int PivotId { get; set; }
    internal int CacheId { get; set; }
    internal List<int?> NumFmtIds { get; set; } = [];

    internal PivotTable Pivot => Plan.Pivot;
    internal int StartRow => Plan.StartRow;
    internal int StartColumn => Plan.StartColumn;
}

internal static class PivotParts
{
    private sealed class Blank
    {
        public override string ToString() => "(blank)";
    }

    internal static readonly object BlankValue = new Blank();
    private static readonly object NoColumn = new object();

    internal static List<PivotPlan> NormalizePlans(
        PivotTable[] pivots,
        ExcelTable[] tables,
        HashSet<string> usedNames,
        string currentSheet)
    {
        if (pivots.Length == 0)
            return [];
        var byName = new Dictionary<string, ExcelTable>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelTable table in tables)
            byName[table.DisplayName] = table;
        var plans = new List<PivotPlan>(pivots.Length);
        foreach (PivotTable pivot in pivots)
        {
            if (!byName.TryGetValue(pivot.Source, out ExcelTable? table))
            {
                throw new ArgumentException(
                    $"pivot source table '{pivot.Source}' is not a table written to this sheet in this call");
            }
            if (!table.HeaderRow)
                throw new ArgumentException($"pivot source table '{table.DisplayName}' needs a header row");
            string name = pivot.Name ?? $"PivotTable{usedNames.Count + 1}";
            if (pivot.Name is null)
            {
                int index = usedNames.Count + 1;
                while (usedNames.Contains($"PivotTable{index}"))
                    index++;
                name = $"PivotTable{index}";
            }
            if (!usedNames.Add(name))
                throw new ArgumentException($"duplicate pivot table name '{name}'");
            var bounds = A1Reference.ParseRangeBounds(pivot.Location);
            plans.Add(new PivotPlan
            {
                Pivot = pivot,
                Table = table,
                TargetSheet = pivot.Sheet ?? currentSheet,
                Name = name,
                StartColumn = bounds.FirstColumn,
                StartRow = bounds.FirstRow,
            });
        }
        return plans;
    }

    internal static object? PivotCellValue(object? cell)
    {
        cell = TableRules.UnwrapCell(cell);
        switch (cell)
        {
            case null:
                return null;
            case string or bool or DateTime or DateOnly or DateTimeOffset:
                return cell;
            case Hyperlink link:
                return link.Text;
            case Formula formula:
                return formula.Value;
            case sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal:
                return cell;
            default:
                return Convert.ToString(cell, CultureInfo.InvariantCulture) ?? string.Empty;
        }
    }

    internal static object KeyOf(object? value)
    {
        if (value is null or DBNull || value is string { Length: 0 })
            return BlankValue;
        if (value is double d && double.IsNaN(d))
            return "NaN";
        if (value is float f && float.IsNaN(f))
            return "NaN";
        if (IsNumber(value))
            return Convert.ToDouble(value, CultureInfo.InvariantCulture);
        return value;
    }

    internal static bool IsNumber(object? value)
        => value is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal;

    internal static int CompareKeys(object? left, object? right)
    {
        (int LeftRank, string LeftText, double LeftNumber) = SortParts(left);
        (int RightRank, string RightText, double RightNumber) = SortParts(right);
        int byRank = LeftRank.CompareTo(RightRank);
        if (byRank != 0)
            return byRank;
        return LeftRank == 2
            ? string.Compare(LeftText, RightText, StringComparison.Ordinal)
            : LeftNumber.CompareTo(RightNumber);
    }

    private static (int Rank, string Text, double Number) SortParts(object? value)
    {
        if (ReferenceEquals(value, BlankValue) || value is null)
            return (3, string.Empty, 0);
        if (value is bool b)
            return (0, string.Empty, b ? 1 : 0);
        if (IsNumber(value))
            return (0, string.Empty, Convert.ToDouble(value, CultureInfo.InvariantCulture));
        if (value is DateTime dt)
            return (1, IsoText(dt), 0);
        if (value is DateOnly date)
            return (1, date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), 0);
        if (value is DateTimeOffset dto)
            return (1, IsoText(dto.DateTime), 0);
        return (2, (Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty).ToLowerInvariant(), 0);
    }

    internal static string IsoText(DateTime value)
    {
        string text = value.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
        long fraction = value.Ticks % TimeSpan.TicksPerSecond;
        if (fraction != 0)
            text += "." + fraction.ToString("D7", CultureInfo.InvariantCulture).TrimEnd('0');
        return text;
    }

    internal static object? LabelOf(object key)
        => ReferenceEquals(key, BlankValue) ? "(blank)" : key;

    internal static string NumberText(object value)
    {
        double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
        if (double.IsNaN(number))
            return "NaN";
        if (double.IsPositiveInfinity(number))
            return "INF";
        if (double.IsNegativeInfinity(number))
            return "-INF";
        if (number == Math.Truncate(number) && Math.Abs(number) <= 9_007_199_254_740_992)
            return ((long)number).ToString(CultureInfo.InvariantCulture);
        if (value is decimal dec)
            return dec.ToString(CultureInfo.InvariantCulture);
        return number.ToString("R", CultureInfo.InvariantCulture);
    }

    internal static string SharedItemXml(object value)
    {
        if (ReferenceEquals(value, BlankValue))
            return "<m/>";
        return value switch
        {
            bool b => $"<b v=\"{(b ? 1 : 0)}\"/>",
            DateTime dt => $"<d v=\"{IsoText(dt)}\"/>",
            DateOnly date => $"<d v=\"{date:yyyy-MM-dd}T00:00:00\"/>",
            DateTimeOffset dto => $"<d v=\"{IsoText(dto.DateTime)}\"/>",
            decimal dec => $"<n v=\"{EscapeAttribute(dec.ToString(CultureInfo.InvariantCulture))}\"/>",
            _ when IsNumber(value) => $"<n v=\"{NumberText(value)}\"/>",
            _ => $"<s v=\"{EscapeAttribute(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty)}\"/>",
        };
    }

    internal static string EscapeAttribute(string value) => value
        .Replace("&", "&amp;", StringComparison.Ordinal)
        .Replace("<", "&lt;", StringComparison.Ordinal)
        .Replace(">", "&gt;", StringComparison.Ordinal)
        .Replace("\"", "&quot;", StringComparison.Ordinal);

    internal static string EscapeText(string value) => value
        .Replace("&", "&amp;", StringComparison.Ordinal)
        .Replace("<", "&lt;", StringComparison.Ordinal)
        .Replace(">", "&gt;", StringComparison.Ordinal);

    internal static Dictionary<(int Row, int Column), object?> MergeCells(IReadOnlyList<PivotRender> renders)
    {
        var merged = new Dictionary<(int, int), object?>();
        foreach (PivotRender render in renders)
        {
            foreach ((int row, int column, object? value) in render.Cells)
            {
                var key = (row, column);
                if (merged.ContainsKey(key))
                {
                    throw new ArgumentException(
                        $"pivot tables overlap at {UpdaterXmlUtils.ColumnToLetters(column)}{row + 1}; move one location");
                }
                merged[key] = value;
            }
        }
        return merged;
    }
}

/// <summary>One value field's aggregation accumulator, mirroring xlspy's _Metric.</summary>
internal sealed class PivotMetric
{
    internal int Records { get; private set; }
    internal int Count { get; private set; }
    internal int CountNum { get; private set; }
    internal double Total { get; private set; }
    internal double? Minimum { get; private set; }
    internal double? Maximum { get; private set; }

    internal void Add(object? value)
    {
        Records++;
        if (value is null or DBNull || value is string { Length: 0 })
            return;
        Count++;
        if (value is bool || !PivotParts.IsNumber(value))
            return;
        double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
        if (double.IsNaN(number))
            return;
        Total += number;
        CountNum++;
        if (Minimum is null || number < Minimum.Value)
            Minimum = number;
        if (Maximum is null || number > Maximum.Value)
            Maximum = number;
    }

    internal object? Result(string function)
    {
        if (function == "count")
            return Records > 0 ? Count : null;
        if (CountNum == 0)
            return null;
        double value = function switch
        {
            "sum" => Total,
            "average" => Total / CountNum,
            "min" => Minimum!.Value,
            _ => Maximum!.Value,
        };
        return value == Math.Truncate(value) && Math.Abs(value) <= 9_007_199_254_740_992
            ? (object)(long)value
            : value;
    }
}

/// <summary>Cache-field type statistics, mirroring xlspy's _Stats.</summary>
internal sealed class PivotStats
{
    internal bool Blank { get; private set; }
    internal bool Other { get; private set; }
    internal bool Text { get; private set; }
    internal int Count { get; private set; }
    internal bool Integer { get; private set; } = true;
    internal double? Low { get; private set; }
    internal double? High { get; private set; }
    internal int Dates { get; private set; }
    internal DateTime? LowDate { get; private set; }
    internal DateTime? HighDate { get; private set; }

    internal void Add(object? value)
    {
        if (ReferenceEquals(value, PivotParts.BlankValue) || value is null or DBNull || value is string { Length: 0 })
        {
            Blank = true;
            return;
        }
        if (value is bool)
        {
            Other = true;
            return;
        }
        if (value is DateTime or DateOnly or DateTimeOffset)
        {
            DateTime stamp = value switch
            {
                DateTime dt => dt,
                DateOnly date => date.ToDateTime(TimeOnly.MinValue),
                DateTimeOffset dto => dto.DateTime,
                _ => default,
            };
            Dates++;
            if (LowDate is null || stamp < LowDate.Value)
                LowDate = stamp;
            if (HighDate is null || stamp > HighDate.Value)
                HighDate = stamp;
            return;
        }
        if (!PivotParts.IsNumber(value))
        {
            Other = true;
            if (value is string)
                Text = true;
            return;
        }
        double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
        if (!double.IsFinite(number))
        {
            Other = true;
            return;
        }
        Count++;
        if (number != Math.Truncate(number))
            Integer = false;
        if (Low is null || number < Low.Value)
            Low = number;
        if (High is null || number > High.Value)
            High = number;
    }

    internal string Attrs()
    {
        if (Dates > 0 && Count == 0 && !Text && LowDate is { } lowDate && HighDate is { } highDate)
        {
            string Stamp(DateTime stamp)
                => stamp.TimeOfDay == TimeSpan.Zero
                    ? stamp.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + "T00:00:00"
                    : PivotParts.IsoText(stamp);
            string semi = Blank ? "1" : "0";
            string attrs = $" containsSemiMixedTypes=\"{semi}\" containsNonDate=\"0\" containsDate=\"1\" containsString=\"0\""
                + $" minDate=\"{Stamp(lowDate)}\" maxDate=\"{Stamp(highDate.AddDays(1))}\"";
            return Blank ? attrs + " containsBlank=\"1\"" : attrs;
        }
        string result = Blank ? " containsBlank=\"1\"" : string.Empty;
        if (Count > 0 && !Other)
        {
            result = " containsSemiMixedTypes=\"0\" containsString=\"0\"" + result + " containsNumber=\"1\"";
            if (Integer)
                result += " containsInteger=\"1\"";
            result += $" minValue=\"{PivotParts.NumberText(Low!.Value)}\" maxValue=\"{PivotParts.NumberText(High!.Value)}\"";
        }
        return result;
    }
}

/// <summary>
/// Aggregates a pivot's source rows as they stream past, then renders the
/// compact-layout cells. Ported from xlspy's PivotFeeder (XLSX form; the
/// same aggregation feeds the XLSB cache builder).
/// </summary>
internal sealed class PivotFeeder
{
    private readonly PivotPlan _plan;
    private readonly TableBounds _bounds;
    private string[]? _names;
    private int _rowIndex = -1;
    private int? _colIndex;
    private List<int> _filterIndices = [];
    private List<int> _valueIndices = [];
    private List<PivotMetric> _grand = [];
    private int _records;
    private readonly Dictionary<(object Row, object Col), List<PivotMetric>> _groups = new();
    private readonly Dictionary<object, List<PivotMetric>> _rowTotals = new();
    private readonly Dictionary<object, List<PivotMetric>> _colTotals = new();
    private readonly Dictionary<object, int> _rowSeen = new();
    private readonly Dictionary<object, int> _colSeen = new();
    private readonly Dictionary<int, Dictionary<object, int>> _filterSeen = new();
    private readonly Dictionary<int, PivotStats> _valueStats = new();

    internal PivotFeeder(PivotPlan plan)
    {
        _plan = plan;
        _bounds = plan.Table.Bounds;
    }

    private int LastSourceRow => _plan.Table.TotalsRow ? _bounds.LastRow - 1 : _bounds.LastRow;

    internal void Feed(int absoluteRow, Func<int, object?> valueAtAbsoluteColumn)
    {
        if (_names is null)
        {
            if (absoluteRow == _bounds.FirstRow)
            {
                var headerCells = new object?[_bounds.Width];
                for (int i = 0; i < headerCells.Length; i++)
                    headerCells[i] = valueAtAbsoluteColumn(_bounds.FirstColumn + i);
                _names = TableRules.TableColumnNames(_plan.Table, headerCells);
                ResolveFields();
            }
            return;
        }
        if (absoluteRow <= _bounds.FirstRow || absoluteRow > LastSourceRow)
            return;
        FeedRow(valueAtAbsoluteColumn);
    }

    private void ResolveFields()
    {
        string[] names = _names ?? [];
        int Find(string field)
        {
            for (int i = 0; i < names.Length; i++)
            {
                if (string.Equals(names[i], field, StringComparison.OrdinalIgnoreCase))
                    return i;
            }
            throw new ArgumentException(
                $"pivot field '{field}' is not a column of '{_plan.Table.DisplayName}'; available columns: {string.Join(", ", names)}");
        }

        _rowIndex = Find(_plan.Pivot.Rows[0]);
        _colIndex = _plan.Pivot.Columns.Count > 0 ? Find(_plan.Pivot.Columns[0]) : null;
        _filterIndices = _plan.Pivot.Filters.Select(Find).ToList();
        _valueIndices = _plan.Pivot.Values.Select(spec => Find(spec.Field)).ToList();
        foreach (int index in _valueIndices.Distinct().OrderBy(value => value))
            _valueStats[index] = new PivotStats();
        _grand = NewMetrics(_plan.Pivot.Values.Count);
    }

    private static List<PivotMetric> NewMetrics(int size)
    {
        var metrics = new List<PivotMetric>(size);
        for (int i = 0; i < size; i++)
            metrics.Add(new PivotMetric());
        return metrics;
    }

    private void FeedRow(Func<int, object?> valueAtAbsoluteColumn)
    {
        object? RawAt(int tableIndex)
        {
            int column = _bounds.FirstColumn + tableIndex;
            return PivotParts.PivotCellValue(valueAtAbsoluteColumn(column));
        }
        object KeyAt(int tableIndex) => PivotParts.KeyOf(RawAt(tableIndex));

        object rowKey = KeyAt(_rowIndex);
        object colKey = _colIndex is { } colIndex ? KeyAt(colIndex) : PivotParts.BlankValue;
        bool hasColumn = _colIndex is not null;
        if (!_rowSeen.ContainsKey(rowKey))
            _rowSeen[rowKey] = _rowSeen.Count;
        if (hasColumn && !_colSeen.ContainsKey(colKey))
            _colSeen[colKey] = _colSeen.Count;
        foreach (int fieldIndex in _filterIndices)
        {
            if (!_filterSeen.TryGetValue(fieldIndex, out Dictionary<object, int>? seen))
            {
                seen = new Dictionary<object, int>();
                _filterSeen[fieldIndex] = seen;
            }
            object key = KeyAt(fieldIndex);
            if (!seen.ContainsKey(key))
                seen[key] = seen.Count;
        }

        var groupKey = (rowKey, hasColumn ? colKey : PivotParts.BlankValue);
        if (!_groups.TryGetValue(groupKey, out List<PivotMetric>? group))
        {
            group = NewMetrics(_plan.Pivot.Values.Count);
            _groups[groupKey] = group;
        }
        if (!_rowTotals.TryGetValue(rowKey, out List<PivotMetric>? rowTotal))
        {
            rowTotal = NewMetrics(_plan.Pivot.Values.Count);
            _rowTotals[rowKey] = rowTotal;
        }
        var targets = new List<List<PivotMetric>> { group, rowTotal, _grand };
        List<PivotMetric>? colTotal = null;
        if (hasColumn)
        {
            if (!_colTotals.TryGetValue(colKey, out colTotal))
            {
                colTotal = NewMetrics(_plan.Pivot.Values.Count);
                _colTotals[colKey] = colTotal;
            }
            targets.Add(colTotal);
        }
        for (int i = 0; i < _valueIndices.Count; i++)
        {
            object? value = RawAt(_valueIndices[i]);
            foreach (List<PivotMetric> target in targets)
                target[i].Add(value);
        }
        foreach ((int fieldIndex, PivotStats stats) in _valueStats)
            stats.Add(RawAt(fieldIndex));
        _records++;
    }

    internal PivotRender Result()
    {
        if (_names is null)
        {
            throw new ArgumentException(
                $"pivot source table '{_plan.Table.DisplayName}' never reached its header row; the sheet data ended before the table started");
        }
        List<object> rowDisplay = _rowSeen.Keys.OrderBy(key => key, Comparer<object>.Create(PivotParts.CompareKeys)).ToList();
        List<object> colDisplay = _colIndex is null
            ? []
            : _colSeen.Keys.OrderBy(key => key, Comparer<object>.Create(PivotParts.CompareKeys)).ToList();
        var sharedItems = new Dictionary<int, List<object>>
        {
            [_rowIndex] = _rowSeen.Keys.ToList(),
        };
        if (_colIndex is { } colField)
            sharedItems[colField] = _colSeen.Keys.ToList();
        foreach ((int field, Dictionary<object, int> seen) in _filterSeen)
            sharedItems[field] = seen.Keys.ToList();
        return new PivotRender
        {
            Plan = _plan,
            Cells = RenderCells(rowDisplay, colDisplay),
            Ref = RenderRef(rowDisplay, colDisplay),
            RowField = _rowIndex,
            ColField = _colIndex,
            ValueIndices = _valueIndices,
            ValueCaptions = _plan.Pivot.Values.Select(spec => spec.Caption).ToList(),
            FilterIndices = _filterIndices,
            FilterNames = _filterIndices.Select(index => _names[index]).ToList(),
            RowItems = rowDisplay.Select(key => _rowSeen[key]).ToList(),
            ColItems = colDisplay.Select(key => _colSeen[key]).ToList(),
            RowDisplay = rowDisplay,
            ColDisplay = colDisplay,
            SharedItems = sharedItems,
            ColumnNames = _names.ToList(),
            ValueStats = _valueStats,
            Records = _records,
            FirstHeaderRow = _colIndex is null ? (_plan.Pivot.Values.Count == 1 ? 1 : 0) : 1,
            FirstDataRow = _colIndex is null ? 1 : (_plan.Pivot.Values.Count == 1 ? 2 : 3),
        };
    }

    private List<(int Row, int Column, object? Value)> RenderCells(List<object> rowDisplay, List<object> colDisplay)
    {
        var cells = new List<(int, int, object?)>();
        int startCol = _plan.StartColumn;
        int startRow = _plan.StartRow;
        IReadOnlyList<PivotValue> specs = _plan.Pivot.Values;
        string?[] formats = specs.Select(spec => spec.NumberFormat).ToArray();
        int count = specs.Count;

        void Put(int row, int column, object? value, string? format = null)
        {
            if (value is null)
                return;
            cells.Add((row, column, format is not null && value is not string
                ? new FormattedCell(value, format)
                : value));
        }

        for (int offset = 0; offset < _filterIndices.Count; offset++)
        {
            int pageRow = startRow - 1 - _filterIndices.Count + offset;
            if (pageRow < 0)
                throw new ArgumentException("pivot filters need one free row each above the pivot location");
            Put(pageRow, startCol, _names![_filterIndices[offset]]);
            Put(pageRow, startCol + 1, "(All)");
        }

        if (_colIndex is null)
        {
            Put(startRow, startCol, "Row Labels");
            for (int i = 0; i < count; i++)
                Put(startRow, startCol + 1 + i, specs[i].Caption);
            for (int offset = 0; offset < rowDisplay.Count; offset++)
            {
                object key = rowDisplay[offset];
                int row = startRow + 1 + offset;
                Put(row, startCol, PivotParts.LabelOf(key));
                for (int i = 0; i < count; i++)
                    Put(row, startCol + 1 + i, _rowTotals[key][i].Result(specs[i].Function), formats[i]);
            }
            int grandRow = startRow + 1 + rowDisplay.Count;
            Put(grandRow, startCol, "Grand Total");
            for (int i = 0; i < count; i++)
                Put(grandRow, startCol + 1 + i, _grand[i].Result(specs[i].Function), formats[i]);
            return cells;
        }

        int columns = colDisplay.Count;
        if (count == 1)
        {
            Put(startRow, startCol, specs[0].Caption);
            Put(startRow, startCol + 1, "Column Labels");
            Put(startRow + 1, startCol, "Row Labels");
            for (int offset = 0; offset < columns; offset++)
                Put(startRow + 1, startCol + 1 + offset, PivotParts.LabelOf(colDisplay[offset]));
            Put(startRow + 1, startCol + 1 + columns, "Grand Total");
            for (int offset = 0; offset < rowDisplay.Count; offset++)
            {
                object key = rowDisplay[offset];
                int row = startRow + 2 + offset;
                Put(row, startCol, PivotParts.LabelOf(key));
                for (int column = 0; column < columns; column++)
                {
                    if (_groups.TryGetValue((key, colDisplay[column]), out List<PivotMetric>? metrics))
                        Put(row, startCol + 1 + column, metrics[0].Result(specs[0].Function), formats[0]);
                }
                Put(row, startCol + 1 + columns, _rowTotals[key][0].Result(specs[0].Function), formats[0]);
            }
            int grandRow = startRow + 2 + rowDisplay.Count;
            Put(grandRow, startCol, "Grand Total");
            for (int column = 0; column < columns; column++)
                Put(grandRow, startCol + 1 + column, _colTotals[colDisplay[column]][0].Result(specs[0].Function), formats[0]);
            Put(grandRow, startCol + 1 + columns, _grand[0].Result(specs[0].Function), formats[0]);
            return cells;
        }

        Put(startRow, startCol + 1, "Column Labels");
        for (int column = 0; column < columns; column++)
            Put(startRow + 1, startCol + 1 + column * count, PivotParts.LabelOf(colDisplay[column]));
        int totalStart = startCol + 1 + columns * count;
        for (int i = 0; i < count; i++)
            Put(startRow + 1, totalStart + i, $"Total: {specs[i].Caption}");
        Put(startRow + 2, startCol, "Row Labels");
        for (int column = 0; column < columns; column++)
        {
            for (int i = 0; i < count; i++)
                Put(startRow + 2, startCol + 1 + column * count + i, specs[i].Caption);
        }
        for (int offset = 0; offset < rowDisplay.Count; offset++)
        {
            object key = rowDisplay[offset];
            int row = startRow + 3 + offset;
            Put(row, startCol, PivotParts.LabelOf(key));
            for (int column = 0; column < columns; column++)
            {
                if (!_groups.TryGetValue((key, colDisplay[column]), out List<PivotMetric>? metrics))
                    continue;
                for (int i = 0; i < count; i++)
                    Put(row, startCol + 1 + column * count + i, metrics[i].Result(specs[i].Function), formats[i]);
            }
            for (int i = 0; i < count; i++)
                Put(row, totalStart + i, _rowTotals[key][i].Result(specs[i].Function), formats[i]);
        }
        int grand = startRow + 3 + rowDisplay.Count;
        Put(grand, startCol, "Grand Total");
        for (int column = 0; column < columns; column++)
        {
            for (int i = 0; i < count; i++)
            {
                Put(grand, startCol + 1 + column * count + i,
                    _colTotals[colDisplay[column]][i].Result(specs[i].Function), formats[i]);
            }
        }
        for (int i = 0; i < count; i++)
            Put(grand, totalStart + i, _grand[i].Result(specs[i].Function), formats[i]);
        return cells;
    }

    private string RenderRef(List<object> rowDisplay, List<object> colDisplay)
    {
        int startCol = _plan.StartColumn;
        int startRow = _plan.StartRow;
        int count = _plan.Pivot.Values.Count;
        int endRow;
        int endCol;
        if (_colIndex is null)
        {
            endRow = startRow + 1 + rowDisplay.Count;
            endCol = startCol + count;
        }
        else if (count == 1)
        {
            endRow = startRow + 2 + rowDisplay.Count;
            endCol = startCol + 1 + colDisplay.Count;
        }
        else
        {
            endRow = startRow + 3 + rowDisplay.Count;
            endCol = startCol + 1 + colDisplay.Count * count + count - 1;
        }
        return $"{UpdaterXmlUtils.ColumnToLetters(startCol)}{startRow + 1}:"
            + $"{UpdaterXmlUtils.ColumnToLetters(endCol)}{endRow + 1}";
    }
}

/// <summary>Pivot cache/table definition XML builders, ported from xlspy's pivots module.</summary>
internal static class PivotXml
{
    private const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private const string PivotExtList =
        "<extLst><ext uri=\"{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}\" "
        + "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">"
        + "<x14:pivotTableDefinition hideValuesRow=\"1\"/></ext></extLst>";

    private static string SharedItemsXml(List<object> values)
    {
        if (values.Count == 0)
            return "<sharedItems/>";
        var stats = new PivotStats();
        foreach (object value in values)
            stats.Add(value);
        var items = new StringBuilder();
        foreach (object value in values)
            items.Append(PivotParts.SharedItemXml(value));
        return $"<sharedItems{stats.Attrs()} count=\"{values.Count}\">{items}</sharedItems>";
    }

    internal static string BuildCacheXml(PivotRender render)
    {
        var fields = new StringBuilder();
        for (int index = 0; index < render.ColumnNames.Count; index++)
        {
            string items;
            if (render.SharedItems.TryGetValue(index, out List<object>? shared))
                items = SharedItemsXml(shared);
            else if (render.ValueStats.TryGetValue(index, out PivotStats? stats))
                items = $"<sharedItems{stats.Attrs()}/>";
            else
                items = "<sharedItems/>";
            fields.Append($"<cacheField name=\"{PivotParts.EscapeAttribute(render.ColumnNames[index])}\" numFmtId=\"0\">{items}</cacheField>");
        }
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<pivotCacheDefinition xmlns=\"{MainNamespace}\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            + $"saveData=\"0\" refreshOnLoad=\"1\" createdVersion=\"8\" refreshedVersion=\"8\" "
            + $"minRefreshableVersion=\"3\" recordCount=\"{render.Records}\">"
            + $"<cacheSource type=\"worksheet\"><worksheetSource name=\"{PivotParts.EscapeAttribute(render.Plan.Table.DisplayName)}\"/>"
            + "</cacheSource>"
            + $"<cacheFields count=\"{render.ColumnNames.Count}\">{fields}</cacheFields>"
            + "</pivotCacheDefinition>";
    }

    internal static string BuildTableXml(PivotRender render, IReadOnlyList<int?> dataFieldFormatIds)
    {
        int pivotCount = render.ColumnNames.Count;
        var dataFields = new HashSet<int>(render.ValueIndices);
        int rowField = render.RowField;
        int? colField = render.ColField;

        var fields = new StringBuilder();
        for (int index = 0; index < pivotCount; index++)
        {
            var attrs = new StringBuilder();
            if (index == rowField)
                attrs.Append(" axis=\"axisRow\"");
            if (index == colField)
                attrs.Append(" axis=\"axisCol\"");
            if (render.FilterIndices.Contains(index))
                attrs.Append(" axis=\"axisPage\"");
            if (dataFields.Contains(index))
                attrs.Append(" dataField=\"1\"");
            attrs.Append(" showAll=\"0\"");
            string children = string.Empty;
            if (render.SharedItems.TryGetValue(index, out List<object>? seen))
            {
                List<object> display = index == rowField
                    ? render.RowDisplay
                    : index == colField
                        ? render.ColDisplay
                        : seen.OrderBy(value => value, Comparer<object>.Create(PivotParts.CompareKeys)).ToList();
                var positions = new Dictionary<object, int>();
                for (int i = 0; i < seen.Count; i++)
                    positions[seen[i]] = i;
                var items = new StringBuilder();
                foreach (object value in display)
                    items.Append($"<item x=\"{positions[value]}\"/>");
                children = $"<items count=\"{display.Count + 1}\">{items}<item t=\"default\"/></items>";
            }
            fields.Append($"<pivotField{attrs}>{children}</pivotField>");
        }

        var rowItems = new StringBuilder();
        for (int position = 0; position < render.RowItems.Count; position++)
            rowItems.Append(position == 0 ? "<i><x/></i>" : $"<i><x v=\"{position}\"/></i>");

        int count = render.ValueCaptions.Count;
        string colXml;
        if (colField is null)
        {
            if (count == 1)
            {
                colXml = "<colItems count=\"1\"><i/></colItems>";
            }
            else
            {
                var items = new List<string> { "<i><x/></i>" };
                for (int i = 1; i < count; i++)
                    items.Add($"<i i=\"{i}\"><x v=\"{i}\"/></i>");
                colXml = $"<colFields count=\"1\"><field x=\"-2\"/></colFields>"
                    + $"<colItems count=\"{count}\">{string.Concat(items)}</colItems>";
            }
        }
        else if (count == 1)
        {
            var items = new List<string>();
            for (int position = 0; position < render.ColItems.Count; position++)
                items.Add(position == 0 ? "<i><x/></i>" : $"<i><x v=\"{position}\"/></i>");
            items.Add("<i t=\"grand\"><x/></i>");
            colXml = $"<colFields count=\"1\"><field x=\"{colField.Value}\"/></colFields>"
                + $"<colItems count=\"{items.Count}\">{string.Concat(items)}</colItems>";
        }
        else
        {
            var items = new List<string>();
            for (int position = 0; position < render.ColItems.Count; position++)
            {
                items.Add(position == 0 ? "<i><x/><x/></i>" : $"<i><x v=\"{position}\"/><x/></i>");
                for (int i = 1; i < count; i++)
                    items.Add($"<i r=\"1\" i=\"{i}\"><x v=\"{i}\"/></i>");
            }
            items.Add("<i t=\"grand\"><x/></i>");
            for (int i = 1; i < count; i++)
                items.Add($"<i t=\"grand\" i=\"{i}\"><x/></i>");
            colXml = $"<colFields count=\"2\"><field x=\"{colField.Value}\"/><field x=\"-2\"/></colFields>"
                + $"<colItems count=\"{items.Count}\">{string.Concat(items)}</colItems>";
        }

        string pageXml = string.Empty;
        if (render.FilterIndices.Count > 0)
        {
            string pages = string.Concat(render.FilterIndices.Select(index => $"<pageField fld=\"{index}\" hier=\"-1\"/>"));
            pageXml = $"<pageFields count=\"{render.FilterIndices.Count}\">{pages}</pageFields>";
        }

        var dataFieldsXml = new StringBuilder();
        for (int i = 0; i < render.ValueIndices.Count; i++)
        {
            PivotValue spec = render.Pivot.Values[i];
            string numFmt = dataFieldFormatIds[i] is { } formatId ? $" numFmtId=\"{formatId}\"" : string.Empty;
            string subtotal = spec.Function == "sum"
                ? string.Empty
                : $" subtotal=\"{spec.Function}\"";
            dataFieldsXml.Append(
                $"<dataField name=\"{PivotParts.EscapeAttribute(spec.Caption)}\" fld=\"{render.ValueIndices[i]}\""
                + $"{subtotal} baseField=\"0\" baseItem=\"0\"{numFmt}/>");
        }

        string pageAttrs = render.FilterIndices.Count > 0
            ? $" rowPageCount=\"{render.FilterIndices.Count}\" colPageCount=\"1\""
            : string.Empty;
        string location = $"<location ref=\"{render.Ref}\" firstHeaderRow=\"{render.FirstHeaderRow}\" "
            + $"firstDataRow=\"{render.FirstDataRow}\" firstDataCol=\"1\"{pageAttrs}/>";
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<pivotTableDefinition xmlns=\"{MainNamespace}\" "
            + $"name=\"{PivotParts.EscapeAttribute(render.Plan.Name)}\" cacheId=\"{render.CacheId}\" "
            + "applyNumberFormats=\"0\" applyBorderFormats=\"0\" applyFontFormats=\"0\" "
            + "applyPatternFormats=\"0\" applyAlignmentFormats=\"0\" applyWidthHeightFormats=\"1\" "
            + $"dataCaption=\"{PivotParts.EscapeAttribute(render.Pivot.DataCaption)}\" updatedVersion=\"8\" "
            + "minRefreshableVersion=\"3\" "
            + $"useAutoFormatting=\"{(render.Pivot.AutofitColumns ? 1 : 0)}\" itemPrintTitles=\"1\" "
            + "createdVersion=\"8\" indent=\"0\" outline=\"1\" outlineData=\"1\" multipleFieldFilters=\"0\">"
            + location
            + $"<pivotFields count=\"{pivotCount}\">{fields}</pivotFields>"
            + $"<rowFields count=\"1\"><field x=\"{rowField}\"/></rowFields>"
            + $"<rowItems count=\"{render.RowItems.Count + 1}\">{rowItems}<i t=\"grand\"><x/></i></rowItems>"
            + colXml + pageXml
            + $"<dataFields count=\"{count}\">{dataFieldsXml}</dataFields>"
            + $"<pivotTableStyleInfo name=\"{PivotParts.EscapeAttribute(render.Pivot.Style)}\" showRowHeaders=\"1\" "
            + "showColHeaders=\"1\" showRowStripes=\"0\" showColStripes=\"0\" showLastColumn=\"1\"/>"
            + PivotExtList
            + "</pivotTableDefinition>";
    }

    internal static string BuildTableRelsXml(int cacheId)
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + "<Relationship Id=\"rId1\" "
            + "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" "
            + $"Target=\"../pivotCache/pivotCacheDefinition{cacheId}.xml\"/>"
            + "</Relationships>";
    }
}
