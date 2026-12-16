using System.Buffers.Binary;
using System.Globalization;
using System.Security.Cryptography;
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
/// report from the source table when the file opens. Any number of row and
/// column fields, optional page (filter) fields and any number of value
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
        if (rowFields.Length == 0)
            throw new ArgumentException("a pivot table needs at least one row field", nameof(rows));
        string[] columnFields = AxisFields(columns, "columns");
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

    /// <summary>The row field names.</summary>
    public IReadOnlyList<string> Rows { get; }

    /// <summary>The column field names (empty when none are on the column axis).</summary>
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
    internal List<int> RowFields { get; init; } = [];
    internal List<int> ColFields { get; init; } = [];
    internal List<(int?[] Tuple, bool Grand)> RowLines { get; init; } = [];
    internal List<(int?[] Tuple, bool Grand)> ColLines { get; init; } = [];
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
    internal string? SourceRefOverride { get; set; }
    internal string? SourceSheetNameOverride { get; set; }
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
    internal bool Unsupported { get; private set; }
    internal int Booleans { get; private set; }
    internal int Nonfinite { get; private set; }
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
            Booleans++;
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
            else
                Unsupported = true;
            return;
        }
        double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
        if (!double.IsFinite(number))
        {
            Other = true;
            Nonfinite++;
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
    private readonly bool _trackAllFields;
    private string[]? _names;
    private int _rowIndex = -1;
    private int? _colIndex;
    private List<int> _rowIndexes = [];
    private List<int> _colIndexes = [];
    private readonly List<Dictionary<object, int>> _rowSeenByField = [];
    private readonly List<Dictionary<object, int>> _colSeenByField = [];
    private readonly Dictionary<string, object[]> _rowTuples = new();
    private readonly Dictionary<string, object[]> _colTuples = new();
    private readonly Dictionary<(string Row, string Col), List<PivotMetric>> _lineGroups = new();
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

    internal PivotFeeder(PivotPlan plan, bool trackAllFields = false)
    {
        _plan = plan;
        _bounds = plan.Table.Bounds;
        _trackAllFields = trackAllFields;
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

        _rowIndexes = _plan.Pivot.Rows.Select(Find).ToList();
        _rowIndex = _rowIndexes[0];
        for (int i = 0; i < _rowIndexes.Count; i++)
            _rowSeenByField.Add(new Dictionary<object, int>());
        _colIndexes = _plan.Pivot.Columns.Select(Find).ToList();
        _colIndex = _colIndexes.Count > 0 ? _colIndexes[0] : null;
        for (int i = 0; i < _colIndexes.Count; i++)
            _colSeenByField.Add(new Dictionary<object, int>());
        _filterIndices = _plan.Pivot.Filters.Select(Find).ToList();
        _valueIndices = _plan.Pivot.Values.Select(spec => Find(spec.Field)).ToList();
        var statFields = new HashSet<int>(_valueIndices);
        if (_trackAllFields)
        {
            var axes = new HashSet<int>(_rowIndexes);
            axes.UnionWith(_colIndexes);
            axes.UnionWith(_filterIndices);
            for (int i = 0; i < names.Length; i++)
            {
                if (!axes.Contains(i))
                    statFields.Add(i);
            }
        }
        foreach (int index in statFields.OrderBy(value => value))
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

    private bool IsMultiRow => _rowIndexes.Count > 1 || _colIndexes.Count > 1;

    private static string TupleKey(int[] indexes, int count)
        => string.Join(",", indexes.Take(count));

    private void FeedRow(Func<int, object?> valueAtAbsoluteColumn)
    {
        if (IsMultiRow)
        {
            FeedRowMulti(valueAtAbsoluteColumn);
            return;
        }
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

    private void FeedRowMulti(Func<int, object?> valueAtAbsoluteColumn)
    {
        object? RawAt(int tableIndex)
            => PivotParts.PivotCellValue(valueAtAbsoluteColumn(_bounds.FirstColumn + tableIndex));
        object KeyAt(int tableIndex) => PivotParts.KeyOf(RawAt(tableIndex));

        int[] TupleIndexes(List<int> fields, List<Dictionary<object, int>> seenByField, Dictionary<string, object[]> tuples, string[] keysOut)
        {
            var values = new object[fields.Count];
            var indexes = new int[fields.Count];
            for (int f = 0; f < fields.Count; f++)
            {
                object key = KeyAt(fields[f]);
                Dictionary<object, int> seen = seenByField[f];
                if (!seen.TryGetValue(key, out int ix))
                {
                    ix = seen.Count;
                    seen[key] = ix;
                }
                values[f] = key;
                indexes[f] = ix;
            }
            tuples.TryAdd(TupleKey(indexes, indexes.Length), values);
            return indexes;
        }

        var rowKeysOut = new string[1];
        int[] rowIndexes = TupleIndexes(_rowIndexes, _rowSeenByField, _rowTuples, rowKeysOut);
        int[] colIndexes = TupleIndexes(_colIndexes, _colSeenByField, _colTuples, rowKeysOut);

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

        void AddTo(string rowKey, string colKey)
        {
            if (!_lineGroups.TryGetValue((rowKey, colKey), out List<PivotMetric>? metrics))
            {
                metrics = NewMetrics(_plan.Pivot.Values.Count);
                _lineGroups[(rowKey, colKey)] = metrics;
            }
            for (int i = 0; i < _valueIndices.Count; i++)
                metrics[i].Add(RawAt(_valueIndices[i]));
        }

        var rowPrefixes = new List<string>();
        for (int level = 0; level < rowIndexes.Length; level++)
            rowPrefixes.Add(TupleKey(rowIndexes, level + 1));
        rowPrefixes.Add("*");
        var colPrefixes = new List<string>();
        if (colIndexes.Length == 0)
        {
            colPrefixes.Add("");
        }
        else
        {
            for (int level = 0; level < colIndexes.Length; level++)
                colPrefixes.Add(TupleKey(colIndexes, level + 1));
            colPrefixes.Add("*");
        }
        foreach (string rowKey in rowPrefixes)
        {
            foreach (string colKey in colPrefixes)
                AddTo(rowKey, colKey);
        }

        foreach ((int fieldIndex, PivotStats stats) in _valueStats)
            stats.Add(RawAt(fieldIndex));
        _records++;
    }

    private PivotRender ResultMulti()
    {
        var comparer = Comparer<object>.Create(PivotParts.CompareKeys);
        int CompareTuples(object[] left, object[] right)
        {
            for (int i = 0; i < left.Length; i++)
            {
                int cmp = comparer.Compare(left[i], right[i]);
                if (cmp != 0)
                    return cmp;
            }
            return 0;
        }
        List<object[]> SortedTuples(Dictionary<string, object[]> tuples)
            => tuples.Values.OrderBy(t => t, Comparer<object[]>.Create(CompareTuples)).ToList();

        List<(int?[] Tuple, bool Grand)> EmitLines(
            List<object[]> tuples, List<Dictionary<object, int>> seenByField, bool subtotalFirst)
        {
            var lines = new List<(int?[], bool)>();
            int fieldCount = seenByField.Count;
            int[] IndexesOf(object[] tuple)
            {
                var result = new int[tuple.Length];
                for (int f = 0; f < tuple.Length; f++)
                    result[f] = seenByField[f][tuple[f]];
                return result;
            }
            void Emit(List<object[]> group, int level)
            {
                if (level == fieldCount - 1)
                {
                    foreach (object[] tuple in group)
                        lines.Add((IndexesOf(tuple).Select(i => (int?)i).ToArray(), false));
                    return;
                }
                int index = 0;
                while (index < group.Count)
                {
                    int end = index + 1;
                    while (end < group.Count && Equals(group[end][level], group[index][level]))
                        end++;
                    int?[] prefix = new int?[fieldCount];
                    int[] firstIndexes = IndexesOf(group[index]);
                    for (int f = 0; f <= level; f++)
                        prefix[f] = firstIndexes[f];
                    if (subtotalFirst)
                        lines.Add((prefix, false));
                    Emit(group.Skip(index).Take(end - index).ToList(), level + 1);
                    if (!subtotalFirst)
                        lines.Add((prefix, false));
                    index = end;
                }
            }
            if (tuples.Count > 0)
                Emit(tuples, 0);
            lines.Add((new int?[fieldCount], true));
            return lines;
        }

        List<object[]> rowTuples = SortedTuples(_rowTuples);
        List<object[]> colTuples = SortedTuples(_colTuples);
        var rowLines = EmitLines(rowTuples, _rowSeenByField, subtotalFirst: true);
        var colLines = _colIndexes.Count > 0
            ? EmitLines(colTuples, _colSeenByField, subtotalFirst: false)
            : new List<(int?[], bool)> { ([], true) };

        var sharedItems = new Dictionary<int, List<object>>();
        for (int f = 0; f < _rowIndexes.Count; f++)
            sharedItems[_rowIndexes[f]] = _rowSeenByField[f].Keys.ToList();
        for (int f = 0; f < _colIndexes.Count; f++)
            sharedItems[_colIndexes[f]] = _colSeenByField[f].Keys.ToList();
        foreach ((int field, Dictionary<object, int> seen) in _filterSeen)
            sharedItems[field] = seen.Keys.ToList();

        int firstDataRow = _colIndexes.Count == 0
            ? 1
            : _plan.Pivot.Values.Count == 1 ? _colIndexes.Count + 1 : _colIndexes.Count + 2;
        int headerRows = firstDataRow;

        return new PivotRender
        {
            Plan = _plan,
            Cells = RenderCellsMulti(rowLines, colLines, headerRows),
            Ref = RenderRefMulti(rowLines.Count, colLines.Count, headerRows),
            RowField = _rowIndex,
            ColField = _colIndex,
            RowFields = _rowIndexes.ToList(),
            ColFields = _colIndexes.ToList(),
            RowLines = rowLines,
            ColLines = colLines,
            ValueIndices = _valueIndices,
            ValueCaptions = _plan.Pivot.Values.Select(spec => spec.Caption).ToList(),
            FilterIndices = _filterIndices,
            FilterNames = _filterIndices.Select(index => _names![index]).ToList(),
            RowItems = rowLines.Where(l => !l.Grand).Select(l => l.Tuple.FirstOrDefault() ?? 0).ToList(),
            ColItems = _colIndexes.Count > 0
                ? colTuples.Select(t => _colSeenByField[0][t[0]]).ToList()
                : [],
            RowDisplay = _rowSeenByField[0].Keys.OrderBy(key => key, comparer).ToList(),
            ColDisplay = _colIndexes.Count > 0
                ? _colSeenByField[0].Keys.OrderBy(key => key, comparer).ToList()
                : [],
            SharedItems = sharedItems,
            ColumnNames = _names!.ToList(),
            ValueStats = _valueStats,
            Records = _records,
            FirstHeaderRow = _colIndexes.Count == 0 ? (_plan.Pivot.Values.Count == 1 ? 1 : 0) : 1,
            FirstDataRow = firstDataRow,
        };
    }

    private string RenderRefMulti(int rowLineCount, int colLineCount, int headerRows)
    {
        int startCol = _plan.StartColumn;
        int startRow = _plan.StartRow;
        int count = _plan.Pivot.Values.Count;
        int endRow = startRow + headerRows + rowLineCount - 1;
        int endCol = _colIndexes.Count == 0
            ? startCol + count
            : startCol + colLineCount * count;
        return $"{UpdaterXmlUtils.ColumnToLetters(startCol)}{startRow + 1}:"
            + $"{UpdaterXmlUtils.ColumnToLetters(endCol)}{endRow + 1}";
    }

    private List<(int Row, int Column, object? Value)> RenderCellsMulti(
        List<(int?[] Tuple, bool Grand)> rowLines,
        List<(int?[] Tuple, bool Grand)> colLines,
        int headerRows)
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

        string LineKey(int?[] tuple)
        {
            if (tuple.All(v => v is null))
                return "*";
            var pinned = tuple.TakeWhile(v => v is not null).Select(v => v!.Value).ToArray();
            return string.Join(",", pinned);
        }
        object? LabelOfLine((int?[] Tuple, bool Grand) line, List<int> fields, List<Dictionary<object, int>> seenByField)
        {
            if (line.Grand)
                return "Grand Total";
            int level = line.Tuple.Count(v => v is not null) - 1;
            if (level < 0)
                return null;
            object? shared = seenByField[level].Keys.ElementAtOrDefault(line.Tuple[level]!.Value);
            return PivotParts.LabelOf(shared);
        }
        List<PivotMetric>? MetricsFor((int?[] Tuple, bool Grand) rowLine, (int?[] Tuple, bool Grand) colLine)
        {
            string rowKey = rowLine.Grand ? "*" : LineKey(rowLine.Tuple);
            string colKey = _colIndexes.Count == 0 ? "" : colLine.Grand ? "*" : LineKey(colLine.Tuple);
            return _lineGroups.TryGetValue((rowKey, colKey), out List<PivotMetric>? metrics) ? metrics : null;
        }

        if (_colIndexes.Count == 0)
        {
            Put(startRow, startCol, "Row Labels");
            for (int i = 0; i < count; i++)
                Put(startRow, startCol + 1 + i, specs[i].Caption);
            for (int li = 0; li < rowLines.Count; li++)
            {
                int row = startRow + 1 + li;
                Put(row, startCol, LabelOfLine(rowLines[li], _rowIndexes, _rowSeenByField));
                List<PivotMetric>? metrics = MetricsFor(rowLines[li], ([], true));
                if (metrics is null)
                    continue;
                for (int i = 0; i < count; i++)
                    Put(row, startCol + 1 + i, metrics[i].Result(specs[i].Function), formats[i]);
            }
            return cells;
        }

        // Header rows: row 0 captions/"Column Labels", then one row per column
        // field, then (when several values) a values-caption row.
        if (count == 1)
            Put(startRow, startCol, specs[0].Caption);
        Put(startRow, startCol + 1, "Column Labels");
        for (int level = 0; level < _colIndexes.Count; level++)
        {
            int headerRow = startRow + 1 + level;
            for (int ci = 0; ci < colLines.Count; ci++)
            {
                var line = colLines[ci];
                int colPos = startCol + 1 + ci * count;
                if (line.Grand)
                {
                    if (level == 0)
                    {
                        Put(headerRow, colPos, count == 1 ? "Grand Total" : $"Total: {specs[0].Caption}");
                        for (int v = 1; v < count; v++)
                            Put(headerRow, colPos + v, $"Total: {specs[v].Caption}");
                    }
                    continue;
                }
                int pinned = line.Tuple.Count(v => v is not null);
                object? shared = _colSeenByField[level].Keys.ElementAtOrDefault(line.Tuple[level] ?? -1);
                if (pinned == level + 1 && pinned < _colIndexes.Count)
                {
                    if (count == 1)
                    {
                        Put(headerRow, colPos, $"{PivotParts.LabelOf(shared)} Total");
                    }
                    else
                    {
                        for (int v = 0; v < count; v++)
                            Put(headerRow, colPos + v, $"{PivotParts.LabelOf(shared)} {specs[v].Caption}");
                    }
                }
                else if (pinned > level)
                {
                    int? prevAtLevel = ci > 0 ? colLines[ci - 1].Tuple[level] : null;
                    if (ci == 0 || prevAtLevel != line.Tuple[level])
                        Put(headerRow, colPos, PivotParts.LabelOf(shared));
                }
            }
        }
        int valuesRow = count > 1 ? startRow + 1 + _colIndexes.Count : -1;
        if (count > 1)
        {
            for (int ci = 0; ci < colLines.Count; ci++)
            {
                (int?[] tuple, bool grand) = colLines[ci];
                // Subtotal and grand-total columns already carry their
                // per-value headings in the column-field header rows.
                if (grand || tuple.Any(v => v is null))
                    continue;
                for (int i = 0; i < count; i++)
                    Put(valuesRow, startCol + 1 + ci * count + i, specs[i].Caption);
            }
        }
        Put(startRow + headerRows - 1, startCol, "Row Labels");

        for (int li = 0; li < rowLines.Count; li++)
        {
            int row = startRow + headerRows + li;
            Put(row, startCol, LabelOfLine(rowLines[li], _rowIndexes, _rowSeenByField));
            for (int ci = 0; ci < colLines.Count; ci++)
            {
                List<PivotMetric>? metrics = MetricsFor(rowLines[li], colLines[ci]);
                if (metrics is null)
                    continue;
                for (int i = 0; i < count; i++)
                    Put(row, startCol + 1 + ci * count + i, metrics[i].Result(specs[i].Function), formats[i]);
            }
        }
        return cells;
    }

    internal PivotRender Result()
    {
        if (_names is null)
        {
            throw new ArgumentException(
                $"pivot source table '{_plan.Table.DisplayName}' never reached its header row; the sheet data ended before the table started");
        }
        if (IsMultiRow)
            return ResultMulti();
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
            + (render.SourceRefOverride is not null
                ? $"<cacheSource type=\"worksheet\"><worksheetSource ref=\"{PivotParts.EscapeAttribute(render.SourceRefOverride)}\" sheet=\"{PivotParts.EscapeAttribute(render.SourceSheetNameOverride ?? string.Empty)}\"/>"
                : $"<cacheSource type=\"worksheet\"><worksheetSource name=\"{PivotParts.EscapeAttribute(render.Plan.Table.DisplayName)}\"/>")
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
        bool multiRow = render.RowFields.Count > 1;
        var rowFieldSet = render.RowFields.Count > 0
            ? new HashSet<int>(render.RowFields)
            : new HashSet<int> { rowField };
        var colFieldSet = render.ColFields.Count > 0
            ? new HashSet<int>(render.ColFields)
            : colField is { } singleCol ? new HashSet<int> { singleCol } : [];

        var fields = new StringBuilder();
        for (int index = 0; index < pivotCount; index++)
        {
            var attrs = new StringBuilder();
            if (rowFieldSet.Contains(index))
                attrs.Append(" axis=\"axisRow\"");
            if (colFieldSet.Contains(index))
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
        if (multiRow)
        {
            int[]? prevPinned = null;
            foreach ((int?[] tuple, bool grand) in render.RowLines)
            {
                if (grand)
                {
                    rowItems.Append("<i t=\"grand\"><x/></i>");
                    continue;
                }
                int[] pinned = tuple.TakeWhile(v => v is not null).Select(v => v!.Value).ToArray();
                int repeat = 0;
                if (prevPinned is not null)
                {
                    while (repeat < pinned.Length && repeat < prevPinned.Length && pinned[repeat] == prevPinned[repeat])
                        repeat++;
                }
                var item = new StringBuilder("<i");
                if (repeat > 0)
                    item.Append($" r=\"{repeat}\"");
                item.Append('>');
                foreach (int v in pinned.Skip(repeat))
                    item.Append(v == 0 ? "<x/>" : $"<x v=\"{v}\"/>");
                item.Append("</i>");
                rowItems.Append(item);
                prevPinned = pinned;
            }
        }
        else
        {
            for (int position = 0; position < render.RowItems.Count; position++)
                rowItems.Append(position == 0 ? "<i><x/></i>" : $"<i><x v=\"{position}\"/></i>");
        }

        int count = render.ValueCaptions.Count;
        string colXml;
        if (render.ColFields.Count > 1)
        {
            var multiItems = new StringBuilder();
            int expandedLines = 0;
            int[]? prevExt = null;
            foreach ((int?[] tuple, bool grand) in render.ColLines)
            {
                if (grand)
                {
                    for (int v = 0; v < count; v++)
                    {
                        multiItems.Append(v == 0 ? "<i t=\"grand\"><x/></i>" : $"<i t=\"grand\" i=\"{v}\"><x/></i>");
                        expandedLines++;
                    }
                    continue;
                }
                int[] pinned = tuple.TakeWhile(v => v is not null).Select(v => v!.Value).ToArray();
                if (pinned.Length < render.ColFields.Count)
                {
                    for (int v = 0; v < count; v++)
                    {
                        multiItems.Append("<i t=\"default\"");
                        if (v > 0)
                            multiItems.Append($" i=\"{v}\"");
                        multiItems.Append('>');
                        foreach (int x in pinned)
                            multiItems.Append(x == 0 ? "<x/>" : $"<x v=\"{x}\"/>");
                        multiItems.Append("</i>");
                        expandedLines++;
                    }
                    prevExt = pinned.Concat(new[] { 0 }).ToArray();
                }
                else
                {
                    for (int v = 0; v < count; v++)
                    {
                        int[] ext = pinned.Concat([v]).ToArray();
                        int repeat = 0;
                        if (prevExt is not null)
                        {
                            while (repeat < ext.Length && repeat < prevExt.Length && ext[repeat] == prevExt[repeat])
                                repeat++;
                        }
                        multiItems.Append("<i");
                        if (repeat > 0)
                            multiItems.Append($" r=\"{repeat}\"");
                        if (v > 0)
                            multiItems.Append($" i=\"{v}\"");
                        multiItems.Append('>');
                        foreach (int x in ext.Skip(repeat))
                            multiItems.Append(x == 0 ? "<x/>" : $"<x v=\"{x}\"/>");
                        multiItems.Append("</i>");
                        expandedLines++;
                        prevExt = ext;
                    }
                }
            }
            colXml = $"<colFields count=\"{render.ColFields.Count + (count > 1 ? 1 : 0)}\">"
                + string.Concat(render.ColFields.Select(f => $"<field x=\"{f}\"/>"))
                + (count > 1 ? "<field x=\"-2\"/>" : string.Empty)
                + "</colFields>"
                + $"<colItems count=\"{expandedLines}\">{multiItems}</colItems>";
        }
        else if (colField is null)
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
            + (multiRow
                ? $"<rowFields count=\"{render.RowFields.Count}\">"
                    + string.Concat(render.RowFields.Select(f => $"<field x=\"{f}\"/>"))
                    + "</rowFields>"
                : $"<rowFields count=\"1\"><field x=\"{rowField}\"/></rowFields>")
            + (multiRow
                ? $"<rowItems count=\"{render.RowLines.Count}\">{rowItems}</rowItems>"
                : $"<rowItems count=\"{render.RowItems.Count + 1}\">{rowItems}<i t=\"grand\"><x/></i></rowItems>")
            + colXml + pageXml
            + $"<dataFields count=\"{count}\">{dataFieldsXml}</dataFields>"
            + $"<pivotTableStyleInfo name=\"{PivotParts.EscapeAttribute(render.Pivot.Style)}\" showRowHeaders=\"1\" "
            + "showColHeaders=\"1\" showRowStripes=\"0\" showColStripes=\"0\" showLastColumn=\"1\"/>"
            + PivotExtList
            + "</pivotTableDefinition>";
    }

    internal static string BuildTableRelsXml(int cacheId, string extension = ".xml")
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            + "<Relationship Id=\"rId1\" "
            + "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" "
            + $"Target=\"../pivotCache/pivotCacheDefinition{cacheId}{extension}\"/>"
            + "</Relationships>";
    }
}

/// <summary>
/// BIFF12 pivot cache/table builders, ported from xlspy's _xlsb_pivots
/// (layouts mapped from files Excel saved; fixed bytes are Excel's own).
/// </summary>
internal static class PivotBinaryXml
{
    private static readonly byte[] AcHeader = Convert.FromHexString("010000100080");
    private static readonly byte[] ViewPrefixBytes = Convert.FromHexString("08414000f2650b20df02000002000803ffffffff0100000000000000");
    private static readonly byte[] VdTail = Convert.FromHexString("010010000000005fa104000a000000ffffffff");
    private static readonly byte[] FieldPrefix = BuildFieldPrefix();
    private static readonly byte[] CacheFlags = Convert.FromHexString("08030814ffffffff");
    private static readonly byte[] PageItemTail = Convert.FromHexString("fe001000ffffffff00");
    private static readonly byte[] UrlNamespaceBytes = Convert.FromHexString("6ba7b8119dad11d180b400c04fd430c8");

    private static byte[] BuildFieldPrefix()
    {
        byte[] prefix = new byte[20];
        BinaryPrimitives.WriteUInt32LittleEndian(prefix, 4);
        return prefix;
    }

    private static byte[] Uid(string kind, int number, string name)
    {
        byte[] input = new byte[UrlNamespaceBytes.Length + Encoding.UTF8.GetByteCount($"xlspy:pivot:{kind}:{number}:{name}")];
        UrlNamespaceBytes.CopyTo(input, 0);
        Encoding.UTF8.GetBytes($"xlspy:pivot:{kind}:{number}:{name}", input.AsSpan(UrlNamespaceBytes.Length));
        byte[] hash = SHA1.HashData(input);
        Span<byte> uuid = hash.AsSpan(0, 16);
        uuid[6] = (byte)((uuid[6] & 0x0F) | 0x50);
        uuid[8] = (byte)((uuid[8] & 0x3F) | 0x80);
        return uuid.ToArray();
    }

    private static byte[] Header(string kind, int number, string name)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x25, AcHeader);
        WriteRecord(output, 0x0C00, Uid(kind, number, name));
        WriteRecord(output, 0x26, Array.Empty<byte>());
        return output.ToArray();
    }

    private static void WriteRecord(Stream stream, uint recordId, byte[] payload)
    {
        byte[] bytes = Biff12UpdaterUtils.BuildRecord(recordId, payload);
        stream.Write(bytes, 0, bytes.Length);
    }

    private static byte[] Record(uint recordId, ReadOnlySpan<byte> payload)
        => Biff12UpdaterUtils.BuildRecord(recordId, payload);

    private static byte[] ViewPrefix(bool autofitColumns)
    {
        byte[] prefix = ViewPrefixBytes.ToArray();
        if (autofitColumns)
            prefix[5] |= 0x01;
        else
            prefix[5] &= 0xFE;
        return prefix;
    }

    private static double ExcelSerial(DateTime value)
    {
        var epoch = value < new DateTime(1900, 3, 1) ? new DateTime(1899, 12, 31) : new DateTime(1899, 12, 30);
        return (value - epoch).TotalDays;
    }

    private const uint FlagBase = 0x0400;
    private const uint FlagNonDate = 0x0002;
    private const uint FlagString = 0x0008;
    private const uint FlagBlank = 0x0010;
    private const uint FlagSemiMixed = 0x0001;
    private const uint FlagMixed = 0x0020;
    private const uint FlagNumber = 0x0140;
    private const uint FlagInteger = 0x0080;
    private const uint FlagDate = 0x0004;
    private const uint FlagRange = 0x0100;

    private static uint TypeFlags(PivotStats stats)
    {
        bool stringlike = stats.Text || stats.Booleans > 0 || stats.Nonfinite > 0;
        bool hasNumber = stats.Count > 0;
        bool hasDate = stats.Dates > 0;
        if (!stringlike && !hasNumber && !hasDate)
        {
            uint flags = FlagBase | FlagNonDate | FlagString | FlagSemiMixed;
            return stats.Blank ? flags | FlagBlank : flags;
        }
        uint result = FlagBase;
        if (hasNumber || stringlike)
            result |= FlagNonDate;
        if (hasDate)
            result |= FlagDate;
        if (stringlike)
            result |= FlagString | FlagSemiMixed;
        if (stats.Blank)
            result |= FlagBlank | FlagSemiMixed;
        if ((hasNumber ? 1 : 0) + (hasDate ? 1 : 0) + (stringlike ? 1 : 0) > 1)
            result |= FlagMixed;
        if (hasNumber && !hasDate)
            result |= FlagNumber | (stats.Integer ? FlagInteger : 0);
        if (hasNumber || hasDate)
            result |= FlagRange;
        return result;
    }

    private static byte[] DatePayload(object value)
    {
        DateTime stamp = value switch
        {
            DateTime dt => dt,
            DateOnly date => date.ToDateTime(TimeOnly.MinValue),
            DateTimeOffset dto => dto.DateTime,
            _ => default,
        };
        byte[] payload = new byte[8];
        BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(0, 2), (ushort)stamp.Year);
        BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(2, 2), (ushort)stamp.Month);
        payload[4] = (byte)stamp.Day;
        payload[5] = (byte)stamp.Hour;
        payload[6] = (byte)stamp.Minute;
        payload[7] = (byte)stamp.Second;
        return payload;
    }

    private static byte[] FieldItems(PivotStats stats, List<object>? values)
    {
        using var output = new MemoryStream();
        using var payload = new MemoryStream();
        Span<byte> word = stackalloc byte[8];
        BinaryPrimitives.WriteUInt16LittleEndian(word, (ushort)TypeFlags(stats));
        payload.Write(word[..2]);
        BinaryPrimitives.WriteUInt32LittleEndian(word, (uint)(values?.Count ?? 0));
        payload.Write(word[..4]);
        if (stats.Dates > 0)
        {
            BinaryPrimitives.WriteDoubleLittleEndian(word, ExcelSerial(stats.LowDate!.Value));
            payload.Write(word);
            BinaryPrimitives.WriteDoubleLittleEndian(word, ExcelSerial(stats.HighDate!.Value));
            payload.Write(word);
        }
        else if (stats.Count > 0)
        {
            BinaryPrimitives.WriteDoubleLittleEndian(word, stats.Low!.Value);
            payload.Write(word);
            BinaryPrimitives.WriteDoubleLittleEndian(word, stats.High!.Value);
            payload.Write(word);
        }
        WriteRecord(output, 0xBD, payload.ToArray());
        if (values is not null)
        {
            foreach (object value in values)
            {
                if (ReferenceEquals(value, PivotParts.BlankValue))
                {
                    WriteRecord(output, 0x14, Array.Empty<byte>());
                }
                else if (value is bool b)
                {
                    WriteRecord(output, 0x16, [b ? (byte)1 : (byte)0]);
                }
                else if (value is DateTime or DateOnly or DateTimeOffset)
                {
                    WriteRecord(output, 0x19, DatePayload(value));
                }
                else if (PivotParts.IsNumber(value))
                {
                    double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                    if (!double.IsFinite(number))
                        WriteRecord(output, 0x17, [0x24]);
                    else
                        WriteRecord(output, 0x15, BitConverter.GetBytes(number));
                }
                else
                {
                    WriteRecord(output, 0x18, XlsbFormulaContext.WideString(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty));
                }
            }
        }
        WriteRecord(output, 0xBE, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] CacheTail(int pivotCacheId = 0)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x23, Convert.FromHexString("020e0000"));
        byte[] tailPayload = new byte[9];
        BinaryPrimitives.WriteUInt32LittleEndian(tailPayload.AsSpan(5, 4), (uint)pivotCacheId);
        WriteRecord(output, 0x42A, tailPayload);
        WriteRecord(output, 0x42B, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        WriteRecord(output, 0x23, Convert.FromHexString("54000200"));
        WriteRecord(output, 0x1421, [0x01]);
        WriteRecord(output, 0x24, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildCacheBin(PivotRender render, int pivotCacheId = 0)
    {
        using var output = new MemoryStream();
        output.Write(Header("cache", render.CacheId, render.Plan.Name));
        using (var defPayload = new MemoryStream())
        {
            defPayload.Write(CacheFlags, 0, CacheFlags.Length);
            Span<byte> number = stackalloc byte[8];
            BinaryPrimitives.WriteDoubleLittleEndian(number, 45000.0);
            defPayload.Write(number);
            defPayload.WriteByte(0x01);
            BinaryPrimitives.WriteUInt32LittleEndian(number, (uint)render.Records);
            defPayload.Write(number[..4]);
            byte[] refreshedBy = XlsbFormulaContext.WideString("xlspy");
            defPayload.Write(refreshedBy, 0, refreshedBy.Length);
            WriteRecord(output, 0xB3, defPayload.ToArray());
        }
        WriteRecord(output, 0xB9, new byte[8]);
        using (var sourcePayload = new MemoryStream())
        {
            if (render.SourceRefOverride is not null)
            {
                sourcePayload.Write([0x00, 0x00, 0x02], 0, 3);
                byte[] sheetWide = XlsbFormulaContext.WideString(render.SourceSheetNameOverride ?? string.Empty);
                sourcePayload.Write(sheetWide, 0, sheetWide.Length);
                var bounds = A1Reference.ParseRangeBounds(render.SourceRefOverride);
                sourcePayload.Write(TableRules.Rfx(bounds.FirstColumn, bounds.FirstRow, bounds.LastColumn, bounds.LastRow));
            }
            else
            {
                sourcePayload.Write([0x01, 0x00, 0x00], 0, 3);
                byte[] nameWide = XlsbFormulaContext.WideString(render.Plan.Table.DisplayName);
                sourcePayload.Write(nameWide, 0, nameWide.Length);
            }
            WriteRecord(output, 0xBB, sourcePayload.ToArray());
        }
        WriteRecord(output, 0xBC, Array.Empty<byte>());
        WriteRecord(output, 0xBA, Array.Empty<byte>());
        WriteRecord(output, 0xB5, BitConverter.GetBytes((uint)render.ColumnNames.Count));
        for (int index = 0; index < render.ColumnNames.Count; index++)
        {
            string name = render.ColumnNames[index];
            List<object>? values = render.SharedItems.TryGetValue(index, out List<object>? shared) ? shared : null;
            PivotStats stats;
            if (values is not null)
            {
                stats = new PivotStats();
                foreach (object value in values)
                    stats.Add(value);
            }
            else
            {
                stats = render.ValueStats.TryGetValue(index, out PivotStats? found) ? found : new PivotStats();
            }
            if (stats.Unsupported)
                throw new ArgumentException($"pivot field '{name}' holds values a pivot table in XLSB cannot store");
            using (var fieldPayload = new MemoryStream())
            {
                fieldPayload.Write(FieldPrefix, 0, FieldPrefix.Length);
                byte[] nameWide = XlsbFormulaContext.WideString(name);
                fieldPayload.Write(nameWide, 0, nameWide.Length);
                WriteRecord(output, 0xB7, fieldPayload.ToArray());
            }
            byte[] items = FieldItems(stats, values);
            output.Write(items, 0, items.Length);
            WriteRecord(output, 0xB8, Array.Empty<byte>());
        }
        WriteRecord(output, 0xB6, Array.Empty<byte>());
        byte[] tail = CacheTail(pivotCacheId);
        output.Write(tail, 0, tail.Length);
        WriteRecord(output, 0xB4, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] ItemsRecords(List<int> indexes)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x11B, BitConverter.GetBytes((uint)(indexes.Count + 1)));
        foreach (int index in indexes)
        {
            byte[] payload = new byte[7];
            BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(3, 4), (uint)index);
            WriteRecord(output, 0x11A, payload);
            WriteRecord(output, 0x119, Array.Empty<byte>());
        }
        byte[] defaultPayload = new byte[7];
        defaultPayload[0] = 0x01;
        BinaryPrimitives.WriteInt32LittleEndian(defaultPayload.AsSpan(3, 4), -1);
        WriteRecord(output, 0x11A, defaultPayload);
        WriteRecord(output, 0x119, Array.Empty<byte>());
        WriteRecord(output, 0x11C, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] Line(int repeat, int kind, List<int> indexes, int data = 0)
    {
        using var output = new MemoryStream();
        byte[] payload = new byte[12];
        BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(0, 2), (ushort)repeat);
        BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(2, 2), (ushort)kind);
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(4, 4), (uint)indexes.Count);
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(8, 4), (uint)data);
        WriteRecord(output, 0x129, payload);
        if (indexes.Count > 0)
        {
            using var indexPayload = new MemoryStream();
            Span<byte> word = stackalloc byte[4];
            foreach (int index in indexes)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(word, (uint)index);
                indexPayload.Write(word);
            }
            WriteRecord(output, 0x184, indexPayload.ToArray());
            WriteRecord(output, 0x185, Array.Empty<byte>());
        }
        WriteRecord(output, 0x12A, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] RowItems(PivotRender render)
    {
        using var output = new MemoryStream();
        var lines = new List<byte[]>();
        if (render.RowFields.Count > 1)
        {
            int[]? prevPinned = null;
            foreach ((int?[] tuple, bool grand) in render.RowLines)
            {
                if (grand)
                {
                    lines.Add(Line(0, 0x0D, [0]));
                    continue;
                }
                int[] pinned = tuple.TakeWhile(v => v is not null).Select(v => v!.Value).ToArray();
                int repeat = 0;
                if (prevPinned is not null)
                {
                    while (repeat < pinned.Length && repeat < prevPinned.Length && pinned[repeat] == prevPinned[repeat])
                        repeat++;
                }
                lines.Add(Line(repeat, 0, pinned.Skip(repeat).ToList()));
                prevPinned = pinned;
            }
        }
        else
        {
            for (int position = 0; position < render.RowItems.Count; position++)
                lines.Add(Line(0, 0, [position]));
            lines.Add(Line(0, 0x0D, [0]));
        }
        WriteRecord(output, 0x12B, BitConverter.GetBytes((uint)lines.Count));
        foreach (byte[] line in lines)
            output.Write(line, 0, line.Length);
        WriteRecord(output, 0x12C, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] FieldList(List<int> fields)
    {
        using var output = new MemoryStream();
        using var payload = new MemoryStream();
        Span<byte> word = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(word, (uint)fields.Count);
        payload.Write(word);
        foreach (int field in fields)
        {
            BinaryPrimitives.WriteInt32LittleEndian(word, field);
            payload.Write(word);
        }
        WriteRecord(output, 0x137, payload.ToArray());
        WriteRecord(output, 0x138, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] ColumnFieldsAndItems(PivotRender render)
    {
        using var output = new MemoryStream();
        int count = render.ValueCaptions.Count;
        var lines = new List<byte[]>();
        if (render.ColFields.Count > 1)
        {
            byte[] fields = FieldList(count > 1
                ? render.ColFields.Concat([-2]).ToList()
                : render.ColFields);
            output.Write(fields, 0, fields.Length);
            int[]? prevExt = null;
            foreach ((int?[] tuple, bool grand) in render.ColLines)
            {
                if (grand)
                {
                    for (int v = 0; v < count; v++)
                        lines.Add(Line(0, 0x0D, [0], v));
                    continue;
                }
                int[] pinned = tuple.TakeWhile(v => v is not null).Select(v => v!.Value).ToArray();
                if (pinned.Length < render.ColFields.Count)
                {
                    for (int v = 0; v < count; v++)
                        lines.Add(Line(0, 1, pinned.ToList(), v));
                    prevExt = pinned.Concat([0]).ToArray();
                }
                else
                {
                    for (int v = 0; v < count; v++)
                    {
                        int[] ext = pinned.Concat([v]).ToArray();
                        int repeat = 0;
                        if (prevExt is not null)
                        {
                            while (repeat < ext.Length && repeat < prevExt.Length && ext[repeat] == prevExt[repeat])
                                repeat++;
                        }
                        lines.Add(Line(repeat, 0, ext.Skip(repeat).ToList(), v));
                        prevExt = ext;
                    }
                }
            }
        }
        else if (render.ColField is null)
        {
            if (count == 1)
            {
                lines.Add(Line(0, 0, []));
            }
            else
            {
                byte[] fields = FieldList([-2]);
                output.Write(fields, 0, fields.Length);
                lines.Add(Line(0, 0, [0]));
                for (int i = 1; i < count; i++)
                    lines.Add(Line(0, 0, [i], i));
            }
        }
        else if (count == 1)
        {
            byte[] fields = FieldList([render.ColField.Value]);
            output.Write(fields, 0, fields.Length);
            for (int position = 0; position < render.ColItems.Count; position++)
                lines.Add(Line(0, 0, [position]));
            lines.Add(Line(0, 0x0D, [0]));
        }
        else
        {
            byte[] fields = FieldList([render.ColField.Value, -2]);
            output.Write(fields, 0, fields.Length);
            for (int position = 0; position < render.ColItems.Count; position++)
            {
                lines.Add(Line(0, 0, [position, 0]));
                for (int i = 1; i < count; i++)
                    lines.Add(Line(1, 0, [i], i));
            }
            lines.Add(Line(0, 0x0D, [0]));
            for (int i = 1; i < count; i++)
                lines.Add(Line(0, 0x0D, [0], i));
        }
        WriteRecord(output, 0x12D, BitConverter.GetBytes((uint)lines.Count));
        foreach (byte[] line in lines)
            output.Write(line, 0, line.Length);
        WriteRecord(output, 0x12E, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] LocationPayload(PivotRender render)
    {
        var bounds = A1Reference.ParseRangeBounds(render.Ref);
        int pages = render.FilterIndices.Count;
        byte[] payload = new byte[36];
        uint[] values =
        [
            (uint)bounds.FirstRow, (uint)bounds.LastRow,
            (uint)bounds.FirstColumn, (uint)bounds.LastColumn,
            (uint)(bounds.FirstRow + render.FirstHeaderRow),
            (uint)(bounds.FirstRow + render.FirstDataRow),
            (uint)(bounds.FirstColumn + 1),
            (uint)pages,
            pages > 0 ? 1u : 0u,
        ];
        for (int i = 0; i < values.Length; i++)
            BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(i * 4, 4), values[i]);
        return payload;
    }

    private static readonly Dictionary<string, uint> SubtotalCodes = new(StringComparer.Ordinal)
    {
        ["sum"] = 0,
        ["count"] = 1,
        ["average"] = 2,
        ["max"] = 3,
        ["min"] = 4,
    };

    private static byte[] LayoutBin(PivotRender render, IReadOnlyList<int?> dataFieldFormatIds)
    {
        using var output = new MemoryStream();
        var dataFields = new HashSet<int>(render.ValueIndices);
        var rowFieldSet = render.RowFields.Count > 0
            ? new HashSet<int>(render.RowFields)
            : new HashSet<int> { render.RowField };
        var colFieldSet = render.ColFields.Count > 0
            ? new HashSet<int>(render.ColFields)
            : render.ColField is { } singleCol ? new HashSet<int> { singleCol } : [];
        WriteRecord(output, 0x11F, BitConverter.GetBytes((uint)render.ColumnNames.Count));
        for (int index = 0; index < render.ColumnNames.Count; index++)
        {
            byte axis = 0;
            if (rowFieldSet.Contains(index))
                axis |= 0x01;
            if (colFieldSet.Contains(index))
                axis |= 0x02;
            if (render.FilterIndices.Contains(index))
                axis |= 0x04;
            if (dataFields.Contains(index))
                axis |= 0x08;
            using (var payload = new MemoryStream())
            {
                payload.WriteByte(axis);
                payload.Write(VdTail, 0, VdTail.Length);
                WriteRecord(output, 0x11D, payload.ToArray());
            }
            if (render.SharedItems.TryGetValue(index, out List<object>? values))
            {
                List<object> display = index == render.RowField
                    ? render.RowDisplay
                    : index == render.ColField
                        ? render.ColDisplay
                        : values.OrderBy(value => value, Comparer<object>.Create(PivotParts.CompareKeys)).ToList();
                var positions = new Dictionary<object, int>();
                for (int i = 0; i < values.Count; i++)
                    positions[values[i]] = i;
                byte[] items = ItemsRecords(display.Select(value => positions[value]).ToList());
                output.Write(items, 0, items.Length);
            }
            WriteRecord(output, 0x11E, Array.Empty<byte>());
        }
        WriteRecord(output, 0x120, Array.Empty<byte>());
        using (var rowFieldsPayload = new MemoryStream())
        {
            Span<byte> word = stackalloc byte[4];
            List<int> rowFieldsList = render.RowFields.Count > 0 ? render.RowFields : [render.RowField];
            BinaryPrimitives.WriteUInt32LittleEndian(word, (uint)rowFieldsList.Count);
            rowFieldsPayload.Write(word);
            foreach (int field in rowFieldsList)
            {
                BinaryPrimitives.WriteInt32LittleEndian(word, field);
                rowFieldsPayload.Write(word);
            }
            WriteRecord(output, 0x135, rowFieldsPayload.ToArray());
        }
        WriteRecord(output, 0x136, Array.Empty<byte>());
        byte[] rowItems = RowItems(render);
        output.Write(rowItems, 0, rowItems.Length);
        byte[] columnItems = ColumnFieldsAndItems(render);
        output.Write(columnItems, 0, columnItems.Length);
        if (render.FilterIndices.Count > 0)
        {
            WriteRecord(output, 0x123, BitConverter.GetBytes((uint)render.FilterIndices.Count));
            foreach (int index in render.FilterIndices)
            {
                using var pagePayload = new MemoryStream();
                pagePayload.Write(BitConverter.GetBytes((uint)index), 0, 4);
                pagePayload.Write(PageItemTail, 0, PageItemTail.Length);
                WriteRecord(output, 0x121, pagePayload.ToArray());
                WriteRecord(output, 0x122, Array.Empty<byte>());
            }
            WriteRecord(output, 0x124, Array.Empty<byte>());
        }
        WriteRecord(output, 0x127, BitConverter.GetBytes((uint)render.ValueCaptions.Count));
        for (int i = 0; i < render.ValueIndices.Count; i++)
        {
            PivotValue spec = render.Pivot.Values[i];
            using var payload = new MemoryStream();
            Span<byte> word = stackalloc byte[4];
            foreach (uint value in new[]
            {
                (uint)render.ValueIndices[i],
                SubtotalCodes[spec.Function],
                0u, 0u, 0u,
                (uint)(dataFieldFormatIds[i] ?? 0),
            })
            {
                BinaryPrimitives.WriteUInt32LittleEndian(word, value);
                payload.Write(word);
            }
            payload.WriteByte(0x01);
            byte[] caption = XlsbFormulaContext.WideString(spec.Caption);
            payload.Write(caption, 0, caption.Length);
            WriteRecord(output, 0x125, payload.ToArray());
            WriteRecord(output, 0x126, Array.Empty<byte>());
        }
        WriteRecord(output, 0x128, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] ViewTail()
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x23, Convert.FromHexString("020e0000"));
        WriteRecord(output, 0x426, [.. new byte[9], 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF]);
        WriteRecord(output, 0x427, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        WriteRecord(output, 0x23, Convert.FromHexString("03110000"));
        WriteRecord(output, 0x1388, Convert.FromHexString("010100"));
        WriteRecord(output, 0x1389, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildTableBin(PivotRender render, IReadOnlyList<int?> dataFieldFormatIds)
    {
        using var output = new MemoryStream();
        output.Write(Header("table", render.PivotId, render.Plan.Name));
        using (var viewPayload = new MemoryStream())
        {
            byte[] prefix = ViewPrefix(render.Pivot.AutofitColumns);
            viewPayload.Write(prefix, 0, prefix.Length);
            viewPayload.Write(BitConverter.GetBytes((uint)render.CacheId), 0, 4);
            byte[] nameWide = XlsbFormulaContext.WideString(render.Plan.Name);
            viewPayload.Write(nameWide, 0, nameWide.Length);
            byte[] captionWide = XlsbFormulaContext.WideString(render.Pivot.DataCaption);
            viewPayload.Write(captionWide, 0, captionWide.Length);
            WriteRecord(output, 0x118, viewPayload.ToArray());
        }
        WriteRecord(output, 0x13A, LocationPayload(render));
        WriteRecord(output, 0x139, Array.Empty<byte>());
        byte[] layout = LayoutBin(render, dataFieldFormatIds);
        output.Write(layout, 0, layout.Length);
        using (var stylePayload = new MemoryStream())
        {
            Span<byte> word = stackalloc byte[2];
            BinaryPrimitives.WriteUInt16LittleEndian(word, 0x0033);
            stylePayload.Write(word);
            byte[] styleWide = XlsbFormulaContext.WideString(render.Pivot.Style);
            stylePayload.Write(styleWide, 0, styleWide.Length);
            WriteRecord(output, 0x201, stylePayload.ToArray());
        }
        byte[] tail = ViewTail();
        output.Write(tail, 0, tail.Length);
        WriteRecord(output, 0x13B, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] RelIdPayload(string relId)
    {
        byte[] encoded = Encoding.Unicode.GetBytes(relId);
        byte[] payload = new byte[6 + encoded.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(0, 4), 0x08);
        BinaryPrimitives.WriteUInt16LittleEndian(payload.AsSpan(4, 2), (ushort)relId.Length);
        encoded.CopyTo(payload.AsSpan(6));
        return payload;
    }

    internal static byte[] BuildSlicersPartBin(IReadOnlyList<(string DisplayName, string CacheName, string DisplayCaption, int Columns)> slicers)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x45B, Array.Empty<byte>());
        Span<byte> word = stackalloc byte[4];
        foreach ((string displayName, string cacheName, string displayCaption, int columns) in slicers)
        {
            using var payload = new MemoryStream();
            payload.WriteByte(0x03);
            foreach (uint value in new uint[] { 0, (uint)columns, 0, 241300u })
            {
                BinaryPrimitives.WriteUInt32LittleEndian(word, value);
                payload.Write(word);
            }
            foreach (string text in new[] { displayName, cacheName, displayCaption })
            {
                byte[] wide = XlsbFormulaContext.WideString(text);
                payload.Write(wide, 0, wide.Length);
            }
            WriteRecord(output, 0x43B, payload.ToArray());
            WriteRecord(output, 0x43C, Array.Empty<byte>());
        }
        WriteRecord(output, 0x45C, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildSlicerCacheBin(Slicer slicer, int tableId, int columnId)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x433, Array.Empty<byte>());
        using (var defPayload = new MemoryStream())
        {
            byte[] cacheWide = XlsbFormulaContext.WideString(slicer.CacheName);
            defPayload.Write(cacheWide, 0, cacheWide.Length);
            byte[] columnWide = XlsbFormulaContext.WideString(slicer.Column);
            defPayload.Write(columnWide, 0, columnWide.Length);
            WriteRecord(output, 0x435, defPayload.ToArray());
        }
        WriteRecord(output, 0x43D, BitConverter.GetBytes(0u));
        WriteRecord(output, 0x23, BitConverter.GetBytes(0x0F03u));
        using (var tablePayload = new MemoryStream())
        {
            Span<byte> word = stackalloc byte[4];
            foreach (uint value in new uint[] { 0, (uint)columnId, (uint)tableId })
            {
                BinaryPrimitives.WriteUInt32LittleEndian(word, value);
                tablePayload.Write(word);
            }
            tablePayload.WriteByte(0x15);
            WriteRecord(output, 0x81D, tablePayload.ToArray());
        }
        WriteRecord(output, 0x81E, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        WriteRecord(output, 0x436, Array.Empty<byte>());
        WriteRecord(output, 0x434, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildPivotSlicerCacheBin(PivotSlicer slicer, string pivotName, int tabId, uint pivotCacheId, int itemCount)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x433, Array.Empty<byte>());
        using (var defPayload = new MemoryStream())
        {
            byte[] cacheWide = XlsbFormulaContext.WideString(slicer.CacheName);
            defPayload.Write(cacheWide, 0, cacheWide.Length);
            byte[] fieldWide = XlsbFormulaContext.WideString(slicer.Field);
            defPayload.Write(fieldWide, 0, fieldWide.Length);
            WriteRecord(output, 0x435, defPayload.ToArray());
        }
        using (var pivotTablesPayload = new MemoryStream())
        {
            pivotTablesPayload.Write(BitConverter.GetBytes(1u), 0, 4);
            pivotTablesPayload.Write(BitConverter.GetBytes((uint)tabId), 0, 4);
            byte[] nameWide = XlsbFormulaContext.WideString(pivotName);
            pivotTablesPayload.Write(nameWide, 0, nameWide.Length);
            WriteRecord(output, 0x43D, pivotTablesPayload.ToArray());
        }
        using (var pcdPayload = new MemoryStream())
        {
            pcdPayload.Write(BitConverter.GetBytes(0u), 0, 4);
            pcdPayload.Write(BitConverter.GetBytes(pivotCacheId), 0, 4);
            pcdPayload.WriteByte(0x35);
            WriteRecord(output, 0x44C, pcdPayload.ToArray());
        }
        using (var itemsPayload = new MemoryStream())
        {
            itemsPayload.Write(BitConverter.GetBytes((uint)itemCount), 0, 4);
            for (int i = 0; i < itemCount; i++)
            {
                itemsPayload.Write(BitConverter.GetBytes((uint)i), 0, 4);
                itemsPayload.WriteByte(1);
            }
            WriteRecord(output, 0x44E, itemsPayload.ToArray());
        }
        WriteRecord(output, 0x44D, Array.Empty<byte>());
        WriteRecord(output, 0x436, Array.Empty<byte>());
        WriteRecord(output, 0x434, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildSheetSlicersBin(string relId)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x23, BitConverter.GetBytes(0x0F03u));
        WriteRecord(output, 0x437, Array.Empty<byte>());
        WriteRecord(output, 0x439, RelIdPayload(relId));
        WriteRecord(output, 0x43A, Array.Empty<byte>());
        WriteRecord(output, 0x438, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildSheetTimelinesBin(string relId)
    {
        using var output = new MemoryStream();
        WriteRecord(output, 0x23, BitConverter.GetBytes(0x0F03u));
        WriteRecord(output, 0x827, Array.Empty<byte>());
        WriteRecord(output, 0x829, RelIdPayload(relId));
        WriteRecord(output, 0x82A, Array.Empty<byte>());
        WriteRecord(output, 0x828, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildWorkbookSlicerCachesBin(IReadOnlyList<string> relIds)
    {
        if (relIds.Count == 0)
            return Array.Empty<byte>();
        using var output = new MemoryStream();
        WriteRecord(output, 0x23, BitConverter.GetBytes(0x0F03u));
        WriteRecord(output, 0x81B, Array.Empty<byte>());
        foreach (string relId in relIds)
            WriteRecord(output, 0x81C, RelIdPayload(relId));
        WriteRecord(output, 0x24, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildWorkbookTimelinesBin(IReadOnlyList<string> relIds)
    {
        if (relIds.Count == 0)
            return Array.Empty<byte>();
        using var output = new MemoryStream();
        WriteRecord(output, 0x23, BitConverter.GetBytes(0x0F03u));
        WriteRecord(output, 0x823, Array.Empty<byte>());
        foreach (string relId in relIds)
        {
            WriteRecord(output, 0x825, RelIdPayload(relId));
            WriteRecord(output, 0x826, Array.Empty<byte>());
        }
        WriteRecord(output, 0x824, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        return output.ToArray();
    }

    internal static byte[] BuildWorkbookCachesBin(IReadOnlyList<(int CacheId, string RelId)> cacheIds)
    {
        if (cacheIds.Count == 0)
            return Array.Empty<byte>();
        using var output = new MemoryStream();
        WriteRecord(output, 0x180, Array.Empty<byte>());
        foreach ((int cacheId, string relId) in cacheIds)
        {
            using var payload = new MemoryStream();
            payload.Write(BitConverter.GetBytes((uint)cacheId), 0, 4);
            byte[] relWide = XlsbFormulaContext.WideString(relId);
            payload.Write(relWide, 0, relWide.Length);
            WriteRecord(output, 0x182, payload.ToArray());
            WriteRecord(output, 0x183, Array.Empty<byte>());
        }
        WriteRecord(output, 0x181, Array.Empty<byte>());
        return output.ToArray();
    }
}
