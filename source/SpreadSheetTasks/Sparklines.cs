using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks;

/// <summary>
/// One style of sparklines over a data range, shown in location cells,
/// mirroring xlspy's <c>SparklineGroup</c>. <see cref="Data"/> is the source
/// range (optionally sheet-qualified, for example
/// <c>'Sales data'!B2:M2</c>); <see cref="Location"/> is one cell, a column
/// of cells (one data row each) or a row of cells (one data column each).
/// Axis bounds are <c>null</c> (individual), <c>"group"</c>, <c>"individual"</c>
/// or a number fixing that end of the axis.
/// </summary>
public sealed class SparklineGroup
{
    private static readonly HashSet<string> Kinds = new(StringComparer.Ordinal) { "line", "column", "win_loss" };
    private static readonly HashSet<string> EmptyCellModes = new(StringComparer.Ordinal) { "gap", "zero", "connect" };
    private static readonly Regex HexColor = new(@"\A#?([0-9A-Fa-f]{6})\z", RegexOptions.CultureInvariant);

    public SparklineGroup(
        string data,
        string location,
        string kind = "line",
        string color = "#376092",
        string negativeColor = "#D00000",
        string axisColor = "#000000",
        string markerColor = "#D00000",
        string highColor = "#D00000",
        string lowColor = "#D00000",
        string firstColor = "#D00000",
        string lastColor = "#D00000",
        double lineWidth = 0.75,
        bool markers = false,
        bool highPoint = false,
        bool lowPoint = false,
        bool firstPoint = false,
        bool lastPoint = false,
        bool negativePoints = false,
        string emptyCells = "gap",
        bool showHidden = false,
        bool showAxis = false,
        bool rightToLeft = false,
        object? axisMin = null,
        object? axisMax = null)
    {
        ArgumentNullException.ThrowIfNull(data);
        ArgumentNullException.ThrowIfNull(location);
        if (!Kinds.Contains(kind))
            throw new ArgumentException($"sparkline kind must be one of line, column, win_loss, got '{kind}'", nameof(kind));
        if (!EmptyCellModes.Contains(emptyCells))
            throw new ArgumentException($"empty_cells must be one of gap, zero, connect, got '{emptyCells}'", nameof(emptyCells));
        if (!double.IsFinite(lineWidth) || lineWidth <= 0)
            throw new ArgumentException("line_width must be a positive number of points", nameof(lineWidth));
        foreach ((string value, string name) in new[]
        {
            (color, "color"), (negativeColor, "negative_color"), (axisColor, "axis_color"),
            (markerColor, "marker_color"), (highColor, "high_color"), (lowColor, "low_color"),
            (firstColor, "first_color"), (lastColor, "last_color"),
        })
        {
            ArgumentException.ThrowIfNullOrEmpty(value, name);
            if (!HexColor.IsMatch(value))
                throw new ArgumentException($"{name} must be an RGB hex colour such as '#376092', got '{value}'", name);
        }
        ValidateAxis(axisMin, nameof(axisMin));
        ValidateAxis(axisMax, nameof(axisMax));

        Data = data;
        Location = location;
        Kind = kind;
        Color = color;
        NegativeColor = negativeColor;
        AxisColor = axisColor;
        MarkerColor = markerColor;
        HighColor = highColor;
        LowColor = lowColor;
        FirstColor = firstColor;
        LastColor = lastColor;
        LineWidth = lineWidth;
        Markers = markers;
        HighPoint = highPoint;
        LowPoint = lowPoint;
        FirstPoint = firstPoint;
        LastPoint = lastPoint;
        NegativePoints = negativePoints;
        EmptyCells = emptyCells;
        ShowHidden = showHidden;
        ShowAxis = showAxis;
        RightToLeft = rightToLeft;
        AxisMin = axisMin;
        AxisMax = axisMax;
    }

    private static void ValidateAxis(object? value, string paramName)
    {
        if (value is null or "group" or "individual")
            return;
        if (value is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal)
            return;
        throw new ArgumentException($"{paramName} must be a number, 'group', 'individual' or null", paramName);
    }

    public string Data { get; }
    public string Location { get; }
    public string Kind { get; }
    public string Color { get; }
    public string NegativeColor { get; }
    public string AxisColor { get; }
    public string MarkerColor { get; }
    public string HighColor { get; }
    public string LowColor { get; }
    public string FirstColor { get; }
    public string LastColor { get; }
    public double LineWidth { get; }
    public bool Markers { get; }
    public bool HighPoint { get; }
    public bool LowPoint { get; }
    public bool FirstPoint { get; }
    public bool LastPoint { get; }
    public bool NegativePoints { get; }
    public string EmptyCells { get; }
    public bool ShowHidden { get; }
    public bool ShowAxis { get; }
    public bool RightToLeft { get; }
    public object? AxisMin { get; }
    public object? AxisMax { get; }
}

/// <summary>Sparkline XML (XLSX extLst) and BIFF12 (XLSB FRT block) builders, ported from xlspy.</summary>
internal static class SparklineParts
{
    private const string X14Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private const string XmNamespace = "http://schemas.microsoft.com/office/excel/2006/main";
    private const string SparklinesExtUri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
    private const double DefaultLineWidth = 0.75;

    internal static SparklineGroup[] Normalize(IEnumerable<SparklineGroup>? sparklines)
    {
        if (sparklines is null)
            return [];
        List<SparklineGroup> groups = sparklines.ToList();
        foreach (SparklineGroup group in groups)
        {
            if (group is null)
                throw new ArgumentException("sparklines must be SparklineGroup instances");
            _ = Expand(group, "Sheet1");
        }
        return groups.ToArray();
    }

    internal static List<(string Cell, string Formula)> Expand(SparklineGroup group, string sheetName)
    {
        int bang = group.Data.LastIndexOf('!');
        string prefix = bang >= 0
            ? group.Data[..(bang + 1)]
            : PrintSettingsWriter.QuoteSheetName(sheetName) + "!";
        string reference = bang >= 0 ? group.Data[(bang + 1)..] : group.Data;
        var data = A1Reference.ParseRangeBounds(reference);
        var location = A1Reference.ParseRangeBounds(group.Location);
        string CellRef(int column, int row)
            => UpdaterXmlUtils.ColumnToLetters(column) + (row + 1).ToString(CultureInfo.InvariantCulture);

        if (location.FirstColumn == location.LastColumn && location.FirstRow == location.LastRow)
            return [(CellRef(location.FirstColumn, location.FirstRow), prefix + reference)];
        if (location.FirstColumn == location.LastColumn)
        {
            int count = location.LastRow - location.FirstRow + 1;
            int dataRows = data.LastRow - data.FirstRow + 1;
            if (dataRows != count)
            {
                throw new ArgumentException(
                    $"location '{group.Location}' has {count} cells but data '{group.Data}' has {dataRows} rows; " +
                    "a column of cells needs one data row each");
            }
            var result = new List<(string, string)>(count);
            for (int i = 0; i < count; i++)
            {
                result.Add((CellRef(location.FirstColumn, location.FirstRow + i),
                    $"{prefix}{CellRef(data.FirstColumn, data.FirstRow + i)}:{CellRef(data.LastColumn, data.FirstRow + i)}"));
            }
            return result;
        }
        if (location.FirstRow == location.LastRow)
        {
            int count = location.LastColumn - location.FirstColumn + 1;
            int dataColumns = data.LastColumn - data.FirstColumn + 1;
            if (dataColumns != count)
            {
                throw new ArgumentException(
                    $"location '{group.Location}' has {count} cells but data '{group.Data}' has {dataColumns} columns; " +
                    "a row of cells needs one data column each");
            }
            var result = new List<(string, string)>(count);
            for (int i = 0; i < count; i++)
            {
                result.Add((CellRef(location.FirstColumn + i, location.FirstRow),
                    $"{prefix}{CellRef(data.FirstColumn + i, data.FirstRow)}:{CellRef(data.FirstColumn + i, data.LastRow)}"));
            }
            return result;
        }
        throw new ArgumentException(
            $"location '{group.Location}' must be one cell, or a single row or column of cells");
    }

    private static string Argb(string value)
    {
        string hex = value.StartsWith('#') ? value[1..] : value;
        return "FF" + hex.ToUpperInvariant();
    }

    private static string FormatG(double value) => value.ToString("G6", CultureInfo.InvariantCulture);

    private static string EscapeText(string value) => value
        .Replace("&", "&amp;", StringComparison.Ordinal)
        .Replace("<", "&lt;", StringComparison.Ordinal)
        .Replace(">", "&gt;", StringComparison.Ordinal);

    internal static string BuildXlsxExt(SparklineGroup[] groups, string sheetName)
    {
        if (groups.Length == 0)
            return string.Empty;
        var body = new StringBuilder();
        foreach (SparklineGroup group in groups)
            body.Append(SparklineGroupXml(group, sheetName));
        return $"<ext uri=\"{SparklinesExtUri}\" xmlns:x14=\"{X14Namespace}\">"
            + $"<x14:sparklineGroups xmlns:xm=\"{XmNamespace}\">{body}</x14:sparklineGroups></ext>";
    }

    private static string SparklineGroupXml(SparklineGroup group, string sheetName)
    {
        var attrs = new List<string>();
        string? kindType = group.Kind switch
        {
            "line" => null,
            "column" => "column",
            "win_loss" => "stacked",
            _ => null,
        };
        if (kindType is not null)
            attrs.Add($"type=\"{kindType}\"");
        string emptyCells = group.EmptyCells switch { "zero" => "zero", "connect" => "span", _ => "gap" };
        attrs.Add($"displayEmptyCellsAs=\"{emptyCells}\"");
        if (group.NegativePoints)
            attrs.Add("negative=\"1\"");
        if (group.Markers)
            attrs.Add("markers=\"1\"");
        foreach ((bool flag, string name) in new[]
        {
            (group.HighPoint, "high"), (group.LowPoint, "low"), (group.FirstPoint, "first"),
            (group.LastPoint, "last"), (group.ShowHidden, "displayHidden"),
            (group.ShowAxis, "displayXAxis"), (group.RightToLeft, "rightToLeft"),
        })
        {
            if (flag)
                attrs.Add($"{name}=\"1\"");
        }
        if (group.LineWidth != DefaultLineWidth)
            attrs.Add($"lineWeight=\"{FormatG(group.LineWidth)}\"");
        foreach ((string name, object? value) in new[] { ("min", group.AxisMin), ("max", group.AxisMax) })
        {
            if (value is null)
                continue;
            if (value is string text)
            {
                attrs.Add($"{name}AxisType=\"{text}\"");
            }
            else
            {
                attrs.Add($"{name}AxisType=\"custom\"");
                double number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
                attrs.Add($"manual{char.ToUpperInvariant(name[0])}{name[1..]}=\"{FormatG(number)}\"");
            }
        }
        var colors = new StringBuilder();
        foreach ((string tag, string value) in new[]
        {
            ("colorSeries", group.Color), ("colorNegative", group.NegativeColor),
            ("colorAxis", group.AxisColor), ("colorMarkers", group.MarkerColor),
            ("colorFirst", group.FirstColor), ("colorLast", group.LastColor),
            ("colorHigh", group.HighColor), ("colorLow", group.LowColor),
        })
        {
            colors.Append($"<x14:{tag} rgb=\"{Argb(value)}\"/>");
        }
        var sparklines = new StringBuilder();
        foreach ((string cell, string formula) in Expand(group, sheetName))
        {
            sparklines.Append($"<x14:sparkline><xm:f>{EscapeText(formula)}</xm:f><xm:sqref>{cell}</xm:sqref></x14:sparkline>");
        }
        return $"<x14:sparklineGroup {string.Join(" ", attrs)}>{colors}<x14:sparklines>{sparklines}</x14:sparklines></x14:sparklineGroup>";
    }

    internal static byte[] BuildXlsbBin(SparklineGroup[] groups, string sheetName, XlsbFormulaContext context)
    {
        if (groups.Length == 0)
            return Array.Empty<byte>();
        using var output = new MemoryStream();
        WriteRecord(output, 0x23, UInt32Bytes(0x0E02));
        WriteRecord(output, 0x422, Array.Empty<byte>());
        foreach (SparklineGroup group in groups)
        {
            WriteRecord(output, 0x411, GroupPayload(group));
            WriteRecord(output, 0x420, Array.Empty<byte>());
            foreach ((string cell, string formula) in Expand(group, sheetName))
                WriteRecord(output, 0x413, SparklinePayload(cell, formula, context));
            WriteRecord(output, 0x421, Array.Empty<byte>());
            WriteRecord(output, 0x412, Array.Empty<byte>());
        }
        WriteRecord(output, 0x423, Array.Empty<byte>());
        WriteRecord(output, 0x24, Array.Empty<byte>());
        return output.ToArray();
    }

    private static byte[] UInt32Bytes(uint value)
    {
        byte[] bytes = new byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
        return bytes;
    }

    private static void WriteRecord(Stream stream, uint recordId, byte[] payload)
        => TableRules.WriteBrtRecord(stream, recordId, payload);

    private static byte[] ColorRecord(string value)
    {
        // BrtColor: an RGB colour (xColorType 2, valid), no tint, opaque.
        string hex = Argb(value)[2..];
        byte[] rgb = Convert.FromHexString(hex);
        byte[] result = new byte[8];
        result[0] = 0x05;
        result[1] = 0xFF;
        rgb.CopyTo(result.AsSpan(4, 3));
        result[7] = 0xFF;
        return result;
    }

    private static (byte Bits, double Value) AxisCode(object? value, byte individualBits, byte groupBits)
    {
        if (value is string text)
            return (text == "group" ? groupBits : individualBits, 0.0);
        if (value is null)
            return (individualBits, 0.0);
        return (0, Convert.ToDouble(value, CultureInfo.InvariantCulture));
    }

    private static byte[] GroupPayload(SparklineGroup group)
    {
        int emptyCode = group.EmptyCells switch { "zero" => 0, "gap" => 1, _ => 2 };
        byte first = (byte)(emptyCode << 1);
        foreach ((bool flag, byte bit) in new[]
        {
            (group.Markers, (byte)0x08), (group.HighPoint, (byte)0x10), (group.LowPoint, (byte)0x20),
            (group.FirstPoint, (byte)0x40), (group.LastPoint, (byte)0x80),
        })
        {
            if (flag)
                first |= bit;
        }
        (byte minBits, double minValue) = AxisCode(group.AxisMin, 0x10, 0x40);
        (byte maxBits, double maxValue) = AxisCode(group.AxisMax, 0x08, 0x20);
        byte second = (byte)(minBits | maxBits);
        foreach ((bool flag, byte bit) in new[]
        {
            (group.NegativePoints, (byte)0x01), (group.ShowAxis, (byte)0x02),
            (group.ShowHidden, (byte)0x04), (group.RightToLeft, (byte)0x80),
        })
        {
            if (flag)
                second |= bit;
        }
        ushort kindCode = group.Kind switch { "column" => (ushort)1, "win_loss" => (ushort)2, _ => (ushort)0 };
        using var payload = new MemoryStream();
        payload.Write(new byte[6], 0, 6);
        payload.Position = 4;
        payload.WriteByte(first);
        payload.WriteByte(second);
        foreach (string color in new[]
        {
            group.Color, group.NegativeColor, group.AxisColor, group.MarkerColor,
            group.FirstColor, group.LastColor, group.HighColor, group.LowColor,
        })
        {
            byte[] record = ColorRecord(color);
            payload.Write(record, 0, record.Length);
        }
        Span<byte> numbers = stackalloc byte[26];
        BinaryPrimitives.WriteDoubleLittleEndian(numbers.Slice(0, 8), maxValue);
        BinaryPrimitives.WriteDoubleLittleEndian(numbers.Slice(8, 8), minValue);
        BinaryPrimitives.WriteDoubleLittleEndian(numbers.Slice(16, 8), group.LineWidth);
        BinaryPrimitives.WriteUInt16LittleEndian(numbers.Slice(24, 2), kindCode);
        payload.Write(numbers);
        payload.Write(new byte[2], 0, 2);
        return payload.ToArray();
    }

    private static byte[] SparklinePayload(string cell, string formula, XlsbFormulaContext context)
    {
        var bounds = A1Reference.ParseRangeBounds(cell);
        // The expanded formula is sheet-qualified ('Data'!B2:B2); compiling it
        // as-is yields the PtgArea3d token xlspy's encode_reference produces
        // for an explicit sheet.
        byte[] parsed = XlsbFormulaCompiler.Compile(
            formula, context, sheet: null,
            originColumn: 0, originRow: 0, cellRelative: false, operand: "R");
        // Compile wraps tokens in a CellParsedFormula (length + extra length);
        // the sparkline record stores the bare token stream.
        uint tokenLength = BinaryPrimitives.ReadUInt32LittleEndian(parsed.AsSpan(0, 4));
        byte[] rgce = parsed.AsSpan(4, (int)tokenLength).ToArray();
        using var payload = new MemoryStream();
        byte[] word = new byte[4];
        void WriteUInt32s(params uint[] values)
        {
            foreach (uint value in values)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(word, value);
                payload.Write(word, 0, 4);
            }
        }
        WriteUInt32s(0x06, 1, 0x02, 1);
        WriteUInt32s((uint)bounds.FirstRow, (uint)bounds.LastRow, (uint)bounds.FirstColumn, (uint)bounds.LastColumn);
        WriteUInt32s(1, 0x02, (uint)rgce.Length, 0);
        payload.Write(rgce, 0, rgce.Length);
        return payload.ToArray();
    }
}
