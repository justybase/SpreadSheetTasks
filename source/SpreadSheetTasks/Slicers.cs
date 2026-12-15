using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks;

/// <summary>
/// A slicer filtering the table <see cref="Table"/> by its column
/// <see cref="Column"/>, mirroring xlspy's <c>Slicer</c>. The table must be
/// written by the same <c>WriteSheet</c> call; <see cref="Name"/>
/// (default: the column) must be unique within the workbook.
/// </summary>
public sealed class Slicer
{
    public Slicer(
        string table,
        string column,
        string anchor = "H2",
        int width = 144,
        int height = 180,
        string? caption = null,
        string? name = null,
        int columns = 1)
    {
        ArgumentException.ThrowIfNullOrEmpty(table, nameof(table));
        ArgumentException.ThrowIfNullOrEmpty(column, nameof(column));
        ArgumentNullException.ThrowIfNull(anchor);
        var bounds = A1Reference.ParseRangeBounds(anchor);
        if (bounds.FirstColumn != bounds.LastColumn || bounds.FirstRow != bounds.LastRow)
            throw new ArgumentException($"slicer anchor must be a single cell, got '{anchor}'", nameof(anchor));
        if (width <= 0)
            throw new ArgumentException("slicer width must be a positive integer", nameof(width));
        if (height <= 0)
            throw new ArgumentException("slicer height must be a positive integer", nameof(height));
        if (columns <= 0)
            throw new ArgumentException("slicer columns must be a positive integer", nameof(columns));
        if (caption is not null && caption.Length == 0)
            throw new ArgumentException("slicer caption must be a non-empty string or null", nameof(caption));
        if (name is not null && name.Length == 0)
            throw new ArgumentException("slicer name must be a non-empty string or null", nameof(name));
        Table = table;
        Column = column;
        Anchor = anchor;
        Width = width;
        Height = height;
        Caption = caption;
        Name = name;
        Columns = columns;
    }

    public string Table { get; }
    public string Column { get; }
    public string Anchor { get; }
    public int Width { get; }
    public int Height { get; }
    public string? Caption { get; }
    public string? Name { get; }
    public int Columns { get; }

    /// <summary><see cref="Name"/>, or the column name when none is set.</summary>
    public string DisplayName => Name ?? Column;

    /// <summary><see cref="Caption"/>, or the column name when none is set.</summary>
    public string DisplayCaption => Caption ?? Column;

    /// <summary>The defined name linking the slicer to its cache, e.g. <c>Slicer_Region</c>.</summary>
    public string CacheName => "Slicer_" + Regex.Replace(Column, @"\W", "_", RegexOptions.CultureInvariant);
}

/// <summary>
/// A slicer filtering one field of the pivot table <see cref="Pivot"/>
/// written by the same call, placed on the sheet being written at
/// <see cref="Anchor"/> and starting with every item selected.
/// </summary>
public sealed class PivotSlicer
{
    public PivotSlicer(
        string pivot,
        string field,
        string anchor = "H2",
        int width = 144,
        int height = 180,
        string? caption = null,
        string? name = null,
        int columns = 1)
    {
        ArgumentException.ThrowIfNullOrEmpty(pivot, nameof(pivot));
        ArgumentException.ThrowIfNullOrEmpty(field, nameof(field));
        ArgumentNullException.ThrowIfNull(anchor);
        var bounds = A1Reference.ParseRangeBounds(anchor);
        if (bounds.FirstColumn != bounds.LastColumn || bounds.FirstRow != bounds.LastRow)
            throw new ArgumentException($"slicer anchor must be a single cell, got '{anchor}'", nameof(anchor));
        if (width <= 0)
            throw new ArgumentException("slicer width must be a positive integer", nameof(width));
        if (height <= 0)
            throw new ArgumentException("slicer height must be a positive integer", nameof(height));
        if (columns <= 0)
            throw new ArgumentException("slicer columns must be a positive integer", nameof(columns));
        if (caption is not null && caption.Length == 0)
            throw new ArgumentException("pivot slicer caption must be a non-empty string or null", nameof(caption));
        if (name is not null && name.Length == 0)
            throw new ArgumentException("pivot slicer name must be a non-empty string or null", nameof(name));
        Pivot = pivot;
        Field = field;
        Anchor = anchor;
        Width = width;
        Height = height;
        Caption = caption;
        Name = name;
        Columns = columns;
    }

    public string Pivot { get; }
    public string Field { get; }
    public string Anchor { get; }
    public int Width { get; }
    public int Height { get; }
    public string? Caption { get; }
    public string? Name { get; }
    public int Columns { get; }

    public string DisplayName => Name ?? Field;
    public string DisplayCaption => Caption ?? Field;
    public string CacheName => "Slicer_" + Regex.Replace(Field, @"\W", "_", RegexOptions.CultureInvariant);
}

/// <summary>
/// A timeline filtering one date field of the pivot table <see cref="Pivot"/>
/// written by the same call. The timeline covers the field's whole date
/// range at the month level and starts unfiltered.
/// </summary>
public sealed class Timeline
{
    public Timeline(
        string pivot,
        string field,
        string anchor = "H2",
        int width = 220,
        int height = 80,
        string? caption = null,
        string? name = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(pivot, nameof(pivot));
        ArgumentException.ThrowIfNullOrEmpty(field, nameof(field));
        ArgumentNullException.ThrowIfNull(anchor);
        var bounds = A1Reference.ParseRangeBounds(anchor);
        if (bounds.FirstColumn != bounds.LastColumn || bounds.FirstRow != bounds.LastRow)
            throw new ArgumentException($"slicer anchor must be a single cell, got '{anchor}'", nameof(anchor));
        if (width <= 0)
            throw new ArgumentException("slicer width must be a positive integer", nameof(width));
        if (height <= 0)
            throw new ArgumentException("slicer height must be a positive integer", nameof(height));
        if (caption is not null && caption.Length == 0)
            throw new ArgumentException("timeline caption must be a non-empty string or null", nameof(caption));
        if (name is not null && name.Length == 0)
            throw new ArgumentException("timeline name must be a non-empty string or null", nameof(name));
        Pivot = pivot;
        Field = field;
        Anchor = anchor;
        Width = width;
        Height = height;
        Caption = caption;
        Name = name;
    }

    public string Pivot { get; }
    public string Field { get; }
    public string Anchor { get; }
    public int Width { get; }
    public int Height { get; }
    public string? Caption { get; }
    public string? Name { get; }

    /// <summary>Always 1: a timeline lays its levels out vertically, one column wide.</summary>
    public int Columns => 1;

    public string DisplayName => Name ?? Field;
    public string DisplayCaption => Caption ?? Field;
    public string CacheName => "Timeline_" + Regex.Replace(Field, @"\W", "_", RegexOptions.CultureInvariant);
}

/// <summary>Table-slicer part and drawing-frame builders, ported from xlspy's slicers module.</summary>
internal static class SlicerParts
{
    private const string X14Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private const string X15Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    private const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string SlicerDrawingChoice = "http://schemas.microsoft.com/office/drawing/2012/slicer";
    private const string SlicerDrawing = "http://schemas.microsoft.com/office/drawing/2010/slicer";
    private const int EmuPerPixel = 9525;
    private const int ItemRowHeight = 241300;
    private const string FallbackText =
        "This shape represents a table slicer. Table slicers are not supported in this version of Excel.";

    internal static List<Slicer> Normalize(
        Slicer[] slicers,
        IReadOnlyList<ExcelTable> tables,
        HashSet<string> usedNames,
        HashSet<string> usedCaches,
        HashSet<string> usedTargets)
    {
        if (slicers.Length == 0)
            return [];
        var tablesByName = new Dictionary<string, ExcelTable>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelTable table in tables)
            tablesByName[table.DisplayName] = table;
        var result = new List<Slicer>(slicers.Length);
        foreach (Slicer slicer in slicers)
        {
            if (slicer is null)
                throw new ArgumentException("slicers must be Slicer instances");
            if (!tablesByName.TryGetValue(slicer.Table, out ExcelTable? table))
                throw new ArgumentException($"slicer table '{slicer.Table}' is not a table written to this sheet");
            if (!table.HeaderRow)
                throw new ArgumentException($"slicer table '{slicer.Table}' needs a header row");
            if (table.Columns is not null && !table.Columns.Contains(slicer.Column, StringComparer.Ordinal))
                throw new ArgumentException($"slicer column '{slicer.Column}' is not a column of '{slicer.Table}'");
            string targetKey = slicer.Table.ToLowerInvariant() + "" + slicer.Column.ToLowerInvariant();
            if (usedTargets.Contains(targetKey))
                throw new ArgumentException($"column '{slicer.Column}' of '{slicer.Table}' already has a slicer");
            if (usedNames.Contains(slicer.DisplayName))
                throw new ArgumentException($"duplicate slicer name '{slicer.DisplayName}'; pass name=");
            if (usedCaches.Contains(slicer.CacheName))
                throw new ArgumentException($"slicer cache name '{slicer.CacheName}' is already used by another slicer");
            usedNames.Add(slicer.DisplayName);
            usedCaches.Add(slicer.CacheName);
            usedTargets.Add(targetKey);
            result.Add(slicer);
        }
        return result;
    }

    private static string EscapeAttribute(string value) => value
        .Replace("&", "&amp;", StringComparison.Ordinal)
        .Replace("<", "&lt;", StringComparison.Ordinal)
        .Replace(">", "&gt;", StringComparison.Ordinal)
        .Replace("\"", "&quot;", StringComparison.Ordinal);

    private static string EscapeText(string value) => value
        .Replace("&", "&amp;", StringComparison.Ordinal)
        .Replace("<", "&lt;", StringComparison.Ordinal)
        .Replace(">", "&gt;", StringComparison.Ordinal);

    internal static string BuildPartXml(Slicer slicer)
    {
        string columns = slicer.Columns != 1
            ? $" columnCount=\"{slicer.Columns.ToString(CultureInfo.InvariantCulture)}\""
            : string.Empty;
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<slicers xmlns=\"{X14Namespace}\">"
            + $"<slicer name=\"{EscapeAttribute(slicer.DisplayName)}\" cache=\"{EscapeAttribute(slicer.CacheName)}\" "
            + $"caption=\"{EscapeAttribute(slicer.DisplayCaption)}\" rowHeight=\"{ItemRowHeight}\"{columns}/>"
            + "</slicers>";
    }

    internal static string BuildCacheXml(Slicer slicer, int tableId, int columnId)
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<slicerCacheDefinition xmlns=\"{X14Namespace}\" xmlns:x=\"{MainNamespace}\" "
            + $"name=\"{EscapeAttribute(slicer.CacheName)}\" sourceName=\"{EscapeAttribute(slicer.Column)}\">"
            + $"<extLst><x:ext uri=\"{{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}}\" xmlns:x15=\"{X15Namespace}\">"
            + $"<x15:tableSlicerCache tableId=\"{tableId.ToString(CultureInfo.InvariantCulture)}\" column=\"{columnId.ToString(CultureInfo.InvariantCulture)}\"/>"
            + "</x:ext></extLst></slicerCacheDefinition>";
    }

    internal static string BuildFrameXml(Slicer slicer, int objectId)
    {
        var bounds = A1Reference.ParseRangeBounds(slicer.Anchor);
        long cx = (long)slicer.Width * EmuPerPixel;
        long cy = (long)slicer.Height * EmuPerPixel;
        string name = EscapeAttribute(slicer.DisplayName);
        var builder = new StringBuilder();
        builder.Append("<oneCellAnchor><from><col>")
            .Append(bounds.FirstColumn.ToString(CultureInfo.InvariantCulture))
            .Append("</col><colOff>0</colOff><row>")
            .Append(bounds.FirstRow.ToString(CultureInfo.InvariantCulture))
            .Append("</row><rowOff>0</rowOff></from>")
            .Append($"<ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/>")
            .Append("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">")
            .Append($"<mc:Choice xmlns:sle15=\"{SlicerDrawingChoice}\" Requires=\"sle15\">")
            .Append("<graphicFrame macro=\"\"><nvGraphicFramePr>")
            .Append($"<cNvPr id=\"{objectId.ToString(CultureInfo.InvariantCulture)}\" name=\"{name}\"/>")
            .Append("<cNvGraphicFramePr/></nvGraphicFramePr>")
            .Append("<xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xfrm>")
            .Append($"<a:graphic><a:graphicData uri=\"{SlicerDrawing}\">")
            .Append($"<sle:slicer xmlns:sle=\"{SlicerDrawing}\" name=\"{name}\"/>")
            .Append("</a:graphicData></a:graphic></graphicFrame>")
            .Append("</mc:Choice>")
            .Append("<mc:Fallback>")
            .Append("<sp macro=\"\" textlink=\"\"><nvSpPr><cNvPr id=\"0\" name=\"\"/>")
            .Append("<cNvSpPr><a:spLocks noTextEdit=\"1\"/></cNvSpPr></nvSpPr>")
            .Append("<spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>")
            .Append($"<a:ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/></a:xfrm>")
            .Append("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>")
            .Append("<a:solidFill><a:prstClr val=\"white\"/></a:solidFill>")
            .Append("<a:ln w=\"1\"><a:solidFill><a:prstClr val=\"green\"/></a:solidFill></a:ln></spPr>")
            .Append("<txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\"/><a:lstStyle/>")
            .Append($"<a:p><a:r><a:rPr lang=\"en-US\" sz=\"1100\"/><a:t>{EscapeText(FallbackText)}</a:t>")
            .Append("</a:r></a:p></txBody></sp>")
            .Append("</mc:Fallback></mc:AlternateContent>")
            .Append("<clientData/></oneCellAnchor>");
        return builder.ToString();
    }

    internal static List<PivotSlicer> NormalizePivotSlicers(
        PivotSlicer[] slicers,
        IReadOnlyList<PivotPlan> plans,
        HashSet<string> usedNames,
        HashSet<string> usedCaches,
        HashSet<string> usedTargets)
    {
        if (slicers.Length == 0)
            return [];
        var byName = new Dictionary<string, PivotPlan>(StringComparer.OrdinalIgnoreCase);
        foreach (PivotPlan plan in plans)
            byName[plan.Name] = plan;
        var result = new List<PivotSlicer>(slicers.Length);
        foreach (PivotSlicer slicer in slicers)
        {
            if (slicer is null)
                throw new ArgumentException("pivot_slicers must be PivotSlicer instances");
            if (!byName.TryGetValue(slicer.Pivot, out PivotPlan? plan))
                throw new ArgumentException($"pivot slicer pivot '{slicer.Pivot}' is not a pivot written to this sheet");
            var fields = plan.Pivot.Rows.Concat(plan.Pivot.Columns).Concat(plan.Pivot.Filters);
            if (!fields.Any(name => string.Equals(name, slicer.Field, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException($"pivot field '{slicer.Field}' is not a field of pivot '{slicer.Pivot}'");
            string targetKey = $"pivot:{slicer.Pivot.ToLowerInvariant()}{slicer.Field.ToLowerInvariant()}";
            if (usedTargets.Contains(targetKey))
                throw new ArgumentException($"field '{slicer.Field}' of pivot '{slicer.Pivot}' already has a slicer");
            if (usedNames.Contains(slicer.DisplayName))
                throw new ArgumentException($"duplicate slicer name '{slicer.DisplayName}'; pass name=");
            if (usedCaches.Contains(slicer.CacheName))
                throw new ArgumentException($"slicer cache name '{slicer.CacheName}' is already used by another slicer");
            usedNames.Add(slicer.DisplayName);
            usedCaches.Add(slicer.CacheName);
            usedTargets.Add(targetKey);
            result.Add(slicer);
        }
        return result;
    }

    internal static List<Timeline> NormalizeTimelines(
        Timeline[] timelines,
        IReadOnlyList<PivotPlan> plans,
        IReadOnlyList<ExcelTable> tables,
        HashSet<string> usedNames,
        HashSet<string> usedCaches,
        HashSet<string> usedTargets)
    {
        if (timelines.Length == 0)
            return [];
        var byName = new Dictionary<string, PivotPlan>(StringComparer.OrdinalIgnoreCase);
        foreach (PivotPlan plan in plans)
            byName[plan.Name] = plan;
        var tablesByName = new Dictionary<string, ExcelTable>(StringComparer.OrdinalIgnoreCase);
        foreach (ExcelTable table in tables)
            tablesByName[table.DisplayName] = table;
        var result = new List<Timeline>(timelines.Length);
        foreach (Timeline timeline in timelines)
        {
            if (timeline is null)
                throw new ArgumentException("timelines must be Timeline instances");
            if (!byName.TryGetValue(timeline.Pivot, out PivotPlan? plan))
                throw new ArgumentException($"timeline pivot '{timeline.Pivot}' is not a pivot written to this sheet");
            var axisFields = plan.Pivot.Rows.Concat(plan.Pivot.Columns).Concat(plan.Pivot.Filters);
            bool isAxisField = axisFields.Any(name =>
                string.Equals(name, timeline.Field, StringComparison.OrdinalIgnoreCase));
            if (!isAxisField
                && tablesByName.TryGetValue(plan.Pivot.Source, out ExcelTable? table)
                && table.Columns is not null
                && !table.Columns.Any(name => string.Equals(name, timeline.Field, StringComparison.OrdinalIgnoreCase)))
            {
                throw new ArgumentException($"pivot field '{timeline.Field}' is not a field of pivot '{timeline.Pivot}'");
            }
            string targetKey = $"timeline:{timeline.Pivot.ToLowerInvariant()}{timeline.Field.ToLowerInvariant()}";
            if (usedTargets.Contains(targetKey))
                throw new ArgumentException($"field '{timeline.Field}' of pivot '{timeline.Pivot}' already has a timeline");
            if (usedNames.Contains(timeline.DisplayName))
                throw new ArgumentException($"duplicate timeline name '{timeline.DisplayName}'; pass name=");
            if (usedCaches.Contains(timeline.CacheName))
                throw new ArgumentException($"timeline cache name '{timeline.CacheName}' is already used by another slicer");
            usedNames.Add(timeline.DisplayName);
            usedCaches.Add(timeline.CacheName);
            usedTargets.Add(targetKey);
            result.Add(timeline);
        }
        return result;
    }

    internal static (DateOnly Start, DateOnly End) TimelineBounds(PivotRender render, int fieldIndex, string pivotName, string field)
    {
        var dates = new List<DateOnly>();
        if (render.SharedItems.TryGetValue(fieldIndex, out List<object>? items))
        {
            foreach (object value in items)
            {
                switch (value)
                {
                    case DateTime dt:
                        dates.Add(DateOnly.FromDateTime(dt));
                        break;
                    case DateOnly date:
                        dates.Add(date);
                        break;
                    case null:
                        break;
                    default:
                        if (!ReferenceEquals(value, PivotParts.BlankValue) && value is not string { Length: 0 })
                            throw new ArgumentException($"timeline field '{field}' of pivot '{pivotName}' holds non-dates");
                        break;
                }
            }
        }
        if (dates.Count == 0)
        {
            if (!render.ValueStats.TryGetValue(fieldIndex, out PivotStats? stats) || stats.Dates == 0)
                throw new ArgumentException($"timeline field '{field}' of pivot '{pivotName}' has no dates");
            if (stats.Count > 0 || stats.Text)
                throw new ArgumentException($"timeline field '{field}' of pivot '{pivotName}' holds non-dates");
            return (new DateOnly(stats.LowDate!.Value.Year, 1, 1),
                new DateOnly(stats.HighDate!.Value.Year + 1, 1, 1));
        }
        return (new DateOnly(dates.Min().Year, 1, 1), new DateOnly(dates.Max().Year + 1, 1, 1));
    }

    internal static uint PivotCacheUid(string pivotName)
    {
        byte[] namespaceBytes = Convert.FromHexString("6ba7b8119dad11d180b400c04fd430c8");
        byte[] nameBytes = Encoding.UTF8.GetBytes($"xlspy:pivot-slicer-cache:{pivotName}");
        byte[] input = new byte[namespaceBytes.Length + nameBytes.Length];
        namespaceBytes.CopyTo(input, 0);
        nameBytes.CopyTo(input, namespaceBytes.Length);
        byte[] hash = System.Security.Cryptography.SHA1.HashData(input);
        // Python's uuid5().int & 0xFFFFFFFF: the low 32 bits of the big-endian UUID.
        uint value = ((uint)hash[12] << 24) | ((uint)hash[13] << 16) | ((uint)hash[14] << 8) | hash[15];
        return value == 0 ? 1u : value;
    }

    internal static string BuildPivotSlicerCacheXml(PivotSlicer slicer, string pivotName, int tabId, uint cacheId, int itemCount)
    {
        var items = new StringBuilder();
        for (int i = 0; i < itemCount; i++)
            items.Append($"<i x=\"{i.ToString(CultureInfo.InvariantCulture)}\" s=\"1\"/>");
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<slicerCacheDefinition xmlns=\"{X14Namespace}\" "
            + $"name=\"{EscapeAttribute(slicer.CacheName)}\" sourceName=\"{EscapeAttribute(slicer.Field)}\">"
            + $"<pivotTables><pivotTable tabId=\"{tabId.ToString(CultureInfo.InvariantCulture)}\" name=\"{EscapeAttribute(pivotName)}\"/></pivotTables>"
            + $"<data><tabular pivotCacheId=\"{cacheId.ToString(CultureInfo.InvariantCulture)}\"><items count=\"{itemCount.ToString(CultureInfo.InvariantCulture)}\">{items}</items></tabular></data>"
            + "</slicerCacheDefinition>";
    }

    private static string TimelineDateText(DateOnly value)
        => value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + "T00:00:00";

    internal static string BuildTimelineCacheXml(Timeline timeline, string pivotName, int tabId, uint cacheId, DateOnly start, DateOnly end)
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<timelineCacheDefinition xmlns=\"{X15Namespace}\" "
            + $"name=\"{EscapeAttribute(timeline.CacheName)}\" sourceName=\"{EscapeAttribute(timeline.Field)}\">"
            + $"<pivotTables><pivotTable tabId=\"{tabId.ToString(CultureInfo.InvariantCulture)}\" name=\"{EscapeAttribute(pivotName)}\"/></pivotTables>"
            + $"<state minimalRefreshVersion=\"6\" lastRefreshVersion=\"6\" pivotCacheId=\"{cacheId.ToString(CultureInfo.InvariantCulture)}\" filterType=\"unknown\">"
            + $"<bounds startDate=\"{TimelineDateText(start)}\" endDate=\"{TimelineDateText(end)}\"/></state>"
            + "</timelineCacheDefinition>";
    }

    internal static string BuildTimelinePartXml(Timeline timeline, DateOnly scroll)
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<timelines xmlns=\"{X15Namespace}\">"
            + $"<timeline name=\"{EscapeAttribute(timeline.DisplayName)}\" cache=\"{EscapeAttribute(timeline.CacheName)}\" "
            + $"caption=\"{EscapeAttribute(timeline.DisplayCaption)}\" level=\"2\" selectionLevel=\"2\" "
            + $"scrollPosition=\"{TimelineDateText(scroll)}\"/>"
            + "</timelines>";
    }

    internal static string BuildPivotSlicerPartXml(PivotSlicer slicer)
    {
        string columns = slicer.Columns != 1
            ? $" columnCount=\"{slicer.Columns.ToString(CultureInfo.InvariantCulture)}\""
            : string.Empty;
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + $"<slicers xmlns=\"{X14Namespace}\">"
            + $"<slicer name=\"{EscapeAttribute(slicer.DisplayName)}\" cache=\"{EscapeAttribute(slicer.CacheName)}\" "
            + $"caption=\"{EscapeAttribute(slicer.DisplayCaption)}\" rowHeight=\"{ItemRowHeight}\"{columns}/>"
            + "</slicers>";
    }

    internal static string BuildPivotSlicerFrameXml(PivotSlicer slicer, int objectId)
        => BuildSlicerFrameCore(slicer.Anchor, slicer.Width, slicer.Height, slicer.DisplayName, objectId);

    private static string BuildSlicerFrameCore(string anchor, int width, int height, string displayName, int objectId)
    {
        var bounds = A1Reference.ParseRangeBounds(anchor);
        long cx = (long)width * EmuPerPixel;
        long cy = (long)height * EmuPerPixel;
        string name = EscapeAttribute(displayName);
        var builder = new StringBuilder();
        builder.Append("<oneCellAnchor><from><col>")
            .Append(bounds.FirstColumn.ToString(CultureInfo.InvariantCulture))
            .Append("</col><colOff>0</colOff><row>")
            .Append(bounds.FirstRow.ToString(CultureInfo.InvariantCulture))
            .Append("</row><rowOff>0</rowOff></from>")
            .Append($"<ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/>")
            .Append("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">")
            .Append($"<mc:Choice xmlns:sle15=\"{SlicerDrawingChoice}\" Requires=\"sle15\">")
            .Append("<graphicFrame macro=\"\"><nvGraphicFramePr>")
            .Append($"<cNvPr id=\"{objectId.ToString(CultureInfo.InvariantCulture)}\" name=\"{name}\"/>")
            .Append("<cNvGraphicFramePr/></nvGraphicFramePr>")
            .Append("<xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xfrm>")
            .Append($"<a:graphic><a:graphicData uri=\"{SlicerDrawing}\">")
            .Append($"<sle:slicer xmlns:sle=\"{SlicerDrawing}\" name=\"{name}\"/>")
            .Append("</a:graphicData></a:graphic></graphicFrame>")
            .Append("</mc:Choice>")
            .Append("<mc:Fallback>")
            .Append("<sp macro=\"\" textlink=\"\"><nvSpPr><cNvPr id=\"0\" name=\"\"/>")
            .Append("<cNvSpPr><a:spLocks noTextEdit=\"1\"/></cNvSpPr></nvSpPr>")
            .Append("<spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>")
            .Append($"<a:ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/></a:xfrm>")
            .Append("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>")
            .Append("<a:solidFill><a:prstClr val=\"white\"/></a:solidFill>")
            .Append("<a:ln w=\"1\"><a:solidFill><a:prstClr val=\"green\"/></a:solidFill></a:ln></spPr>")
            .Append("<txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\"/><a:lstStyle/>")
            .Append($"<a:p><a:r><a:rPr lang=\"en-US\" sz=\"1100\"/><a:t>{EscapeText(FallbackText)}</a:t>")
            .Append("</a:r></a:p></txBody></sp>")
            .Append("</mc:Fallback></mc:AlternateContent>")
            .Append("<clientData/></oneCellAnchor>");
        return builder.ToString();
    }

    private const string TimeslicerDrawing = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";
    private const string TimelineFallbackText =
        "This shape represents a timeline. Timelines are supported in Excel 2013 and newer. "
        + "Do not move or resize this shape.";

    internal static string BuildTimelineFrameXml(Timeline timeline, int objectId)
    {
        var bounds = A1Reference.ParseRangeBounds(timeline.Anchor);
        long cx = (long)timeline.Width * EmuPerPixel;
        long cy = (long)timeline.Height * EmuPerPixel;
        string name = EscapeAttribute(timeline.DisplayName);
        var builder = new StringBuilder();
        builder.Append("<oneCellAnchor><from><col>")
            .Append(bounds.FirstColumn.ToString(CultureInfo.InvariantCulture))
            .Append("</col><colOff>0</colOff><row>")
            .Append(bounds.FirstRow.ToString(CultureInfo.InvariantCulture))
            .Append("</row><rowOff>0</rowOff></from>")
            .Append($"<ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/>")
            .Append("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">")
            .Append($"<mc:Choice xmlns:tsle=\"{TimeslicerDrawing}\" Requires=\"tsle\">")
            .Append("<graphicFrame macro=\"\"><nvGraphicFramePr>")
            .Append($"<cNvPr id=\"{objectId.ToString(CultureInfo.InvariantCulture)}\" name=\"{name}\"/>")
            .Append("<cNvGraphicFramePr/></nvGraphicFramePr>")
            .Append("<xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xfrm>")
            .Append($"<a:graphic><a:graphicData uri=\"{TimeslicerDrawing}\">")
            .Append($"<tsle:timeslicer xmlns:tsle=\"{TimeslicerDrawing}\" name=\"{name}\"/>")
            .Append("</a:graphicData></a:graphic></graphicFrame>")
            .Append("</mc:Choice>")
            .Append("<mc:Fallback>")
            .Append("<sp macro=\"\" textlink=\"\"><nvSpPr><cNvPr id=\"0\" name=\"\"/>")
            .Append("<cNvSpPr><a:spLocks noTextEdit=\"1\"/></cNvSpPr></nvSpPr>")
            .Append("<spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>")
            .Append($"<a:ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/></a:xfrm>")
            .Append("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>")
            .Append("<a:solidFill><a:prstClr val=\"white\"/></a:solidFill>")
            .Append("<a:ln w=\"1\"><a:solidFill><a:prstClr val=\"green\"/></a:solidFill></a:ln></spPr>")
            .Append("<txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\"/><a:lstStyle/>")
            .Append($"<a:p><a:r><a:rPr lang=\"en-US\" sz=\"1100\"/><a:t>{EscapeText(TimelineFallbackText)}</a:t>")
            .Append("</a:r></a:p></txBody></sp>")
            .Append("</mc:Fallback></mc:AlternateContent>")
            .Append("<clientData/></oneCellAnchor>");
        return builder.ToString();
    }
}
