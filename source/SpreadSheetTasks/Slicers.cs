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
}
