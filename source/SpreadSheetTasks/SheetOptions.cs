using System.Globalization;

namespace SpreadSheetTasks;

/// <summary>
/// Sheet-level options for a <c>WriteSheet</c> call, bundled in one object so a
/// sheet layout can be built once and reused. Pass it to the
/// <c>WriteSheet(..., SheetOptions)</c> overloads; the classic overloads keep
/// working unchanged.
/// </summary>
/// <remarks>
/// Options are validated before any row is written, so a rejected call leaves
/// the writer usable. A few options are not yet representable in XLSB output;
/// the XLSB writer refuses them with <see cref="UnsupportedFeatureException"/>
/// instead of silently dropping them.
/// </remarks>
public sealed class SheetOptions
{
    /// <summary>Style applied to the header row(s); see <see cref="HeaderRows"/>.</summary>
    public CellStyle? HeaderStyle { get; init; }

    /// <summary>Styles for absolute A1 cells or rectangular ranges.</summary>
    public IReadOnlyDictionary<string, CellStyle>? Styles { get; init; }

    /// <summary>Adds an AutoFilter over the written range (starting at the last header row).</summary>
    public bool AutoFilter { get; init; }

    /// <summary>Merged cell ranges such as <c>"A1:C1"</c>. Overlapping or single-cell ranges are rejected.</summary>
    public IReadOnlyList<string>? Merges { get; init; }

    /// <summary>Freeze panes at a cell such as <c>"B2"</c> (rows above and columns left of it stay visible).</summary>
    public string? FreezePanes { get; init; }

    /// <summary>Sheet tab colour as a six-digit RGB hex string, with or without <c>#</c>.</summary>
    public string? TabColor { get; init; }

    /// <summary>Worksheet zoom percentage, 10–400.</summary>
    public int? Zoom { get; init; }

    /// <summary>Whether grid lines are shown. Defaults to <c>true</c>.</summary>
    public bool ShowGridLines { get; init; } = true;

    /// <summary>Whether row/column headings are shown. Defaults to <c>true</c>.</summary>
    public bool ShowRowColHeaders { get; init; } = true;

    /// <summary>Whether zero values are shown. Defaults to <c>true</c>.</summary>
    public bool ShowZeroValues { get; init; } = true;

    /// <summary>Whether column A is placed on the right.</summary>
    public bool RightToLeft { get; init; }

    /// <summary>
    /// Fixed widths for chosen worksheet columns, keyed by column letters
    /// (<c>"A"</c>, <c>"AB"</c>) with widths in Excel character units (0.5–255).
    /// Columns not listed keep their computed width.
    /// </summary>
    public IReadOnlyDictionary<string, double>? ColumnWidths { get; init; }

    /// <summary>
    /// Number of leading rows treated as the header (default 1). The header
    /// style and the default bold cover every header row, and an AutoFilter
    /// starts at the last header row.
    /// </summary>
    public int HeaderRows { get; init; } = 1;

    /// <summary>
    /// Zero-based rows to hide. A hidden row still holds its values; Excel just
    /// does not display it. Rows past the written data are only materialized when
    /// an outline group reaches them.
    /// </summary>
    public IReadOnlyCollection<int>? HiddenRows { get; init; }

    /// <summary>
    /// Columns to hide, keyed by column letters (<c>"B"</c>, <c>"AB"</c>).
    /// Hidden columns keep their values; Excel just does not display them.
    /// </summary>
    public IReadOnlyList<string>? HiddenColumns { get; init; }

    /// <summary>
    /// Explicit row heights in points, keyed by zero-based row index. Values
    /// must be greater than 0 and at most 409.6 points (Excel's limit).
    /// </summary>
    public IReadOnlyDictionary<int, double>? RowHeights { get; init; }

    /// <summary>
    /// Row outline groups shown with Excel's +/- buttons. Groups may nest up to
    /// seven levels; a collapsed group hides its rows and marks the summary row
    /// after the group as collapsed.
    /// </summary>
    public IReadOnlyList<Group>? RowGroups { get; init; }

    /// <summary>
    /// Column outline groups shown with Excel's +/- buttons. Columns may be
    /// given as zero-based indexes or letters (e.g. <c>new Group("D", "F")</c>).
    /// </summary>
    public IReadOnlyList<Group>? ColumnGroups { get; init; }

    /// <summary>
    /// Excel tables (ListObjects) over ranges of the written sheet. Each table
    /// is validated against its header cells as the rows are written; table
    /// names must be unique in the workbook (ignoring case).
    /// </summary>
    public IReadOnlyList<ExcelTable>? Tables { get; init; }

    /// <summary>Data validation rules (dropdown lists, input checks) written with the sheet.</summary>
    public IReadOnlyList<DataValidation>? DataValidations { get; init; }

    /// <summary>
    /// Conditional-formatting rules (cell comparisons, formulas, color scales, data
    /// bars, icon sets, top/bottom, above-average, text, duplicate, time period and
    /// blank/error rules). Both writers emit them with their differential styles;
    /// XLSB refuses differential-style features it cannot encode before any row
    /// is written.
    /// </summary>
    public IReadOnlyList<ConditionalFormatRule>? ConditionalFormats { get; init; }

    /// <summary>
    /// Pictures (PNG, JPEG, GIF or BMP) placed on cells of the written sheet.
    /// Identical images share one media part; supported by both writers.
    /// </summary>
    public IReadOnlyList<Image>? Images { get; init; }

    /// <summary>
    /// Charts anchored to cells of the written sheet: bar, horizontal bar, line,
    /// area, pie, doughnut, scatter and radar charts, including combined charts,
    /// secondary axes, trendlines, error bars and chart formatting. Supported by
    /// both writers.
    /// </summary>
    public IReadOnlyList<Chart>? Charts { get; init; }

    /// <summary>
    /// Classic cell notes keyed by single-cell A1 references (for example
    /// <c>"A2"</c>). Each comment carries its text, author and VML display size;
    /// supported by both writers. Comments on merged cells must use the
    /// top-left cell.
    /// </summary>
    public IReadOnlyDictionary<string, Comment>? Comments { get; init; }

    /// <summary>
    /// Excel 365 threaded comment conversations keyed by single-cell A1
    /// references. Each conversation is written with a classic companion note
    /// carrying the same text so older Excel versions can display it; the cell
    /// cannot also carry a classic note in <see cref="Comments"/>. Supported by
    /// both writers.
    /// </summary>
    public IReadOnlyDictionary<string, ThreadedComment>? ThreadedComments { get; init; }

    /// <summary>
    /// Print layout (page margins, paper/orientation, fit-to-page or scale,
    /// header/footer, print area, repeating titles and manual page breaks).
    /// Supported by both writers; print area and titles become built-in
    /// workbook names.
    /// </summary>
    public PrintSettings? PrintSettings { get; init; }

    /// <summary>
    /// Worksheet protection with optional legacy password hash and selection
    /// flags. Supported by both writers; <c>enabled: false</c> turns the
    /// sheet protection off.
    /// </summary>
    public SheetProtection? SheetProtection { get; init; }

    /// <summary>
    /// Sparkline groups (small line, column or win/loss charts drawn inside
    /// cells) written with the sheet. Supported by both writers (XLSX
    /// <c>extLst</c>, XLSB future-record block).
    /// </summary>
    public IReadOnlyList<SparklineGroup>? Sparklines { get; init; }

    /// <summary>
    /// Drawn shapes and text boxes placed over the written sheet (rectangles,
    /// rounded rectangles, ellipses and text boxes, optionally linked to a
    /// cell's live value). Supported by both writers.
    /// </summary>
    public IReadOnlyList<Shape>? Shapes { get; init; }

    /// <summary>
    /// Compact-layout pivot tables over a table written by the same
    /// <c>WriteSheet</c> call (the source table must be listed in
    /// <see cref="Tables"/> of the same call). Any number of row and column
    /// fields and value fields are supported by both writers.
    /// </summary>
    public IReadOnlyList<PivotTable>? Pivots { get; init; }

    /// <summary>
    /// Table slicers filtering a table written by the same
    /// <c>WriteSheet</c> call. Supported by both writers.
    /// </summary>
    public IReadOnlyList<Slicer>? Slicers { get; init; }

    /// <summary>
    /// Slicers filtering one field of a pivot table written by the same call
    /// (the pivot must be placed on this sheet). Supported by both writers.
    /// </summary>
    public IReadOnlyList<PivotSlicer>? PivotSlicers { get; init; }

    /// <summary>
    /// Timelines filtering one date field of a pivot table written by the
    /// same call. Supported by both writers.
    /// </summary>
    public IReadOnlyList<Timeline>? Timelines { get; init; }
}

/// <summary>Validated, format-independent form of <see cref="SheetOptions"/>.</summary>
internal sealed class ResolvedSheetOptions
{
    public required SheetOptions Source { get; init; }
    public required string[] Merges { get; init; }
    public required Dictionary<int, double> ColumnWidths { get; init; }
    public required HashSet<int> HiddenColumns { get; init; }
    public required HashSet<int> HiddenRows { get; init; }
    public required Dictionary<int, double> RowHeights { get; init; }
    public OutlineIndex? RowOutline { get; init; }
    public OutlineIndex? ColumnOutline { get; init; }
    public required ExcelTable[] Tables { get; init; }
    public required DataValidation[] DataValidations { get; init; }
    public required ConditionalFormatRule[] ConditionalFormats { get; init; }
    public required Image[] Images { get; init; }
    public required Chart[] Charts { get; init; }
    public required SheetComment[] Comments { get; init; }
    public required SheetThreadedComment[] ThreadedComments { get; init; }
    public required SparklineGroup[] Sparklines { get; init; }
    public required Shape[] Shapes { get; init; }
    public required PivotTable[] Pivots { get; init; }
    public required Slicer[] Slicers { get; init; }
    public required PivotSlicer[] PivotSlicers { get; init; }
    public required Timeline[] Timelines { get; init; }
    public PrintSettings? PrintSettings { get; init; }
    public SheetProtection? SheetProtection { get; init; }
    public (int XSplit, int YSplit, string TopLeftCell, string ActivePane)? Freeze { get; init; }
    public string? TabColorRgb { get; init; }

    public bool HasSheetViewSettings =>
        Freeze is not null
        || !Source.ShowGridLines
        || Source.Zoom is not null
        || !Source.ShowRowColHeaders
        || !Source.ShowZeroValues
        || Source.RightToLeft;

    /// <summary>Names of the options that are set to a non-default value (for per-format support checks).</summary>
    public IEnumerable<string> NonDefaultOptionNames()
    {
        if (Merges.Length > 0) yield return nameof(SheetOptions.Merges);
        if (Freeze is not null) yield return nameof(SheetOptions.FreezePanes);
        if (TabColorRgb is not null) yield return nameof(SheetOptions.TabColor);
        if (Source.Zoom is not null) yield return nameof(SheetOptions.Zoom);
        if (!Source.ShowGridLines) yield return nameof(SheetOptions.ShowGridLines);
        if (!Source.ShowRowColHeaders) yield return nameof(SheetOptions.ShowRowColHeaders);
        if (!Source.ShowZeroValues) yield return nameof(SheetOptions.ShowZeroValues);
        if (Source.RightToLeft) yield return nameof(SheetOptions.RightToLeft);
        if (DataValidations.Length > 0) yield return nameof(SheetOptions.DataValidations);
        if (ConditionalFormats.Length > 0) yield return nameof(SheetOptions.ConditionalFormats);
        if (Sparklines.Length > 0) yield return nameof(SheetOptions.Sparklines);
        if (Shapes.Length > 0) yield return nameof(SheetOptions.Shapes);
        if (Pivots.Length > 0) yield return nameof(SheetOptions.Pivots);
        if (Slicers.Length > 0) yield return nameof(SheetOptions.Slicers);
        if (PivotSlicers.Length > 0) yield return nameof(SheetOptions.PivotSlicers);
        if (Timelines.Length > 0) yield return nameof(SheetOptions.Timelines);
    }

    public static ResolvedSheetOptions Resolve(SheetOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        if (options.HeaderRows < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(options.HeaderRows), options.HeaderRows, "HeaderRows must be at least 1.");
        }

        if (options.Zoom is { } zoom && (zoom < 10 || zoom > 400))
        {
            throw new ArgumentOutOfRangeException(nameof(options.Zoom), zoom, "Zoom must be between 10 and 400.");
        }

        string[] merges = options.Merges is null ? [] : A1Reference.NormalizeMergeRanges(options.Merges);
        (int XSplit, int YSplit, string TopLeftCell, string ActivePane)? freeze = null;
        if (!string.IsNullOrWhiteSpace(options.FreezePanes))
        {
            var bounds = A1Reference.ParseRangeBounds(options.FreezePanes);
            if (bounds.FirstRow != bounds.LastRow || bounds.FirstColumn != bounds.LastColumn)
            {
                throw new ArgumentException($"FreezePanes must be a single cell, got '{options.FreezePanes}'.", nameof(options.FreezePanes));
            }

            int xSplit = bounds.FirstColumn;
            int ySplit = bounds.FirstRow;
            if (xSplit > 0 || ySplit > 0)
            {
                string topLeft = $"{UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)}{bounds.FirstRow + 1}";
                string activePane = (xSplit > 0, ySplit > 0) switch
                {
                    (true, true) => "bottomRight",
                    (true, false) => "topRight",
                    _ => "bottomLeft",
                };
                freeze = (xSplit, ySplit, topLeft, activePane);
            }
        }

        string? tabColor = CellStyle.NormalizeColor(options.TabColor, nameof(options.TabColor));
        var widths = new Dictionary<int, double>();
        if (options.ColumnWidths is not null)
        {
            foreach (var (key, width) in options.ColumnWidths)
            {
                int column = ColumnLettersToIndex(key);
                if (!double.IsFinite(width) || width < 0.5 || width > 255)
                {
                    throw new ArgumentOutOfRangeException(nameof(options.ColumnWidths), width, $"Column width for '{key}' must be between 0.5 and 255.");
                }

                widths[column] = width;
            }
        }

        var hiddenColumns = new HashSet<int>();
        if (options.HiddenColumns is not null)
        {
            foreach (string key in options.HiddenColumns)
            {
                ArgumentException.ThrowIfNullOrWhiteSpace(key, nameof(options.HiddenColumns));
                hiddenColumns.Add(ColumnLettersToIndex(key));
            }
        }

        var hiddenRows = new HashSet<int>();
        if (options.HiddenRows is not null)
        {
            foreach (int row in options.HiddenRows)
            {
                if (row < 0 || row >= 1_048_576)
                {
                    throw new ArgumentOutOfRangeException(nameof(options.HiddenRows), row, "Hidden row index must be between 0 and 1048575.");
                }
                hiddenRows.Add(row);
            }
        }

        var rowHeights = new Dictionary<int, double>();
        if (options.RowHeights is not null)
        {
            foreach (var (row, height) in options.RowHeights)
            {
                if (row < 0 || row >= 1_048_576)
                {
                    throw new ArgumentOutOfRangeException(nameof(options.RowHeights), row, "Row height key must be a zero-based row index between 0 and 1048575.");
                }
                if (double.IsNaN(height) || double.IsInfinity(height) || height <= 0 || height > 409.6)
                {
                    throw new ArgumentOutOfRangeException(nameof(options.RowHeights), height, "Row height must be greater than 0 and at most 409.6 points.");
                }
                rowHeights[row] = height;
            }
        }

        OutlineIndex? rowOutline = OutlineBuilder.Build(options.RowGroups, isColumn: false);
        OutlineIndex? columnOutline = OutlineBuilder.Build(options.ColumnGroups, isColumn: true);
        if (columnOutline is not null)
        {
            hiddenColumns.UnionWith(columnOutline.HiddenIndices());
        }

        ExcelTable[] tables = [];
        if (options.Tables is not null)
        {
            tables = new ExcelTable[options.Tables.Count];
            for (int i = 0; i < tables.Length; i++)
            {
                tables[i] = options.Tables[i]
                    ?? throw new ArgumentException("Tables cannot contain null entries.", nameof(options.Tables));
            }
        }

        DataValidation[] dataValidations = [];
        if (options.DataValidations is not null)
        {
            dataValidations = new DataValidation[options.DataValidations.Count];
            for (int i = 0; i < dataValidations.Length; i++)
            {
                dataValidations[i] = options.DataValidations[i]
                    ?? throw new ArgumentException("DataValidations cannot contain null entries.", nameof(options.DataValidations));
            }
        }

        ConditionalFormatRule[] conditionalFormats = [];
        if (options.ConditionalFormats is not null)
        {
            conditionalFormats = new ConditionalFormatRule[options.ConditionalFormats.Count];
            for (int i = 0; i < conditionalFormats.Length; i++)
            {
                ConditionalFormatRule rule = options.ConditionalFormats[i]
                    ?? throw new ArgumentException("ConditionalFormats cannot contain null entries.", nameof(options.ConditionalFormats));
                if (!ConditionalFormattingValidation.IsSupportedRule(rule))
                {
                    throw new ArgumentException(
                        $"unsupported conditional formatting rule {rule.GetType().Name}.",
                        nameof(options.ConditionalFormats));
                }
                if (rule is ColorScaleRule colorScale)
                {
                    foreach (Color color in colorScale.Colors)
                    {
                        if (color.Rgb is null)
                        {
                            throw new ArgumentException("CF colorScale/dataBar colors must be RGB colors.", nameof(options.ConditionalFormats));
                        }
                    }
                }
                else if (rule is DataBarRule dataBar && dataBar.Color.Rgb is null)
                {
                    throw new ArgumentException("CF colorScale/dataBar colors must be RGB colors.", nameof(options.ConditionalFormats));
                }
                conditionalFormats[i] = rule;
            }
        }

        Image[] images = [];
        if (options.Images is not null)
        {
            images = new Image[options.Images.Count];
            for (int i = 0; i < images.Length; i++)
            {
                images[i] = options.Images[i]
                    ?? throw new ArgumentException("Images cannot contain null entries.", nameof(options.Images));
            }
        }

        Chart[] charts = [];
        if (options.Charts is not null)
        {
            charts = new Chart[options.Charts.Count];
            for (int i = 0; i < charts.Length; i++)
            {
                charts[i] = options.Charts[i]
                    ?? throw new ArgumentException("Charts cannot contain null entries.", nameof(options.Charts));
            }
        }

        var mergedBounds = new (int FirstRow, int FirstColumn, int LastRow, int LastColumn)[merges.Length];
        for (int i = 0; i < merges.Length; i++)
        {
            mergedBounds[i] = A1Reference.ParseRangeBounds(merges[i]);
        }

        SheetComment[] comments = [];
        if (options.Comments is not null)
        {
            var seenReferences = new HashSet<string>(StringComparer.Ordinal);
            var commentList = new List<SheetComment>(options.Comments.Count);
            foreach (var pair in options.Comments)
            {
                if (pair.Value is null)
                {
                    throw new ArgumentException("comment values must be Comment objects.", nameof(options.Comments));
                }
                string reference = CommentParts.NormalizeReference(pair.Key);
                if (!seenReferences.Add(reference))
                {
                    throw new ArgumentException($"duplicate comment reference: {reference}", nameof(options.Comments));
                }
                var bounds = A1Reference.ParseRangeBounds(reference);
                foreach (var merged in mergedBounds)
                {
                    bool inside = bounds.FirstRow >= merged.FirstRow && bounds.FirstRow <= merged.LastRow
                        && bounds.FirstColumn >= merged.FirstColumn && bounds.FirstColumn <= merged.LastColumn;
                    if (inside && (bounds.FirstRow != merged.FirstRow || bounds.FirstColumn != merged.FirstColumn))
                    {
                        throw new ArgumentException(
                            "comments on merged cells must use the top-left cell",
                            nameof(options.Comments));
                    }
                }
                commentList.Add(new SheetComment(reference, pair.Value));
            }
            comments = commentList.ToArray();
        }

        SheetThreadedComment[] threadedComments = [];
        if (options.ThreadedComments is not null)
        {
            var seenReferences = new HashSet<string>(StringComparer.Ordinal);
            var seenIds = new HashSet<string>(StringComparer.Ordinal);
            var commentReferences = new HashSet<string>(StringComparer.Ordinal);
            foreach (SheetComment comment in comments)
            {
                commentReferences.Add(comment.Reference);
            }
            var threadedList = new List<SheetThreadedComment>(options.ThreadedComments.Count);
            foreach (var pair in options.ThreadedComments)
            {
                if (pair.Value is null)
                {
                    throw new ArgumentException("threaded comment values must be ThreadedComment objects.", nameof(options.ThreadedComments));
                }
                string reference = CommentParts.NormalizeReference(pair.Key);
                if (!seenReferences.Add(reference))
                {
                    throw new ArgumentException($"duplicate threaded comment reference: {reference}", nameof(options.ThreadedComments));
                }
                if (commentReferences.Contains(reference))
                {
                    throw new ArgumentException($"cell {reference} cannot hold both a note and a threaded comment", nameof(options.ThreadedComments));
                }
                var bounds = A1Reference.ParseRangeBounds(reference);
                foreach (var merged in mergedBounds)
                {
                    bool inside = bounds.FirstRow >= merged.FirstRow && bounds.FirstRow <= merged.LastRow
                        && bounds.FirstColumn >= merged.FirstColumn && bounds.FirstColumn <= merged.LastColumn;
                    if (inside && (bounds.FirstRow != merged.FirstRow || bounds.FirstColumn != merged.FirstColumn))
                    {
                        throw new ArgumentException(
                            "threaded comments on merged cells must use the top-left cell",
                            nameof(options.ThreadedComments));
                    }
                }
                ThreadedComment thread = pair.Value;
                thread.ValidateTree();
                foreach (ThreadedComment message in thread.Messages)
                {
                    if (message.Id is not null)
                    {
                        string normalizedId = ThreadedCommentParts.NormalizeId(message.Id);
                        if (!seenIds.Add(normalizedId))
                        {
                            throw new ArgumentException($"duplicate threaded comment id '{normalizedId}'", nameof(options.ThreadedComments));
                        }
                    }
                }
                threadedList.Add(new SheetThreadedComment(reference, thread));
            }
            threadedComments = threadedList.ToArray();
        }

        SparklineGroup[] sparklines = SparklineParts.Normalize(options.Sparklines);
        Shape[] shapes = ShapeParts.Normalize(options.Shapes);
        PivotTable[] pivots = options.Pivots is null
            ? []
            : options.Pivots.Any(pivot => pivot is null)
                ? throw new ArgumentException("pivots must be PivotTable instances", nameof(options.Pivots))
                : options.Pivots.ToArray();
        Slicer[] slicers = options.Slicers is null
            ? []
            : options.Slicers.Any(slicer => slicer is null)
                ? throw new ArgumentException("slicers must be Slicer instances", nameof(options.Slicers))
                : options.Slicers.ToArray();
        PivotSlicer[] pivotSlicers = options.PivotSlicers is null
            ? []
            : options.PivotSlicers.Any(slicer => slicer is null)
                ? throw new ArgumentException("pivot_slicers must be PivotSlicer instances", nameof(options.PivotSlicers))
                : options.PivotSlicers.ToArray();
        Timeline[] timelines = options.Timelines is null
            ? []
            : options.Timelines.Any(timeline => timeline is null)
                ? throw new ArgumentException("timelines must be Timeline instances", nameof(options.Timelines))
                : options.Timelines.ToArray();

        return new ResolvedSheetOptions
        {
            Source = options,
            Merges = merges,
            ColumnWidths = widths,
            HiddenColumns = hiddenColumns,
            HiddenRows = hiddenRows,
            RowHeights = rowHeights,
            RowOutline = rowOutline,
            ColumnOutline = columnOutline,
            Tables = tables,
            DataValidations = dataValidations,
            ConditionalFormats = conditionalFormats,
            Images = images,
            Charts = charts,
            Comments = comments,
            ThreadedComments = threadedComments,
            Sparklines = sparklines,
            Shapes = shapes,
            Pivots = pivots,
            Slicers = slicers,
            PivotSlicers = pivotSlicers,
            Timelines = timelines,
            PrintSettings = options.PrintSettings,
            SheetProtection = options.SheetProtection,
            Freeze = freeze,
            TabColorRgb = tabColor is null ? null : "FF" + tabColor,
        };
    }

    internal static int ColumnLettersToIndex(string letters)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(letters);
        long column = 0;
        foreach (char c in letters)
        {
            if (!char.IsAsciiLetter(c))
            {
                throw new ArgumentException($"Column width key '{letters}' must be column letters such as 'A' or 'AB'.", nameof(letters));
            }

            column = column * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
            if (column > 16_384)
            {
                throw new ArgumentException($"Column width key '{letters}' is past column XFD.", nameof(letters));
            }
        }

        return (int)column - 1;
    }

    /// <summary>Fixed width for an absolute worksheet column, when one was configured.</summary>
    public bool TryGetColumnWidth(int absoluteColumn, out double width) => ColumnWidths.TryGetValue(absoluteColumn, out width);

    /// <summary>XML attributes for the <c>sheetView</c> element implied by the view options.</summary>
    public string SheetViewAttributes()
    {
        var parts = new List<string>(5);
        if (!Source.ShowGridLines) parts.Add("showGridLines=\"0\"");
        if (!Source.ShowRowColHeaders) parts.Add("showRowColHeaders=\"0\"");
        if (!Source.ShowZeroValues) parts.Add("showZeros=\"0\"");
        if (Source.RightToLeft) parts.Add("rightToLeft=\"1\"");
        if (Source.Zoom is { } zoom) parts.Add($"zoomScale=\"{zoom.ToString(CultureInfo.InvariantCulture)}\"");
        return parts.Count == 0 ? string.Empty : " " + string.Join(" ", parts);
    }
}
