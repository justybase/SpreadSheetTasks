using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Numerics;
using System.Text;

namespace SpreadSheetTasks
{
    /// <summary>Captured cell values for XLSB chart caches.</summary>
    internal sealed class ChartCellStore
    {
        private readonly Dictionary<int, (int FirstRow, object?[] Slots)> _columns;

        internal ChartCellStore(Dictionary<int, (int FirstRow, int LastRow)> spans)
        {
            _columns = new Dictionary<int, (int, object?[])>(spans.Count);
            foreach (var pair in spans)
            {
                int length = pair.Value.LastRow - pair.Value.FirstRow + 1;
                _columns[pair.Key] = (pair.Value.FirstRow, new object?[Math.Max(0, length)]);
            }
        }

        internal void Capture(int absoluteRow, int startingColumn, int columnCount, Func<int, object?> getValue)
        {
            foreach (var pair in _columns)
            {
                int relative = pair.Key - startingColumn;
                if (relative < 0 || relative >= columnCount)
                {
                    continue;
                }
                int offset = absoluteRow - pair.Value.FirstRow;
                if ((uint)offset < (uint)pair.Value.Slots.Length)
                {
                    pair.Value.Slots[offset] = getValue(relative);
                }
            }
        }

        internal IReadOnlyList<object?> RangeValues(string reference)
        {
            var (sheet, cells) = ChartRules.SplitSheetRef(reference);
            var bounds = A1Reference.ParseRangeBounds(cells);
            int rowCount = bounds.LastRow - bounds.FirstRow + 1;
            int columnCount = bounds.LastColumn - bounds.FirstColumn + 1;
            var result = new object?[Math.Max(0, rowCount) * Math.Max(0, columnCount)];
            if (sheet is not null)
            {
                return result;
            }
            int index = 0;
            for (int row = bounds.FirstRow; row <= bounds.LastRow; row++)
            {
                for (int column = bounds.FirstColumn; column <= bounds.LastColumn; column++)
                {
                    if (_columns.TryGetValue(column, out var stored))
                    {
                        int offset = row - stored.FirstRow;
                        if ((uint)offset < (uint)stored.Slots.Length)
                        {
                            result[index] = stored.Slots[offset];
                        }
                    }
                    index++;
                }
            }
            return result;
        }
    }

    /// <summary>Shared DrawingML chart builders used by the XLSX and XLSB writers.</summary>
    internal static class ChartParts
    {
        internal const string ChartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
        internal const string ChartRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";

        private const string ChartAxesXml =
            "<catAx><axId val=\"10\"/><scaling><orientation val=\"minMax\"/></scaling>"
            + "<axPos val=\"l\"/><majorTickMark val=\"none\"/><minorTickMark val=\"none\"/>"
            + "<crossAx val=\"100\"/><lblOffset val=\"100\"/></catAx>"
            + "<valAx><axId val=\"100\"/><scaling><orientation val=\"minMax\"/></scaling>"
            + "<axPos val=\"l\"/><majorGridlines/><majorTickMark val=\"none\"/>"
            + "<minorTickMark val=\"none\"/><crossAx val=\"10\"/></valAx>";

        private const string XlsbChartAxesXml =
            "<catAx><axId val=\"10\"/><scaling><orientation val=\"minMax\"/></scaling>"
            + "<delete val=\"0\"/><axPos val=\"b\"/>"
            + "<majorTickMark val=\"none\"/><minorTickMark val=\"none\"/>"
            + "<tickLblPos val=\"nextTo\"/><crossAx val=\"100\"/><lblOffset val=\"100\"/></catAx>"
            + "<valAx><axId val=\"100\"/><scaling><orientation val=\"minMax\"/></scaling>"
            + "<delete val=\"0\"/><axPos val=\"l\"/><majorGridlines/>"
            + "<majorTickMark val=\"none\"/><minorTickMark val=\"none\"/>"
            + "<tickLblPos val=\"nextTo\"/><crossAx val=\"10\"/></valAx>";

        private const string C14Namespace = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
        private const string McNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly string[] LegacyAccents = ["4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"];

        internal static Dictionary<int, (int FirstRow, int LastRow)> ChartCellSpans(IReadOnlyList<Chart> charts)
        {
            var spans = new Dictionary<int, (int FirstRow, int LastRow)>();
            foreach (Chart chart in charts)
            {
                foreach (ChartSeries series in chart.Series)
                {
                    foreach (string? reference in new[] { series.Values, series.Categories, series.XValues, series.TitleCell })
                    {
                        if (reference is null || reference.Contains('!', StringComparison.Ordinal))
                        {
                            continue;
                        }
                        var bounds = A1Reference.ParseRangeBounds(reference);
                        for (int column = bounds.FirstColumn; column <= bounds.LastColumn; column++)
                        {
                            if (spans.TryGetValue(column, out var span))
                            {
                                spans[column] = (Math.Min(span.FirstRow, bounds.FirstRow), Math.Max(span.LastRow, bounds.LastRow));
                            }
                            else
                            {
                                spans[column] = (bounds.FirstRow, bounds.LastRow);
                            }
                        }
                    }
                }
            }
            return spans;
        }

        internal static string BuildChartXml(Chart chart, string sheetName, ChartCellStore? cells = null, bool xlsb = false)
        {
            var parts = new List<string>();
            if (chart.Style is { } style)
            {
                if (xlsb)
                {
                    parts.Add(
                        $"<mc:AlternateContent xmlns:mc=\"{McNamespace}\">"
                        + $"<mc:Choice Requires=\"c14\" xmlns:c14=\"{C14Namespace}\">"
                        + $"<c14:style val=\"{style + 100}\"/></mc:Choice>"
                        + $"<mc:Fallback><style val=\"{style}\"/></mc:Fallback>"
                        + "</mc:AlternateContent>");
                }
                else
                {
                    parts.Add($"<style val=\"{style}\"/>");
                }
            }
            parts.Add("<chart>");
            if (chart.Title is not null)
            {
                parts.Add(ChartTitleXml(chart, xlsb));
            }
            else
            {
                if (chart.Series.Count == 1)
                {
                    parts.Add("<title><overlay val=\"0\"/></title>");
                }
                parts.Add("<autoTitleDeleted val=\"0\"/>");
            }
            string vary = xlsb ? "<varyColors val=\"0\"/>" : string.Empty;
            string labels = chart.LabelsEnabled ? DataLabelsXml(chart.DataLabels ?? new DataLabels()) : string.Empty;
            parts.Add("<plotArea>");
            string? grouping = chart.Grouping is null ? null : ChartRules.Groupings[chart.Grouping];
            int gap = chart.GapWidth ?? 150;
            int hole = chart.HoleSize ?? 50;
            var groups = GroupSeries(chart);
            if (groups.Count > 1 || groups.Any(group => group.Secondary))
            {
                foreach (var group in groups)
                {
                    var groupSeries = new StringBuilder();
                    foreach (int index in group.Indexes)
                    {
                        groupSeries.Append(BuildSeriesXml(chart.Series[index], index, group.Kind, sheetName, cells, xlsb));
                    }
                    string axes = group.Secondary
                        ? "<axId val=\"20\"/><axId val=\"200\"/>"
                        : "<axId val=\"10\"/><axId val=\"100\"/>";
                    parts.Add(GroupXml(group.Kind, groupSeries.ToString(), grouping, vary, labels, axes, gap));
                }
                parts.Add(CombinedAxesXml(chart, groups, xlsb));
                return FinishChart(parts, chart);
            }

            var seriesXml = new StringBuilder();
            for (int index = 0; index < chart.Series.Count; index++)
            {
                seriesXml.Append(BuildSeriesXml(chart.Series[index], index, chart.ChartType, sheetName, cells, xlsb));
            }
            if (chart.ChartType is "bar" or "barh")
            {
                string barDir = chart.ChartType == "bar" ? "col" : "bar";
                string overlap = grouping is not null ? "<overlap val=\"100\"/>" : string.Empty;
                parts.Add(
                    $"<barChart><barDir val=\"{barDir}\"/>"
                    + $"<grouping val=\"{grouping ?? "clustered"}\"/>"
                    + $"{vary}{seriesXml}{labels}"
                    + $"<gapWidth val=\"{gap}\"/>{overlap}<axId val=\"10\"/><axId val=\"100\"/></barChart>"
                    + AxesXml(chart, xlsb));
            }
            else if (chart.ChartType is "line" or "area")
            {
                string tag = chart.ChartType + "Chart";
                parts.Add(
                    $"<{tag}><grouping val=\"{grouping ?? "standard"}\"/>"
                    + $"{vary}{seriesXml}{labels}"
                    + $"<axId val=\"10\"/><axId val=\"100\"/></{tag}>"
                    + AxesXml(chart, xlsb));
            }
            else if (chart.ChartType == "scatter")
            {
                parts.Add(
                    "<scatterChart><scatterStyle val=\"lineMarker\"/>"
                    + $"<varyColors val=\"0\"/>{seriesXml}{labels}"
                    + "<axId val=\"10\"/><axId val=\"100\"/></scatterChart>"
                    + AxesXml(chart, xlsb));
            }
            else if (chart.ChartType == "doughnut")
            {
                parts.Add(
                    $"<doughnutChart><varyColors val=\"1\"/>{seriesXml}{labels}"
                    + $"<firstSliceAng val=\"0\"/><holeSize val=\"{hole}\"/></doughnutChart>");
            }
            else if (chart.ChartType == "radar")
            {
                parts.Add(
                    $"<radarChart><radarStyle val=\"marker\"/>{vary}{seriesXml}{labels}"
                    + "<axId val=\"10\"/><axId val=\"100\"/></radarChart>"
                    + AxesXml(chart, xlsb));
            }
            else if (chart.ChartType == "pie")
            {
                parts.Add($"<pieChart><varyColors val=\"1\"/>{seriesXml}{labels}<firstSliceAng val=\"0\"/></pieChart>");
            }
            else
            {
                throw new ArgumentException($"chart type '{chart.ChartType}' cannot be written yet");
            }
            return FinishChart(parts, chart);
        }

        internal static string BuildChartFrameXml(Chart chart, int position)
        {
            var bounds = A1Reference.ParseRangeBounds(chart.Anchor);
            long widthEmu = RoundToLong(chart.Width * 360000);
            long heightEmu = RoundToLong(chart.Height * 360000);
            return "<oneCellAnchor>"
                + $"<from><col>{bounds.FirstColumn}</col><colOff>0</colOff>"
                + $"<row>{bounds.FirstRow}</row><rowOff>0</rowOff></from>"
                + $"<ext cx=\"{widthEmu}\" cy=\"{heightEmu}\"/>"
                + "<graphicFrame><nvGraphicFramePr>"
                + $"<cNvPr id=\"{position}\" name=\"Chart {position}\"/>"
                + "<cNvGraphicFramePr/></nvGraphicFramePr><xfrm/>"
                + "<a:graphic><a:graphicData "
                + "uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
                + $"<c:chart r:id=\"rId{position}\"/>"
                + "</a:graphicData></a:graphic></graphicFrame>"
                + "<clientData/></oneCellAnchor>";
        }

        private static List<(string Kind, bool Secondary, List<int> Indexes)> GroupSeries(Chart chart)
        {
            var order = new List<(string Kind, bool Secondary)>();
            var map = new Dictionary<(string, bool), List<int>>();
            for (int index = 0; index < chart.Series.Count; index++)
            {
                ChartSeries item = chart.Series[index];
                var key = (item.ChartType ?? chart.ChartType, item.SecondaryAxis);
                if (!map.TryGetValue(key, out List<int>? indexes))
                {
                    indexes = [];
                    map[key] = indexes;
                    order.Add(key);
                }
                indexes.Add(index);
            }
            return order.Select(key => (key.Kind, key.Secondary, map[key])).ToList();
        }

        private static string GroupXml(string kind, string seriesXml, string? grouping, string vary, string labels,
            string axes, int gap)
        {
            if (kind == "bar")
            {
                string overlap = grouping is not null ? "<overlap val=\"100\"/>" : string.Empty;
                return "<barChart><barDir val=\"col\"/>"
                    + $"<grouping val=\"{grouping ?? "clustered"}\"/>"
                    + $"{vary}{seriesXml}{labels}<gapWidth val=\"{gap}\"/>{overlap}{axes}</barChart>";
            }
            string tag = kind + "Chart";
            return $"<{tag}><grouping val=\"{grouping ?? "standard"}\"/>{vary}{seriesXml}{labels}{axes}</{tag}>";
        }

        private static string CombinedAxesXml(Chart chart,
            List<(string Kind, bool Secondary, List<int> Indexes)> groups, bool xlsb)
        {
            bool onlyAreas = groups.All(group => group.Kind == "area");
            string crossBetween = onlyAreas ? "midCat" : "between";
            var builder = new StringBuilder();
            builder.Append(AxisXml("catAx", 10, 100, "b", chart.XAxis, defaultGridlines: false, xlsb: xlsb));
            builder.Append(AxisXml("valAx", 100, 10, "l", chart.YAxis, defaultGridlines: true, crossBetween: crossBetween, xlsb: xlsb));
            if (groups.Any(group => group.Secondary))
            {
                builder.Append(AxisXml("valAx", 200, 20, "r", chart.Y2Axis, defaultGridlines: false,
                    crossBetween: crossBetween, xlsb: xlsb, crosses: "max"));
                builder.Append(AxisXml("catAx", 20, 200, "b", new ChartAxis(visible: false),
                    defaultGridlines: false, xlsb: xlsb, crosses: "autoZero"));
            }
            return builder.ToString();
        }

        private static string BuildSeriesXml(ChartSeries series, int index, string chartType, string sheetName,
            ChartCellStore? cells, bool xlsb)
        {
            string title = SeriesTitleXml(series, sheetName, cells, xlsb);
            (string spPr, string points, string marker) = SeriesStyleXml(series, chartType, index, cells, xlsb);
            string extras = SeriesExtrasXml(series);
            if (chartType == "scatter")
            {
                string xXml = string.Empty;
                if (series.XValues is not null)
                {
                    xXml = xlsb
                        ? CachedRefXml("xVal", sheetName, series.XValues, cells)
                        : RefXml("xVal", sheetName, series.XValues);
                }
                string yXml = xlsb
                    ? RefXml("yVal", sheetName, series.Values, NumCacheXml(GetRangeValues(cells, series.Values)))
                    : RefXml("yVal", sheetName, series.Values);
                return $"<ser><idx val=\"{index}\"/><order val=\"{index}\"/>{title}"
                    + $"{spPr}{marker}{extras}{xXml}{yXml}<smooth val=\"0\"/></ser>";
            }
            string categories = series.Categories is null
                ? string.Empty
                : xlsb
                    ? CachedRefXml("cat", sheetName, series.Categories, cells)
                    : RefXml("cat", sheetName, series.Categories);
            string smooth = xlsb && chartType == "line" ? "<smooth val=\"0\"/>" : string.Empty;
            string values = xlsb
                ? RefXml("val", sheetName, series.Values, NumCacheXml(GetRangeValues(cells, series.Values)))
                : RefXml("val", sheetName, series.Values);
            return $"<ser><idx val=\"{index}\"/><order val=\"{index}\"/>{title}"
                + $"{spPr}{points}{marker}{extras}{categories}{values}{smooth}</ser>";
        }

        private static string SeriesTitleXml(ChartSeries series, string sheetName, ChartCellStore? cells, bool xlsb)
        {
            if (series.TitleCell is not null)
            {
                string formula = EscapeXmlText(ChartRef(sheetName, series.TitleCell, absolute: false));
                if (xlsb)
                {
                    object? titleValue = GetRangeValues(cells, series.TitleCell)[0];
                    return $"<tx><strRef><f>{formula}</f>{StrCacheXml([titleValue])}</strRef></tx>";
                }
                return $"<tx><strRef><f>{formula}</f></strRef></tx>";
            }
            if (series.Title is not null)
            {
                return $"<tx><v>{EscapeXmlText(series.Title)}</v></tx>";
            }
            return string.Empty;
        }

        private static (string SpPr, string Points, string Marker) SeriesStyleXml(ChartSeries series,
            string chartType, int index, ChartCellStore? cells, bool xlsb)
        {
            if (xlsb)
            {
                string color = series.Color ?? LegacyAccents[index % LegacyAccents.Length];
                bool lineOn = chartType == "scatter" ? series.Line == true : series.Line != false;
                string spPr;
                if (chartType is "line" or "scatter")
                {
                    spPr = lineOn
                        ? "<spPr><a:ln>"
                            + $"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>"
                            + "<a:prstDash val=\"solid\"/></a:ln></spPr>"
                        : "<spPr><a:ln w=\"19050\"><a:noFill/></a:ln></spPr>";
                }
                else
                {
                    spPr = "<spPr>"
                        + $"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>"
                        + "<a:ln><a:prstDash val=\"solid\"/></a:ln></spPr>";
                }
                var points = new StringBuilder();
                if (chartType is "pie" or "doughnut")
                {
                    int valueCount = GetRangeValues(cells, series.Values).Count;
                    for (int point = 0; point < valueCount; point++)
                    {
                        points.Append($"<dPt><idx val=\"{point}\"/><spPr><a:solidFill>")
                            .Append($"<a:srgbClr val=\"{LegacyAccents[point % LegacyAccents.Length]}\"/>")
                            .Append("</a:solidFill><a:ln><a:prstDash val=\"solid\"/></a:ln></spPr></dPt>");
                    }
                }
                string marker = string.Empty;
                if (chartType == "scatter")
                {
                    marker = MarkerXml(series.Marker ?? new ChartMarker(), color);
                }
                else if (chartType == "line")
                {
                    marker = series.Marker is null
                        ? "<marker><symbol val=\"none\"/><spPr><a:ln><a:prstDash val=\"solid\"/></a:ln></spPr></marker>"
                        : MarkerXml(series.Marker, color);
                }
                return (spPr, points.ToString(), marker);
            }

            string? seriesColor = series.Color;
            string lineMarker = string.Empty;
            string seriesSpPr;
            if (chartType is "area" or "bar" or "barh")
            {
                seriesSpPr = seriesColor is null
                    ? "<spPr><a:ln><a:prstDash val=\"solid\"/></a:ln></spPr>"
                    : $"<spPr>{Solid(seriesColor)}<a:ln><a:prstDash val=\"solid\"/></a:ln></spPr>";
            }
            else if (chartType == "line")
            {
                seriesSpPr = LineSpXml(seriesColor, series.Line != false);
                lineMarker = series.Marker is null
                    ? "<marker><symbol val=\"none\"/><spPr><a:ln><a:prstDash val=\"solid\"/></a:ln></spPr></marker>"
                    : MarkerXml(series.Marker, seriesColor);
            }
            else if (chartType == "scatter")
            {
                seriesSpPr = LineSpXml(seriesColor, series.Line == true);
                lineMarker = MarkerXml(series.Marker ?? new ChartMarker(), seriesColor);
            }
            else
            {
                seriesSpPr = "<spPr><a:ln><a:prstDash val=\"solid\"/></a:ln></spPr>";
            }
            return (seriesSpPr, string.Empty, lineMarker);
        }

        private static string LineSpXml(string? color, bool lineOn)
        {
            if (!lineOn)
            {
                return "<spPr><a:ln w=\"19050\"><a:noFill/></a:ln></spPr>";
            }
            if (color is null)
            {
                return "<spPr><a:ln><a:prstDash val=\"solid\"/></a:ln></spPr>";
            }
            return $"<spPr><a:ln w=\"28575\">{Solid(color)}<a:prstDash val=\"solid\"/></a:ln></spPr>";
        }

        private static string MarkerXml(ChartMarker marker, string? color)
        {
            if (marker.Symbol == "none")
            {
                return "<marker><symbol val=\"none\"/></marker>";
            }
            string spPr = string.Empty;
            if (color is not null)
            {
                spPr = $"<spPr>{Solid(color)}<a:ln w=\"9525\">{Solid(color)}</a:ln></spPr>";
            }
            return $"<marker><symbol val=\"{marker.Symbol}\"/><size val=\"{marker.Size}\"/>{spPr}</marker>";
        }

        private static string SeriesExtrasXml(ChartSeries series)
        {
            var builder = new StringBuilder();
            if (series.Trendline is not null)
            {
                builder.Append(TrendlineXml(series.Trendline));
            }
            if (series.ErrorBars is not null)
            {
                builder.Append(ErrorBarsXml(series.ErrorBars));
            }
            return builder.ToString();
        }

        private static string TrendlineXml(Trendline trendline)
        {
            var parts = new StringBuilder("<trendline>");
            if (trendline.Name is not null)
            {
                parts.Append($"<name>{EscapeXmlText(trendline.Name)}</name>");
            }
            if (trendline.Color is not null)
            {
                parts.Append($"<spPr><a:ln w=\"19050\">{Solid(trendline.Color)}<a:prstDash val=\"solid\"/></a:ln></spPr>");
            }
            parts.Append($"<trendlineType val=\"{ChartRules.TrendlineTypes[trendline.Type]}\"/>");
            if (trendline.Order is { } order)
            {
                parts.Append($"<order val=\"{order}\"/>");
            }
            if (trendline.Period is { } period)
            {
                parts.Append($"<period val=\"{period}\"/>");
            }
            if (trendline.Forward is { } forward)
            {
                parts.Append($"<forward val=\"{NumberText(forward)}\"/>");
            }
            if (trendline.Backward is { } backward)
            {
                parts.Append($"<backward val=\"{NumberText(backward)}\"/>");
            }
            parts.Append("<dispRSqr val=\"").Append(trendline.DisplayRSquared ? '1' : '0')
                .Append("\"/><dispEq val=\"").Append(trendline.DisplayEquation ? '1' : '0')
                .Append("\"/></trendline>");
            return parts.ToString();
        }

        private static string ErrorBarsXml(ErrorBars bars)
        {
            var parts = new StringBuilder("<errBars>");
            parts.Append($"<errDir val=\"{bars.Axis}\"/>");
            parts.Append($"<errBarType val=\"{bars.Direction}\"/>");
            parts.Append($"<errValType val=\"{ChartRules.ErrorBarKinds[bars.Kind]}\"/>");
            parts.Append($"<noEndCap val=\"{(bars.EndCap ? 0 : 1)}\"/>");
            if (bars.Value is { } value && bars.Kind != "std_err")
            {
                parts.Append($"<val val=\"{NumberText(value)}\"/>");
            }
            if (bars.Color is not null)
            {
                parts.Append($"<spPr><a:ln w=\"9525\">{Solid(bars.Color)}<a:prstDash val=\"solid\"/></a:ln></spPr>");
            }
            parts.Append("</errBars>");
            return parts.ToString();
        }

        private static string DataLabelsXml(DataLabels labels)
        {
            var parts = new StringBuilder("<dLbls>");
            if (labels.NumberFormat is not null)
            {
                parts.Append($"<numFmt formatCode=\"{DrawingParts.EscapeAttribute(labels.NumberFormat)}\" sourceLinked=\"0\"/>");
            }
            if (labels.Position is not null)
            {
                parts.Append($"<dLblPos val=\"{ChartRules.LabelPositions[labels.Position]}\"/>");
            }
            parts.Append("<showLegendKey val=\"0\"/><showVal val=\"1\"/>");
            parts.Append($"<showCatName val=\"{(labels.ShowCategory ? 1 : 0)}\"/>");
            parts.Append($"<showSerName val=\"{(labels.ShowSeriesName ? 1 : 0)}\"/>");
            parts.Append("<showPercent val=\"0\"/><showBubbleSize val=\"0\"/></dLbls>");
            return parts.ToString();
        }

        private static string AxisTitleXml(string text)
        {
            return "<title><tx><rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr>"
                + $"<a:r><a:t>{EscapeXmlText(text)}</a:t></a:r></a:p></rich></tx>"
                + "<overlay val=\"0\"/></title>";
        }

        private static string AxisXml(string kind, int axId, int crossId, string position, ChartAxis? axis,
            bool defaultGridlines, string crossBetween = "between", bool xlsb = false, string? crosses = null)
        {
            axis ??= new ChartAxis();
            bool gridlines = axis.Gridlines ?? defaultGridlines;
            var scaling = new StringBuilder($"<orientation val=\"{(axis.Reverse ? "maxMin" : "minMax")}\"/>");
            if (kind == "valAx")
            {
                if (axis.Maximum is { } maximum)
                {
                    scaling.Append($"<max val=\"{NumberText(maximum)}\"/>");
                }
                if (axis.Minimum is { } minimum)
                {
                    scaling.Append($"<min val=\"{NumberText(minimum)}\"/>");
                }
            }
            var parts = new StringBuilder($"<{kind}><axId val=\"{axId}\"/><scaling>{scaling}</scaling>");
            if (!axis.Visible)
            {
                parts.Append("<delete val=\"1\"/>");
            }
            else if (xlsb)
            {
                parts.Append("<delete val=\"0\"/>");
            }
            parts.Append($"<axPos val=\"{position}\"/>");
            if (gridlines)
            {
                parts.Append("<majorGridlines/>");
            }
            if (axis.Title is not null)
            {
                parts.Append(AxisTitleXml(axis.Title));
            }
            if (axis.NumberFormat is not null)
            {
                parts.Append($"<numFmt formatCode=\"{DrawingParts.EscapeAttribute(axis.NumberFormat)}\" sourceLinked=\"0\"/>");
            }
            parts.Append($"<majorTickMark val=\"none\"/><minorTickMark val=\"none\"/><tickLblPos val=\"nextTo\"/><crossAx val=\"{crossId}\"/>");
            if (crosses is not null)
            {
                parts.Append($"<crosses val=\"{crosses}\"/>");
            }
            if (kind == "catAx")
            {
                parts.Append("<lblOffset val=\"100\"/>");
            }
            else
            {
                parts.Append($"<crossBetween val=\"{crossBetween}\"/>");
                if (axis.MajorUnit is { } majorUnit)
                {
                    parts.Append($"<majorUnit val=\"{NumberText(majorUnit)}\"/>");
                }
            }
            parts.Append($"</{kind}>");
            return parts.ToString();
        }

        private static string AxesXml(Chart chart, bool xlsb)
        {
            string kind = chart.ChartType;
            bool customised = chart.XAxis is not null || chart.YAxis is not null;
            if (kind is "bar" or "line" && !customised)
            {
                return xlsb ? XlsbChartAxesXml : ChartAxesXml;
            }
            if (kind == "area")
            {
                return AxisXml("catAx", 10, 100, "b", chart.XAxis, false, xlsb: xlsb)
                    + AxisXml("valAx", 100, 10, "l", chart.YAxis, true, "midCat", xlsb);
            }
            if (kind == "scatter")
            {
                return AxisXml("valAx", 10, 100, "b", chart.XAxis, false, "midCat", xlsb)
                    + AxisXml("valAx", 100, 10, "l", chart.YAxis, true, "midCat", xlsb);
            }
            if (kind == "barh")
            {
                return AxisXml("catAx", 10, 100, "l", chart.XAxis, false, xlsb: xlsb)
                    + AxisXml("valAx", 100, 10, "b", chart.YAxis, true, xlsb: xlsb);
            }
            return AxisXml("catAx", 10, 100, "b", chart.XAxis, false, xlsb: xlsb)
                + AxisXml("valAx", 100, 10, "l", chart.YAxis, true, xlsb: xlsb);
        }

        private static string LegendXml(object? legend)
        {
            if (legend is false)
            {
                return string.Empty;
            }
            if (legend is null or true)
            {
                return "<legend><legendPos val=\"r\"/><overlay val=\"0\"/></legend>";
            }
            if (legend is ChartLegend chartLegend)
            {
                string overlay = chartLegend.Overlay ? "<overlay val=\"1\"/>" : "<overlay val=\"0\"/>";
                return $"<legend><legendPos val=\"{ChartRules.LegendPositions[chartLegend.Position]}\"/>{overlay}</legend>";
            }
            return string.Empty;
        }

        private static string ChartTitleXml(Chart chart, bool xlsb)
        {
            string titleText = EscapeXmlText(chart.Title ?? string.Empty);
            if (xlsb)
            {
                string size = chart.TitleSize is null ? "1800" : Hundredths(chart.TitleSize.Value);
                return "<title><tx><rich><a:bodyPr/><a:p>"
                    + $"<a:pPr><a:defRPr sz=\"{size}\" b=\"1\"/></a:pPr>"
                    + $"<a:r><a:rPr lang=\"en-US\" sz=\"{size}\" b=\"1\"/>"
                    + $"<a:t>{titleText}</a:t></a:r>"
                    + "</a:p></rich></tx><overlay val=\"0\"/></title>";
            }
            if (chart.TitleSize is null)
            {
                return "<title><tx><rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr>"
                    + $"<a:r><a:t>{titleText}</a:t></a:r></a:p></rich></tx>"
                    + "<overlay val=\"0\"/></title>";
            }
            string cssSize = Hundredths(chart.TitleSize.Value);
            return "<title><tx><rich><a:bodyPr/><a:p>"
                + $"<a:pPr><a:defRPr sz=\"{cssSize}\"/></a:pPr>"
                + $"<a:r><a:rPr lang=\"en-US\" sz=\"{cssSize}\"/><a:t>{titleText}</a:t></a:r>"
                + "</a:p></rich></tx><overlay val=\"0\"/></title>";
        }

        private static string FinishChart(List<string> parts, Chart chart)
        {
            if (chart.PlotFill is not null)
            {
                parts.Add(ShapePropsXml(chart.PlotFill, null));
            }
            parts.Add("</plotArea>");
            parts.Add(LegendXml(chart.Legend));
            parts.Add("<plotVisOnly val=\"1\"/><dispBlanksAs val=\"gap\"/>");
            parts.Add("</chart>");
            if (chart.Fill is not null || chart.Border is not null)
            {
                parts.Add(ShapePropsXml(chart.Fill, chart.Border));
            }
            if (chart.FontSize is not null || chart.FontColor is not null)
            {
                parts.Add(ChartTextXml(chart.FontSize, chart.FontColor));
            }
            var builder = new StringBuilder();
            builder.Append("<chartSpace ")
                .Append("xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" ")
                .Append("xmlns=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">");
            foreach (string part in parts)
            {
                builder.Append(part);
            }
            builder.Append("</chartSpace>");
            return builder.ToString();
        }

        private static string ShapePropsXml(string? fill, string? border)
        {
            string fillXml = fill is not null ? Solid(fill) : "<a:noFill/>";
            string lineXml = border is not null
                ? $"<a:ln w=\"9525\">{Solid(border)}</a:ln>"
                : "<a:ln><a:noFill/></a:ln>";
            return $"<spPr>{fillXml}{lineXml}</spPr>";
        }

        private static string ChartTextXml(double? size, string? color)
        {
            string sizeAttr = size is { } value ? $" sz=\"{Hundredths(value)}\"" : string.Empty;
            string fillXml = color is not null ? Solid(color) : string.Empty;
            return "<txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>"
                + $"<a:defRPr{sizeAttr}>{fillXml}</a:defRPr></a:pPr>"
                + "<a:endParaRPr lang=\"en-US\"/></a:p></txPr>";
        }

        private static string Solid(string color) => $"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>";

        private static string ChartRef(string sheetName, string reference, bool absolute = true)
        {
            var (owningSheet, cells) = ChartRules.SplitSheetRef(reference);
            var bounds = A1Reference.ParseRangeBounds(cells);
            string start = $"${UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)}${bounds.FirstRow + 1}";
            string end = $"${UpdaterXmlUtils.ColumnToLetters(bounds.LastColumn)}${bounds.LastRow + 1}";
            string rangeRef;
            if (absolute)
            {
                rangeRef = $"{start}:{end}";
            }
            else if (bounds.FirstColumn == bounds.LastColumn && bounds.FirstRow == bounds.LastRow)
            {
                rangeRef = $"{UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)}{bounds.FirstRow + 1}";
            }
            else
            {
                rangeRef = $"{UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)}{bounds.FirstRow + 1}:"
                    + $"{UpdaterXmlUtils.ColumnToLetters(bounds.LastColumn)}{bounds.LastRow + 1}";
            }
            return $"{PrintSettingsWriter.QuoteSheetName(owningSheet ?? sheetName)}!{rangeRef}";
        }

        private static string RefXml(string tag, string sheetName, string reference, string cache = "")
        {
            string formula = EscapeXmlText(ChartRef(sheetName, reference));
            return $"<{tag}><numRef><f>{formula}</f>{cache}</numRef></{tag}>";
        }

        private static string CachedRefXml(string tag, string sheetName, string reference, ChartCellStore? cells)
        {
            string formula = EscapeXmlText(ChartRef(sheetName, reference));
            IReadOnlyList<object?> values = GetRangeValues(cells, reference);
            if (IsNumericRange(values))
            {
                return $"<{tag}><numRef><f>{formula}</f>{NumCacheXml(values)}</numRef></{tag}>";
            }
            return $"<{tag}><strRef><f>{formula}</f>{StrCacheXml(values)}</strRef></{tag}>";
        }

        private static IReadOnlyList<object?> GetRangeValues(ChartCellStore? cells, string reference)
        {
            if (cells is null)
            {
                throw new InvalidOperationException("chart caches need the sheet cells");
            }
            return cells.RangeValues(reference);
        }

        private static object? CachedValue(object? raw)
        {
            while (true)
            {
                if (raw is null or DBNull)
                {
                    return null;
                }
                if (raw is StyledCell styled)
                {
                    raw = styled.Value;
                    continue;
                }
                if (raw is FormattedCell formatted)
                {
                    raw = formatted.Value;
                    continue;
                }
                break;
            }
            if (raw is Formula formula)
            {
                return formula.Value;
            }
            if (raw is Hyperlink hyperlink)
            {
                return hyperlink.Text;
            }
            if (raw is CellRichText richText)
            {
                return richText.ToString();
            }
            return raw;
        }

        private static string ChartText(object? raw)
        {
            object? value = CachedValue(raw);
            if (value is null)
            {
                return string.Empty;
            }
            if (value is bool boolean)
            {
                return boolean ? "TRUE" : "FALSE";
            }
            if (value is double doubleValue)
            {
                return PythonFloatText(doubleValue);
            }
            if (value is float floatValue)
            {
                return PythonFloatText(floatValue);
            }
            if (value is DateTime dateTime)
            {
                return PythonDateTimeText(dateTime);
            }
            if (value is DateTimeOffset dateTimeOffset)
            {
                return PythonDateTimeText(dateTimeOffset.DateTime);
            }
            return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        private static string PythonDateTimeText(DateTime value)
        {
            string text = value.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            long subSecondTicks = value.Ticks % TimeSpan.TicksPerSecond;
            if (subSecondTicks != 0)
            {
                int microseconds = (int)(subSecondTicks / 10);
                text += "." + microseconds.ToString("D6", CultureInfo.InvariantCulture);
            }
            return text;
        }

        /// <summary>Formats a double the way Python's <c>str(float)</c> does.</summary>
        private static string PythonFloatText(double value)
        {
            if (double.IsNaN(value))
            {
                return "nan";
            }
            if (double.IsPositiveInfinity(value))
            {
                return "inf";
            }
            if (double.IsNegativeInfinity(value))
            {
                return "-inf";
            }
            if (value == 0)
            {
                return double.IsNegative(value) ? "-0.0" : "0.0";
            }
            bool negative = value < 0;
            string text = Math.Abs(value).ToString(CultureInfo.InvariantCulture);
            int exponentIndex = text.IndexOfAny(['E', 'e']);
            if (exponentIndex >= 0)
            {
                string mantissa = text[..exponentIndex];
                int exponent = int.Parse(text[(exponentIndex + 1)..], NumberStyles.Integer, CultureInfo.InvariantCulture);
                // Python uses fixed-point notation for decimal exponents -4..15.
                if (exponent >= -4 && exponent < 16)
                {
                    string digits = mantissa.Replace(".", string.Empty, StringComparison.Ordinal);
                    int shifted = exponent - (digits.Length - 1);
                    string fixedText;
                    if (shifted >= 0)
                    {
                        fixedText = digits + new string('0', shifted) + ".0";
                    }
                    else
                    {
                        int point = digits.Length + shifted;
                        if (point > 0)
                        {
                            fixedText = digits[..point] + "." + digits[point..];
                        }
                        else
                        {
                            fixedText = "0." + new string('0', -point) + digits;
                        }
                    }
                    return (negative ? "-" : string.Empty) + fixedText;
                }
                string sign = exponent < 0 ? "-" : "+";
                string exponentDigits = Math.Abs(exponent).ToString(CultureInfo.InvariantCulture);
                if (exponentDigits.Length < 2)
                {
                    exponentDigits = exponentDigits.PadLeft(2, '0');
                }
                return (negative ? "-" : string.Empty) + mantissa + "e" + sign + exponentDigits;
            }
            if (!text.Contains('.', StringComparison.Ordinal))
            {
                text += ".0";
            }
            return (negative ? "-" : string.Empty) + text;
        }

        private static string StrCacheXml(IReadOnlyList<object?> values)
        {
            var builder = new StringBuilder("<strCache><ptCount val=\"");
            builder.Append(values.Count).Append("\"/>");
            for (int i = 0; i < values.Count; i++)
            {
                builder.Append($"<pt idx=\"{i}\"><v>{EscapeXmlText(ChartText(values[i]))}</v></pt>");
            }
            builder.Append("</strCache>");
            return builder.ToString();
        }

        private static string NumCacheXml(IReadOnlyList<object?> values)
        {
            var points = new StringBuilder();
            for (int i = 0; i < values.Count; i++)
            {
                object? value = CachedValue(values[i]);
                if (value is null)
                {
                    continue;
                }
                string text;
                if (value is string stringValue)
                {
                    text = double.TryParse(stringValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)
                        ? FormatDoubleNumber(parsed)
                        : "0";
                }
                else
                {
                    text = NumberTextValue(value);
                }
                points.Append($"<pt idx=\"{i}\"><v>{EscapeXmlText(text)}</v></pt>");
            }
            return "<numCache><formatCode>General</formatCode>"
                + $"<ptCount val=\"{values.Count}\"/>{points}</numCache>";
        }

        private static bool IsNumericRange(IReadOnlyList<object?> values)
        {
            bool seen = false;
            foreach (object? raw in values)
            {
                object? value = CachedValue(raw);
                if (value is null)
                {
                    continue;
                }
                if (value is string or bool)
                {
                    return false;
                }
                seen = true;
            }
            return seen;
        }

        private static string NumberText(double value) => FormatDoubleNumber(value);

        private static string FormatDoubleNumber(double value)
        {
            if (double.IsFinite(value) && value == Math.Truncate(value))
            {
                if (value == 0)
                {
                    return "0";
                }
                return new BigInteger(value).ToString(CultureInfo.InvariantCulture);
            }
            return PythonFloatText(value);
        }

        private static string NumberTextValue(object? value)
        {
            switch (value)
            {
                case null:
                    return string.Empty;
                case bool boolean:
                    return boolean ? "1" : "0";
                case decimal decimalValue:
                    return FormatDoubleNumber((double)decimalValue);
                case DateTime dateTime:
                    return FormatDoubleNumber(dateTime.ToOADate());
                case DateTimeOffset dateTimeOffset:
                    return FormatDoubleNumber(dateTimeOffset.DateTime.ToOADate());
                case double doubleValue:
                    return FormatDoubleNumber(doubleValue);
                case float floatValue:
                    return FormatDoubleNumber(floatValue);
                case sbyte or byte or short or ushort or int or uint or long or ulong:
                    return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
                default:
                    return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
            }
        }

        private static long RoundToLong(double value) => (long)Math.Round(value, MidpointRounding.ToEven);

        private static string Hundredths(double points) =>
            RoundToLong(points * 100).ToString(CultureInfo.InvariantCulture);

        /// <summary>XML text escaping matching Python's <c>saxutils.escape</c>.</summary>
        private static string EscapeXmlText(string value) => value
            .Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal);
    }
}
