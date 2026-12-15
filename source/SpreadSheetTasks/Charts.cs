using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks
{
    /// <summary>Marker shape and size for line and scatter chart series.</summary>
    public sealed class ChartMarker
    {
        private static readonly HashSet<string> Symbols = new(StringComparer.Ordinal)
        {
            "circle", "square", "diamond", "triangle", "x", "star", "dot", "dash", "plus", "none",
        };

        public ChartMarker(string symbol = "circle", int size = 7)
        {
            if (symbol is null || !Symbols.Contains(symbol))
            {
                throw new ArgumentException(
                    $"invalid marker symbol '{(symbol ?? "null")}'; expected one of {string.Join(", ", Symbols.OrderBy(s => s, StringComparer.Ordinal))}",
                    nameof(symbol));
            }
            if (size < 2 || size > 72)
            {
                throw new ArgumentException("marker size must be between 2 and 72", nameof(size));
            }
            Symbol = symbol;
            Size = size;
        }

        public string Symbol { get; }
        public int Size { get; }
    }

    /// <summary>Settings for one chart axis. Gridlines default on for the value axis and off for the category/X axis.</summary>
    public sealed class ChartAxis
    {
        public ChartAxis(
            string? title = null,
            double? minimum = null,
            double? maximum = null,
            double? majorUnit = null,
            string? numberFormat = null,
            bool? gridlines = null,
            bool reverse = false,
            bool visible = true)
        {
            if (title is not null)
            {
                XmlTextRules.CheckXmlText(title, "axis title", nameof(title));
            }
            ChartRules.CheckFinite(minimum, "axis minimum", nameof(minimum));
            ChartRules.CheckFinite(maximum, "axis maximum", nameof(maximum));
            if (minimum is { } min && maximum is { } max && min >= max)
            {
                throw new ArgumentException("axis minimum must be less than axis maximum", nameof(minimum));
            }
            ChartRules.CheckFinite(majorUnit, "axis major_unit", nameof(majorUnit));
            if (majorUnit is { } unit && unit <= 0)
            {
                throw new ArgumentException("axis major_unit must be positive", nameof(majorUnit));
            }
            if (numberFormat is not null && numberFormat.Length == 0)
            {
                throw new ArgumentException("axis number_format must be a non-empty string or None", nameof(numberFormat));
            }
            Title = title;
            Minimum = minimum;
            Maximum = maximum;
            MajorUnit = majorUnit;
            NumberFormat = numberFormat;
            Gridlines = gridlines;
            Reverse = reverse;
            Visible = visible;
        }

        public string? Title { get; }
        public double? Minimum { get; }
        public double? Maximum { get; }
        public double? MajorUnit { get; }
        public string? NumberFormat { get; }
        public bool? Gridlines { get; }
        public bool Reverse { get; }
        public bool Visible { get; }
    }

    /// <summary>Legend placement and whether it may cover the plot area.</summary>
    public sealed class ChartLegend
    {
        internal static readonly HashSet<string> Positions = new(StringComparer.Ordinal)
        {
            "right", "left", "top", "bottom", "top_right",
        };

        public ChartLegend(string position = "right", bool overlay = false)
        {
            if (position is null || !Positions.Contains(position))
            {
                throw new ArgumentException(
                    $"invalid legend position '{(position ?? "null")}'; expected one of {string.Join(", ", Positions.OrderBy(s => s, StringComparer.Ordinal))}",
                    nameof(position));
            }
            Position = position;
            Overlay = overlay;
        }

        public string Position { get; }
        public bool Overlay { get; }
    }

    /// <summary>Value labels drawn on the points or bars of a chart.</summary>
    public sealed class DataLabels
    {
        public DataLabels(string? numberFormat = null, string? position = null, bool showCategory = false,
            bool showSeriesName = false)
        {
            if (numberFormat is not null && numberFormat.Length == 0)
            {
                throw new ArgumentException("data label number_format must be a non-empty string or None", nameof(numberFormat));
            }
            if (position is not null && !ChartRules.LabelPositions.ContainsKey(position))
            {
                throw new ArgumentException(
                    $"invalid data label position '{position}'; expected one of {string.Join(", ", ChartRules.LabelPositions.Keys.OrderBy(s => s, StringComparer.Ordinal))}",
                    nameof(position));
            }
            NumberFormat = numberFormat;
            Position = position;
            ShowCategory = showCategory;
            ShowSeriesName = showSeriesName;
        }

        public string? NumberFormat { get; }
        public string? Position { get; }
        public bool ShowCategory { get; }
        public bool ShowSeriesName { get; }
    }

    /// <summary>A trendline fitted to a chart series.</summary>
    public sealed class Trendline
    {
        public Trendline(
            string type = "linear",
            int? order = null,
            int? period = null,
            double? forward = null,
            double? backward = null,
            bool displayEquation = false,
            bool displayRSquared = false,
            string? name = null,
            string? color = null)
        {
            if (type is null || !ChartRules.TrendlineTypes.ContainsKey(type))
            {
                throw new ArgumentException(
                    $"invalid trendline type '{(type ?? "null")}'; expected one of {string.Join(", ", ChartRules.TrendlineTypes.Keys.OrderBy(s => s, StringComparer.Ordinal))}",
                    nameof(type));
            }
            if (order is not null)
            {
                if (type != "polynomial")
                {
                    throw new ArgumentException("trendline order is only valid for a polynomial trendline", nameof(order));
                }
                if (order < 2 || order > 6)
                {
                    throw new ArgumentException("trendline order must be an int between 2 and 6", nameof(order));
                }
            }
            else if (type == "polynomial")
            {
                order = 2;
            }
            if (period is not null)
            {
                if (type != "moving_average")
                {
                    throw new ArgumentException("trendline period is only valid for a moving average", nameof(period));
                }
                if (period < 2)
                {
                    throw new ArgumentException("trendline period must be an int of at least 2", nameof(period));
                }
            }
            else if (type == "moving_average")
            {
                period = 2;
            }
            ChartRules.CheckFinite(forward, "trendline forward", nameof(forward));
            ChartRules.CheckFinite(backward, "trendline backward", nameof(backward));
            if (forward is < 0)
            {
                throw new ArgumentException("trendline forward must be at least 0", nameof(forward));
            }
            if (backward is < 0)
            {
                throw new ArgumentException("trendline backward must be at least 0", nameof(backward));
            }
            if (name is not null)
            {
                XmlTextRules.CheckXmlText(name, "trendline name", nameof(name));
            }
            Type = type;
            Order = order;
            Period = period;
            Forward = forward;
            Backward = backward;
            DisplayEquation = displayEquation;
            DisplayRSquared = displayRSquared;
            Name = name;
            Color = ChartRules.NormalizeRgbOption(color, "trendline color", nameof(color));
        }

        public string Type { get; }
        public int? Order { get; }
        public int? Period { get; }
        public double? Forward { get; }
        public double? Backward { get; }
        public bool DisplayEquation { get; }
        public bool DisplayRSquared { get; }
        public string? Name { get; }
        public string? Color { get; }
    }

    /// <summary>Error bars on a chart series.</summary>
    public sealed class ErrorBars
    {
        public ErrorBars(
            string kind = "fixed",
            double? value = null,
            string direction = "both",
            string axis = "y",
            bool endCap = true,
            string? color = null)
        {
            if (kind is null || !ChartRules.ErrorBarKinds.ContainsKey(kind))
            {
                throw new ArgumentException(
                    $"invalid error bar kind '{(kind ?? "null")}'; expected one of {string.Join(", ", ChartRules.ErrorBarKinds.Keys.OrderBy(s => s, StringComparer.Ordinal))}",
                    nameof(kind));
            }
            if (kind == "std_err")
            {
                if (value is not null)
                {
                    throw new ArgumentException("standard error bars take no value", nameof(value));
                }
            }
            else
            {
                if (value is null && kind == "std_dev")
                {
                    value = 1.0;
                }
                else if (value is null)
                {
                    throw new ArgumentException($"{kind} error bars need a value", nameof(value));
                }
                ChartRules.CheckFinite(value, "error bar value", nameof(value));
                if (value < 0)
                {
                    throw new ArgumentException("error bar value must be at least 0", nameof(value));
                }
            }
            if (direction is not ("both" or "plus" or "minus"))
            {
                throw new ArgumentException("invalid error bar direction; expected both, plus or minus", nameof(direction));
            }
            if (axis is not ("x" or "y"))
            {
                throw new ArgumentException("error bar axis must be 'x' or 'y'", nameof(axis));
            }
            Kind = kind;
            Value = value;
            Direction = direction;
            Axis = axis;
            EndCap = endCap;
            Color = ChartRules.NormalizeRgbOption(color, "error bar color", nameof(color));
        }

        public string Kind { get; }
        public double? Value { get; }
        public string Direction { get; }
        public string Axis { get; }
        public bool EndCap { get; }
        public string? Color { get; }
    }

    /// <summary>One data series of a chart.</summary>
    public sealed class ChartSeries
    {
        public ChartSeries(
            string values,
            string? title = null,
            string? titleCell = null,
            string? categories = null,
            string? xValues = null,
            string? color = null,
            ChartMarker? marker = null,
            bool? line = null,
            string? chartType = null,
            bool secondaryAxis = false,
            Trendline? trendline = null,
            ErrorBars? errorBars = null)
        {
            if (values is null)
            {
                throw new ArgumentNullException(nameof(values));
            }
            ChartRules.ValidateRange(values, "series values", nameof(values));
            if (title is not null)
            {
                XmlTextRules.CheckXmlText(title, "series title", nameof(title));
            }
            if (titleCell is not null)
            {
                var bounds = ChartRules.ValidateRange(titleCell, "series title_cell", nameof(titleCell));
                if (bounds.FirstColumn != bounds.LastColumn || bounds.FirstRow != bounds.LastRow)
                {
                    throw new ArgumentException($"series title_cell must be a single cell, got '{titleCell}'", nameof(titleCell));
                }
            }
            if (title is not null && titleCell is not null)
            {
                throw new ArgumentException("series title and title_cell are mutually exclusive");
            }
            if (categories is not null)
            {
                ChartRules.ValidateRange(categories, "series categories", nameof(categories));
            }
            if (xValues is not null)
            {
                ChartRules.ValidateRange(xValues, "series x_values", nameof(xValues));
            }
            if (chartType is not null && !ChartRules.CombinableTypes.Contains(chartType))
            {
                throw new ArgumentException(
                    $"a series can be drawn as {string.Join(", ", ChartRules.CombinableTypes.OrderBy(s => s, StringComparer.Ordinal))}, not '{chartType}'",
                    nameof(chartType));
            }

            Values = values;
            Title = title;
            TitleCell = titleCell;
            Categories = categories;
            XValues = xValues;
            Color = ChartRules.NormalizeRgbOption(color, "series color", nameof(color));
            Marker = marker;
            Line = line;
            ChartType = chartType;
            SecondaryAxis = secondaryAxis;
            Trendline = trendline;
            ErrorBars = errorBars;
        }

        public string Values { get; }
        public string? Title { get; }
        public string? TitleCell { get; }
        public string? Categories { get; }
        public string? XValues { get; }
        public string? Color { get; }
        public ChartMarker? Marker { get; }
        public bool? Line { get; }
        public string? ChartType { get; }
        public bool SecondaryAxis { get; }
        public Trendline? Trendline { get; }
        public ErrorBars? ErrorBars { get; }
    }

    /// <summary>A chart anchored to a cell of the sheet it is written to.</summary>
    public sealed class Chart
    {
        public Chart(
            string chartType,
            IEnumerable<ChartSeries> series,
            string? title = null,
            string anchor = "E2",
            double width = 15.0,
            double height = 7.5,
            int? style = null,
            ChartAxis? xAxis = null,
            ChartAxis? yAxis = null,
            ChartAxis? y2Axis = null,
            object? legend = null,
            DataLabels? dataLabels = null,
            bool showDataLabels = false,
            double? titleSize = null,
            string? grouping = null,
            int? gapWidth = null,
            int? holeSize = null,
            string? fill = null,
            string? border = null,
            string? plotFill = null,
            double? fontSize = null,
            string? fontColor = null)
        {
            if (chartType is null || !ChartRules.AllChartTypes.Contains(chartType))
            {
                throw new ArgumentException(
                    $"invalid chart type '{(chartType ?? "null")}'; expected one of {string.Join(", ", ChartRules.AllChartTypes.OrderBy(s => s, StringComparer.Ordinal))}",
                    nameof(chartType));
            }
            if (!ChartRules.SupportedChartTypes.Contains(chartType))
            {
                throw new ArgumentException(
                    $"chart type '{chartType}' is not supported yet; use one of {string.Join(", ", ChartRules.SupportedChartTypes.OrderBy(s => s, StringComparer.Ordinal))}",
                    nameof(chartType));
            }
            if (series is null)
            {
                throw new ArgumentNullException(nameof(series));
            }
            ChartSeries[] seriesArray = series.ToArray();
            if (seriesArray.Length == 0)
            {
                throw new ArgumentException("a chart needs at least one series", nameof(series));
            }
            if (seriesArray.Any(item => item is null))
            {
                throw new ArgumentException("chart series must be ChartSeries instances", nameof(series));
            }
            if (title is not null)
            {
                XmlTextRules.CheckXmlText(title, "chart title", nameof(title));
            }
            if (anchor is null)
            {
                throw new ArgumentNullException(nameof(anchor));
            }
            var anchorBounds = ChartRules.ValidateRange(anchor, "chart anchor", nameof(anchor));
            if (anchorBounds.FirstColumn != anchorBounds.LastColumn || anchorBounds.FirstRow != anchorBounds.LastRow)
            {
                throw new ArgumentException($"chart anchor must be a single cell, got '{anchor}'", nameof(anchor));
            }
            if (!double.IsFinite(width) || width <= 0)
            {
                throw new ArgumentException("chart width must be positive", nameof(width));
            }
            if (!double.IsFinite(height) || height <= 0)
            {
                throw new ArgumentException("chart height must be positive", nameof(height));
            }
            if (style is { } styleValue && (styleValue < 1 || styleValue > 48))
            {
                throw new ArgumentException("chart style must be between 1 and 48", nameof(style));
            }
            if (legend is not null && legend is not bool && legend is not ChartLegend)
            {
                throw new ArgumentException("legend must be a ChartLegend, true, false or null", nameof(legend));
            }
            ChartRules.CheckFinite(titleSize, "chart title_size", nameof(titleSize));
            if (titleSize is { } titleSizeValue && (titleSizeValue < 1 || titleSizeValue > 400))
            {
                throw new ArgumentException("chart title_size must be between 1 and 400", nameof(titleSize));
            }
            if (grouping is not null)
            {
                if (!ChartRules.Groupings.ContainsKey(grouping))
                {
                    throw new ArgumentException(
                        $"invalid chart grouping '{grouping}'; expected None, 'stacked', 'percent_stacked'",
                        nameof(grouping));
                }
                if (chartType is not ("area" or "bar" or "barh" or "line"))
                {
                    throw new ArgumentException(
                        $"grouping is only valid for area, bar, barh and line charts, not '{chartType}'",
                        nameof(grouping));
                }
            }

            ChartType = chartType;
            Series = seriesArray;
            Title = title;
            Anchor = anchor;
            Width = width;
            Height = height;
            Style = style;
            XAxis = xAxis;
            YAxis = yAxis;
            Y2Axis = y2Axis;
            Legend = legend;
            DataLabels = dataLabels;
            ShowDataLabels = showDataLabels;
            TitleSize = titleSize;
            Grouping = grouping;
            GapWidth = gapWidth;
            HoleSize = holeSize;

            CheckSeriesForType(seriesArray);
            CheckAxes();
            CheckLabels();

            if (gapWidth is { } gap)
            {
                if (gap < 0 || gap > 500)
                {
                    throw new ArgumentException("chart gap_width must be an int from 0 to 500", nameof(gapWidth));
                }
                if (!SeriesTypes.Any(kind => kind is "bar" or "barh"))
                {
                    throw new ArgumentException("gap_width is only valid for bar and horizontal bar charts", nameof(gapWidth));
                }
            }
            if (holeSize is { } hole)
            {
                if (hole < 10 || hole > 90)
                {
                    throw new ArgumentException("chart hole_size must be an int from 10 to 90", nameof(holeSize));
                }
                if (chartType != "doughnut")
                {
                    throw new ArgumentException("hole_size is only valid for doughnut charts", nameof(holeSize));
                }
            }
            Fill = ChartRules.NormalizeRgbOption(fill, "chart fill", nameof(fill));
            Border = ChartRules.NormalizeRgbOption(border, "chart border", nameof(border));
            PlotFill = ChartRules.NormalizeRgbOption(plotFill, "chart plot_fill", nameof(plotFill));
            FontColor = ChartRules.NormalizeRgbOption(fontColor, "chart font_color", nameof(fontColor));
            ChartRules.CheckFinite(fontSize, "chart font_size", nameof(fontSize));
            if (fontSize is { } fontValue && (fontValue < 1 || fontValue > 400))
            {
                throw new ArgumentException("chart font_size must be between 1 and 400", nameof(fontSize));
            }
            FontSize = fontSize;
        }

        public string ChartType { get; }
        public IReadOnlyList<ChartSeries> Series { get; }
        public string? Title { get; }
        public string Anchor { get; }
        public double Width { get; }
        public double Height { get; }
        public int? Style { get; }
        public ChartAxis? XAxis { get; }
        public ChartAxis? YAxis { get; }
        public ChartAxis? Y2Axis { get; }
        public object? Legend { get; }
        public DataLabels? DataLabels { get; }
        public bool ShowDataLabels { get; }
        public double? TitleSize { get; }
        public string? Grouping { get; }
        public int? GapWidth { get; }
        public int? HoleSize { get; }
        public string? Fill { get; }
        public string? Border { get; }
        public string? PlotFill { get; }
        public double? FontSize { get; }
        public string? FontColor { get; }

        /// <summary>The distinct types the series are drawn as, in series order.</summary>
        public IReadOnlyList<string> SeriesTypes => Series
            .Select(item => item.ChartType ?? ChartType)
            .Distinct(StringComparer.Ordinal)
            .ToArray();

        /// <summary>True when the chart shows data labels.</summary>
        public bool LabelsEnabled => ShowDataLabels || DataLabels is not null;

        /// <summary>True when the chart uses anything beyond the original bar/line/pie model.</summary>
        public bool UsesExtendedFeatures
        {
            get
            {
                if (ChartType is "area" or "barh" or "doughnut" or "scatter")
                {
                    return true;
                }
                if (Grouping is not null || GapWidth is not null || HoleSize is not null || Fill is not null
                    || Border is not null || PlotFill is not null || FontSize is not null || FontColor is not null
                    || XAxis is not null || YAxis is not null || Legend is not null || LabelsEnabled
                    || TitleSize is not null || Y2Axis is not null)
                {
                    return true;
                }
                return Series.Any(item => item.XValues is not null || item.Color is not null || item.Marker is not null
                    || item.Line is not null || item.ChartType is not null || item.SecondaryAxis
                    || item.Trendline is not null || item.ErrorBars is not null);
            }
        }

        private void CheckSeriesForType(ChartSeries[] series)
        {
            foreach (ChartSeries item in series)
            {
                string kind = item.ChartType ?? ChartType;
                if (item.ChartType is not null && ChartType is not ("area" or "bar" or "line"))
                {
                    throw new ArgumentException(
                        $"series chart_type needs a bar, line or area chart, not '{ChartType}'");
                }
                if (item.SecondaryAxis && kind is not ("area" or "bar" or "line"))
                {
                    throw new ArgumentException(
                        $"a secondary axis is only valid for bar, line and area series, not '{kind}'");
                }
                if (item.Trendline is not null && (kind is "pie" or "doughnut" or "radar"))
                {
                    throw new ArgumentException($"trendlines are not valid for '{kind}' charts");
                }
                if (item.ErrorBars is not null)
                {
                    if (kind is "pie" or "doughnut" or "radar")
                    {
                        throw new ArgumentException($"error bars are not valid for '{kind}' charts");
                    }
                    if (item.ErrorBars.Axis == "x" && kind != "scatter")
                    {
                        throw new ArgumentException("x error bars are only valid for scatter series");
                    }
                }
                if (kind == "scatter")
                {
                    if (item.Categories is not null)
                    {
                        throw new ArgumentException("scatter series take x_values, not categories");
                    }
                }
                else if (item.XValues is not null)
                {
                    throw new ArgumentException($"x_values are only valid for scatter charts, not '{kind}'");
                }
                if (kind is "area" or "bar" or "barh" or "doughnut" or "pie")
                {
                    if (item.Marker is not null)
                    {
                        throw new ArgumentException($"marker is only valid for line and scatter charts, not '{kind}'");
                    }
                    if (item.Line is not null)
                    {
                        throw new ArgumentException($"line is only valid for line and scatter charts, not '{kind}'");
                    }
                }
                if ((kind is "doughnut" or "pie") && item.Color is not null)
                {
                    throw new ArgumentException($"{kind} charts colour slices from the theme; series color is not supported");
                }
                if (kind == "line" && item.Line is false && item.Marker is null)
                {
                    throw new ArgumentException("a line series with line=False needs a marker");
                }
            }
        }

        private void CheckAxes()
        {
            if (Y2Axis is not null && !Series.Any(item => item.SecondaryAxis))
            {
                throw new ArgumentException("y2_axis needs a series with secondary_axis=True", nameof(Y2Axis));
            }
            if ((ChartType is "pie" or "doughnut") && (XAxis is not null || YAxis is not null))
            {
                throw new ArgumentException($"{ChartType} charts have no axes; x_axis and y_axis are not valid");
            }
        }

        private void CheckLabels()
        {
            if (DataLabels?.Position is { } position)
            {
                foreach (string kind in SeriesTypes)
                {
                    if (!ChartRules.LabelPositionsByType[kind].Contains(position))
                    {
                        throw new ArgumentException(
                            $"data label position '{position}' is not valid for '{kind}' charts");
                    }
                }
            }
        }

    }

    internal static class ChartRules
    {
        internal static readonly HashSet<string> AllChartTypes = new(StringComparer.Ordinal)
        {
            "area", "area3d", "bar", "bar3d", "barh", "bubble", "doughnut", "line", "line3d",
            "pie", "pie3d", "projected_pie", "radar", "scatter", "stock", "surface", "surface3d",
        };

        internal static readonly HashSet<string> SupportedChartTypes = new(StringComparer.Ordinal)
        {
            "area", "bar", "barh", "doughnut", "line", "pie", "radar", "scatter",
        };

        internal static readonly Dictionary<string, string> Groupings = new(StringComparer.Ordinal)
        {
            ["stacked"] = "stacked",
            ["percent_stacked"] = "percentStacked",
        };

        internal static readonly HashSet<string> CombinableTypes = new(StringComparer.Ordinal)
        {
            "area", "bar", "line",
        };

        internal static readonly Dictionary<string, string> TrendlineTypes = new(StringComparer.Ordinal)
        {
            ["linear"] = "linear",
            ["exponential"] = "exp",
            ["logarithmic"] = "log",
            ["polynomial"] = "poly",
            ["power"] = "power",
            ["moving_average"] = "movingAvg",
        };

        internal static readonly Dictionary<string, string> ErrorBarKinds = new(StringComparer.Ordinal)
        {
            ["fixed"] = "fixedVal",
            ["percentage"] = "percentage",
            ["std_dev"] = "stdDev",
            ["std_err"] = "stdErr",
        };

        internal static readonly Dictionary<string, string> LabelPositions = new(StringComparer.Ordinal)
        {
            ["center"] = "ctr",
            ["inside_end"] = "inEnd",
            ["inside_base"] = "inBase",
            ["outside_end"] = "outEnd",
            ["above"] = "t",
            ["below"] = "b",
            ["left"] = "l",
            ["right"] = "r",
            ["best_fit"] = "bestFit",
        };

        internal static readonly Dictionary<string, HashSet<string>> LabelPositionsByType = new(StringComparer.Ordinal)
        {
            ["bar"] = new(StringComparer.Ordinal) { "center", "inside_end", "inside_base", "outside_end" },
            ["barh"] = new(StringComparer.Ordinal) { "center", "inside_end", "inside_base", "outside_end" },
            ["line"] = new(StringComparer.Ordinal) { "center", "above", "below", "left", "right" },
            ["scatter"] = new(StringComparer.Ordinal) { "center", "above", "below", "left", "right" },
            ["pie"] = new(StringComparer.Ordinal) { "center", "inside_end", "outside_end", "best_fit" },
            ["area"] = new(StringComparer.Ordinal),
            ["doughnut"] = new(StringComparer.Ordinal),
            ["radar"] = new(StringComparer.Ordinal),
        };

        internal static readonly Dictionary<string, string> LegendPositions = new(StringComparer.Ordinal)
        {
            ["right"] = "r",
            ["left"] = "l",
            ["top"] = "t",
            ["bottom"] = "b",
            ["top_right"] = "tr",
        };

        private static readonly Regex RgbPattern = new("^[0-9A-Fa-f]{6}$", RegexOptions.CultureInvariant);
        private const string InvalidSheetNameChars = "[]:*?/\\";

        internal static void CheckFinite(double? value, string kind, string? paramName)
        {
            if (value is { } number && !double.IsFinite(number))
            {
                throw new ArgumentException($"{kind} must be a number or None", paramName);
            }
        }

        internal static string? NormalizeRgbOption(string? value, string kind, string? paramName)
        {
            if (value is null)
            {
                return null;
            }
            string digits = value.StartsWith('#') ? value[1..] : value;
            if (!RgbPattern.IsMatch(digits))
            {
                throw new ArgumentException($"invalid {kind} '{value}'; expected '#RRGGBB'", paramName);
            }
            return digits.ToUpperInvariant();
        }

        internal static (int FirstRow, int FirstColumn, int LastRow, int LastColumn) ValidateRange(
            string reference, string kind, string? paramName = null)
        {
            if (reference is null)
            {
                throw new ArgumentNullException(paramName ?? nameof(reference));
            }
            string cells;
            if (reference.Contains('!'))
            {
                int bang = reference.LastIndexOf('!');
                string sheet = reference[..bang];
                cells = reference[(bang + 1)..];
                if (sheet.Length >= 2 && sheet.StartsWith('\'') && sheet.EndsWith('\''))
                {
                    sheet = sheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
                }
                if (sheet.Length == 0)
                {
                    throw new ArgumentException($"{kind} must name a sheet before '!' in '{reference}'", paramName);
                }
                if (sheet.Length > 31 || sheet.IndexOfAny(InvalidSheetNameChars.ToCharArray()) >= 0
                    || sheet.StartsWith('\'') || sheet.EndsWith('\''))
                {
                    throw new ArgumentException($"{kind} names an invalid sheet '{sheet}'", paramName);
                }
            }
            else
            {
                cells = reference;
            }
            if (cells.Length == 0)
            {
                throw new ArgumentException($"{kind} must be an A1 range, got '{reference}'", paramName);
            }
            try
            {
                return A1Reference.ParseRangeBounds(cells);
            }
            catch (ArgumentException)
            {
                throw new ArgumentException($"{kind} has an invalid A1 range '{reference}'", paramName);
            }
        }

        internal static (string? Sheet, string Cells) SplitSheetRef(string reference)
        {
            int bang = reference.LastIndexOf('!');
            if (bang < 0)
            {
                return (null, reference);
            }
            string sheet = reference[..bang];
            if (sheet.Length >= 2 && sheet.StartsWith('\'') && sheet.EndsWith('\''))
            {
                sheet = sheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
            }
            return (sheet, reference[(bang + 1)..]);
        }

        internal static string FormatNumber(double value) => value.ToString(CultureInfo.InvariantCulture);
    }
}
