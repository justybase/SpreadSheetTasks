using System;
using System.Collections.Generic;

namespace SpreadSheetTasks
{
    /// <summary>
    /// A reusable Excel cell style: solid fill color, font color, bold/italic/underline,
    /// number format, horizontal/vertical alignment, wrapping, plus structured components
    /// (<see cref="Font"/>, <see cref="PatternFill"/>, <see cref="GradientFill"/>,
    /// <see cref="Border"/>, <see cref="Alignment"/>, <see cref="Protection"/>).
    /// <para>
    /// Every property is optional. <c>null</c> means "leave this property unchanged",
    /// which makes styles composable: a range style only overrides the properties it sets,
    /// both over a header style and over another overlapping range style. Structured
    /// components override the corresponding flat shorthand per property.
    /// </para>
    /// </summary>
    /// <remarks>
    /// Colors are six-digit RGB hex strings with or without the leading <c>#</c>,
    /// for example <c>"FFF2CC"</c> or <c>"#FFF2CC"</c>. Both <see cref="XlsxWriter"/> and
    /// <see cref="XlsbWriter"/> support the flat properties and the structured
    /// components; XLSB refuses a few features it cannot encode (relative indent,
    /// vertical/horizontal inside borders, outline=false, quote-prefix/pivot-button
    /// flags) with <see cref="UnsupportedFeatureException"/>.
    /// </remarks>
    public sealed record CellStyle
    {
        private static readonly Dictionary<string, string> _horizontalAlignments = new(StringComparer.OrdinalIgnoreCase)
        {
            ["general"] = "general",
            ["left"] = "left",
            ["center"] = "center",
            ["right"] = "right",
            ["fill"] = "fill",
            ["justify"] = "justify",
            ["centerContinuous"] = "centerContinuous",
            ["distributed"] = "distributed",
        };

        private static readonly Dictionary<string, string> _verticalAlignments = new(StringComparer.OrdinalIgnoreCase)
        {
            ["top"] = "top",
            ["center"] = "center",
            ["bottom"] = "bottom",
            ["justify"] = "justify",
            ["distributed"] = "distributed",
        };

        private string? _fill;
        private string? _fontColor;
        private string? _horizontal;
        private string? _vertical;

        /// <summary>Creates an empty style that leaves every property unchanged.</summary>
        public CellStyle()
        {
        }

        /// <summary>Creates a style with all properties set at once.</summary>
        public CellStyle(
            string? fill = null,
            string? fontColor = null,
            bool? bold = null,
            bool? italic = null,
            bool? underline = null,
            string? numberFormat = null,
            string? horizontal = null,
            string? vertical = null,
            bool? wrap = null)
        {
            Fill = fill;
            FontColor = fontColor;
            Bold = bold;
            Italic = italic;
            Underline = underline;
            NumberFormat = numberFormat;
            Horizontal = horizontal;
            Vertical = vertical;
            Wrap = wrap;
        }

        /// <summary>
        /// Solid fill color as a six-digit RGB hex string, e.g. <c>"FFF2CC"</c> or <c>"#FFF2CC"</c>.
        /// </summary>
        public string? Fill
        {
            get => _fill;
            init => _fill = NormalizeColor(value, nameof(Fill));
        }

        /// <summary>
        /// Font color as a six-digit RGB hex string, e.g. <c>"FFFFFF"</c> or <c>"#FFFFFF"</c>.
        /// </summary>
        public string? FontColor
        {
            get => _fontColor;
            init => _fontColor = NormalizeColor(value, nameof(FontColor));
        }

        /// <summary>Bold font. <c>null</c> leaves the current value unchanged.</summary>
        public bool? Bold { get; init; }

        /// <summary>Italic font. <c>null</c> leaves the current value unchanged.</summary>
        public bool? Italic { get; init; }

        /// <summary>Single underline. <c>null</c> leaves the current value unchanged.</summary>
        public bool? Underline { get; init; }

        /// <summary>
        /// Excel number format string applied by the style, e.g. <see cref="F.THOUSANDS_SEP"/>.
        /// A <see cref="FormattedCell"/> format on the cell itself takes precedence.
        /// </summary>
        public string? NumberFormat { get; init; }

        /// <summary>
        /// Horizontal alignment: <c>general</c>, <c>left</c>, <c>center</c>, <c>right</c>,
        /// <c>fill</c>, <c>justify</c>, <c>centerContinuous</c> or <c>distributed</c>.
        /// </summary>
        public string? Horizontal
        {
            get => _horizontal;
            init => _horizontal = NormalizeAlignment(value, _horizontalAlignments, nameof(Horizontal));
        }

        /// <summary>
        /// Vertical alignment: <c>top</c>, <c>center</c>, <c>bottom</c>, <c>justify</c>
        /// or <c>distributed</c>.
        /// </summary>
        public string? Vertical
        {
            get => _vertical;
            init => _vertical = NormalizeAlignment(value, _verticalAlignments, nameof(Vertical));
        }

        /// <summary>Wrap text.</summary>
        public bool? Wrap { get; init; }

        /// <summary>
        /// Structured font (name, size, bold/italic/underline, strike, color, …).
        /// Properties set on the font override the flat <see cref="FontColor"/>,
        /// <see cref="Bold"/>, <see cref="Italic"/> and <see cref="Underline"/> shorthands.
        /// </summary>
        public Font? Font { get; init; }

        /// <summary>Structured pattern fill; wins over <see cref="GradientFill"/> and <see cref="Fill"/>.</summary>
        public PatternFill? PatternFill { get; init; }

        /// <summary>Structured gradient fill; used when <see cref="PatternFill"/> is not set.</summary>
        public GradientFill? GradientFill { get; init; }

        /// <summary>Structured cell border.</summary>
        public Border? Border { get; init; }

        /// <summary>
        /// Structured alignment. Properties set here override the flat
        /// <see cref="Horizontal"/>, <see cref="Vertical"/> and <see cref="Wrap"/> shorthands.
        /// </summary>
        public Alignment? Alignment { get; init; }

        /// <summary>Cell protection flags (locked/hidden).</summary>
        public Protection? Protection { get; init; }

        /// <summary>Quote-prefix flag of the cell format.</summary>
        public bool? QuotePrefix { get; init; }

        /// <summary>Pivot-button flag of the cell format.</summary>
        public bool? PivotButton { get; init; }

        /// <summary>
        /// Returns a style where every non-null property of <paramref name="overlay"/>
        /// replaces the same property of <paramref name="baseStyle"/>.
        /// </summary>
        /// <param name="baseStyle">The base style; may be null.</param>
        /// <param name="overlay">The style whose set properties win.</param>
        public static CellStyle Merge(CellStyle? baseStyle, CellStyle overlay)
        {
            ArgumentNullException.ThrowIfNull(overlay);
            if (baseStyle is null)
            {
                return overlay;
            }
            return new CellStyle
            {
                Fill = overlay.Fill ?? baseStyle.Fill,
                FontColor = overlay.FontColor ?? baseStyle.FontColor,
                Bold = overlay.Bold ?? baseStyle.Bold,
                Italic = overlay.Italic ?? baseStyle.Italic,
                Underline = overlay.Underline ?? baseStyle.Underline,
                NumberFormat = overlay.NumberFormat ?? baseStyle.NumberFormat,
                Horizontal = overlay.Horizontal ?? baseStyle.Horizontal,
                Vertical = overlay.Vertical ?? baseStyle.Vertical,
                Wrap = overlay.Wrap ?? baseStyle.Wrap,
                Font = overlay.Font ?? baseStyle.Font,
                PatternFill = overlay.PatternFill ?? baseStyle.PatternFill,
                GradientFill = overlay.GradientFill ?? baseStyle.GradientFill,
                Border = overlay.Border ?? baseStyle.Border,
                Alignment = overlay.Alignment ?? baseStyle.Alignment,
                Protection = overlay.Protection ?? baseStyle.Protection,
                QuotePrefix = overlay.QuotePrefix ?? baseStyle.QuotePrefix,
                PivotButton = overlay.PivotButton ?? baseStyle.PivotButton,
            };
        }

        /// <summary>True when the style sets no property at all.</summary>
        internal bool IsEmpty =>
            Fill is null && FontColor is null && Bold is null && Italic is null
            && Underline is null && NumberFormat is null
            && Horizontal is null && Vertical is null && Wrap is null
            && Font is null && PatternFill is null && GradientFill is null
            && Border is null && Alignment is null && Protection is null
            && QuotePrefix is null && PivotButton is null;

        internal bool HasAlignment =>
            Horizontal is not null || Vertical is not null || Wrap is not null
            || (Alignment is not null && !Alignment.IsEmpty);

        internal static string? NormalizeColor(string? value, string propertyName)
        {
            if (value is null)
            {
                return null;
            }
            if (value.Length == 7 && value[0] == '#')
            {
                value = value[1..];
            }
            if (value.Length != 6)
            {
                throw new ArgumentException(
                    $"Invalid RGB color '{value}'; expected a six-digit hex value such as '#008000'.", propertyName);
            }
            Span<char> normalized = stackalloc char[6];
            for (int i = 0; i < normalized.Length; i++)
            {
                char c = char.ToUpperInvariant(value[i]);
                if (!Uri.IsHexDigit(c))
                {
                    throw new ArgumentException(
                        $"Invalid RGB color '{value}'; expected a six-digit hex value such as '#008000'.", propertyName);
                }
                normalized[i] = c;
            }
            return new string(normalized);
        }

        private static string? NormalizeAlignment(string? value, Dictionary<string, string> allowed, string propertyName)
        {
            if (value is null)
            {
                return null;
            }
            if (!allowed.TryGetValue(value, out string? normalized))
            {
                throw new ArgumentException(
                    $"Invalid {propertyName.ToLowerInvariant()} alignment '{value}'. Allowed values: {string.Join(", ", allowed.Values)}.",
                    propertyName);
            }
            return normalized;
        }
    }

}
