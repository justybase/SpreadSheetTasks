using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace SpreadSheetTasks
{
    /// <summary>
    /// A fill applied to a cell (a <see cref="PatternFill"/> or a <see cref="GradientFill"/>).
    /// </summary>
    public interface IFill
    {
    }

    /// <summary>
    /// An Excel color: exactly one of <see cref="Rgb"/>, <see cref="Indexed"/>,
    /// <see cref="Theme"/> or <see cref="Auto"/>. The class mirrors xlspy's
    /// <c>Color</c>; an implicit conversion from a six- or eight-digit hex string
    /// is provided, so <c>color: "#FF0000"</c> works.
    /// </summary>
    public sealed record Color
    {
        private string? _rgb;
        private int? _indexed;
        private int? _theme;
        private double? _tint;
        private bool? _auto;

        public Color(string? rgb = null, int? indexed = null, int? theme = null,
            double? tint = null, bool? auto = null)
        {
            Rgb = rgb;
            Indexed = indexed;
            Theme = theme;
            Tint = tint;
            Auto = auto;
            Validate();
        }

        /// <summary>RGB color as uppercase <c>AARRGGBB</c> with a leading <c>FF</c> when given six digits.</summary>
        public string? Rgb
        {
            get => _rgb;
            init => _rgb = value is null ? null : NormalizeArgb(value);
        }

        /// <summary>Index into Excel's legacy indexed palette (0..2147483647).</summary>
        public int? Indexed
        {
            get => _indexed;
            init
            {
                if (value is < 0)
                    throw new ArgumentOutOfRangeException(nameof(Indexed), value, "indexed must be 0..2147483647");
                _indexed = value;
            }
        }

        /// <summary>Theme color index (0..11).</summary>
        public int? Theme
        {
            get => _theme;
            init
            {
                if (value is < 0 or > 11)
                    throw new ArgumentOutOfRangeException(nameof(Theme), value, "theme must be 0..11");
                _theme = value;
            }
        }

        /// <summary>Optional tint applied to a theme color (-1..1).</summary>
        public double? Tint
        {
            get => _tint;
            init => _tint = value;
        }

        /// <summary>Requests the automatic (system) color; must be <c>true</c> when set.</summary>
        public bool? Auto
        {
            get => _auto;
            init
            {
                if (value is false)
                    throw new ArgumentException("auto must be true or null.", nameof(Auto));
                _auto = value;
            }
        }

        public static implicit operator Color(string value) => new(rgb: value);

        public static Color FromRgb(string value) => new(rgb: value);

        public static Color IndexedColor(int index) => new(indexed: index);

        public static Color ThemeColor(int theme, double? tint = null) => new(theme: theme, tint: tint);

        public static Color Automatic => new(auto: true);

        private void Validate()
        {
            if (Tint is not null && Theme is null)
                throw new ArgumentException("tint needs a theme color.", nameof(Tint));
            int setCount = (Rgb is not null ? 1 : 0) + (Indexed is not null ? 1 : 0)
                + (Theme is not null ? 1 : 0) + (Auto is not null ? 1 : 0);
            if (setCount != 1)
                throw new ArgumentException("Color needs exactly one of rgb, indexed, theme, or auto.");
        }

        internal static string NormalizeArgb(string value)
        {
            ArgumentException.ThrowIfNullOrEmpty(value);
            string text = value.StartsWith('#') ? value[1..] : value;
            if (text.Length == 6)
                text = "FF" + text;
            if (text.Length != 8)
                throw new ArgumentException($"Invalid ARGB color '{value}'; expected '#RRGGBB' or '#AARRGGBB'.");
            for (int i = 0; i < text.Length; i++)
            {
                if (!Uri.IsHexDigit(text[i]))
                    throw new ArgumentException($"Invalid ARGB color '{value}'; expected '#RRGGBB' or '#AARRGGBB'.");
            }
            return text.ToUpperInvariant();
        }

        internal static string FormatNumber(double value)
        {
            if (double.IsInteger(value))
                return ((long)value).ToString(CultureInfo.InvariantCulture);
            return value.ToString("R", CultureInfo.InvariantCulture);
        }
    }

    /// <summary>An openpyxl-like font. All-<c>null</c> means "no font override".</summary>
    public sealed record Font
    {
        private double? _size;
        private string? _underline;
        private string? _vertAlign;
        private int? _charset;
        private int? _family;
        private string? _scheme;

        public string? Name { get; init; }

        public double? Size
        {
            get => _size;
            init
            {
                if (value is <= 0)
                    throw new ArgumentException("size must be > 0.", nameof(Size));
                _size = value;
            }
        }

        public bool? Bold { get; init; }
        public bool? Italic { get; init; }
        public bool? Strike { get; init; }

        /// <summary>
        /// Underline style: <c>none</c>, <c>single</c>, <c>double</c>,
        /// <c>singleAccounting</c> or <c>doubleAccounting</c>.
        /// </summary>
        public string? Underline
        {
            get => _underline;
            init
            {
                if (value is not null && !StyleValidation.FontUnderlines.Contains(value))
                    throw new ArgumentException($"invalid underline '{value}'.", nameof(Underline));
                _underline = value;
            }
        }

        /// <summary>Baseline: <c>baseline</c>, <c>superscript</c> or <c>subscript</c>.</summary>
        public string? VertAlign
        {
            get => _vertAlign;
            init
            {
                if (value is not null && !StyleValidation.FontVertAligns.Contains(value))
                    throw new ArgumentException($"invalid vertAlign '{value}'.", nameof(VertAlign));
                _vertAlign = value;
            }
        }

        public Color? Color { get; init; }

        public int? Charset
        {
            get => _charset;
            init
            {
                if (value is < 0 or > 255)
                    throw new ArgumentOutOfRangeException(nameof(Charset), value, "charset must be 0..255");
                _charset = value;
            }
        }

        public int? Family
        {
            get => _family;
            init
            {
                if (value is < 0 or > 14)
                    throw new ArgumentOutOfRangeException(nameof(Family), value, "family must be 0..14");
                _family = value;
            }
        }

        public string? Scheme
        {
            get => _scheme;
            init
            {
                if (value is not null && !StyleValidation.FontSchemes.Contains(value))
                    throw new ArgumentException($"invalid scheme '{value}'.", nameof(Scheme));
                _scheme = value;
            }
        }

        public bool? Outline { get; init; }
        public bool? Shadow { get; init; }
        public bool? Condense { get; init; }
        public bool? Extend { get; init; }

        public Font()
        {
        }

        public Font(string? name = null, double? size = null, bool? bold = null, bool? italic = null,
            bool? strike = null, string? underline = null, string? vertAlign = null, Color? color = null,
            int? charset = null, int? family = null, string? scheme = null, bool? outline = null,
            bool? shadow = null, bool? condense = null, bool? extend = null)
        {
            Name = name;
            Size = size;
            Bold = bold;
            Italic = italic;
            Strike = strike;
            Underline = underline;
            VertAlign = vertAlign;
            Color = color;
            Charset = charset;
            Family = family;
            Scheme = scheme;
            Outline = outline;
            Shadow = shadow;
            Condense = condense;
            Extend = extend;
        }
    }

    /// <summary>An openpyxl-like pattern fill. All-<c>null</c> means "no fill override".</summary>
    public sealed record PatternFill : IFill
    {
        private string? _fillType;

        public string? FillType
        {
            get => _fillType;
            init
            {
                if (value is not null && !StyleValidation.PatternTypes.Contains(value))
                    throw new ArgumentException($"invalid fill_type '{value}'.", nameof(FillType));
                _fillType = value;
            }
        }

        public Color? StartColor { get; init; }
        public Color? EndColor { get; init; }

        public PatternFill()
        {
        }

        public PatternFill(string? fillType = null, Color? startColor = null, Color? endColor = null)
        {
            FillType = fillType;
            StartColor = startColor;
            EndColor = endColor;
        }

        internal bool IsEmpty => FillType is null && StartColor is null && EndColor is null;
    }

    /// <summary>One gradient stop: a color at a position between 0 and 1.</summary>
    public sealed record Stop
    {
        public Color Color { get; init; }
        public double Position { get; init; }

        public Stop(Color color, double position)
        {
            Color = color ?? throw new ArgumentNullException(nameof(color));
            if (double.IsNaN(position) || position < 0 || position > 1)
                throw new ArgumentOutOfRangeException(nameof(position), position, "position must be between 0 and 1");
            Position = position;
        }

        public Stop(string color, double position) : this(new Color(rgb: color), position)
        {
        }
    }

    /// <summary>An openpyxl-like gradient fill (<c>linear</c> or <c>path</c>).</summary>
    public sealed class GradientFill : IFill, IEquatable<GradientFill>
    {
        private readonly Stop[] _stops;

        public string FillType { get; }
        public double? Degree { get; }
        public double? Left { get; }
        public double? Right { get; }
        public double? Top { get; }
        public double? Bottom { get; }
        public IReadOnlyList<Stop> Stops => _stops;

        public GradientFill(string fillType = "linear", double? degree = null,
            double? left = null, double? right = null, double? top = null, double? bottom = null,
            IEnumerable<Stop>? stop = null)
        {
            if (!StyleValidation.GradientTypes.Contains(fillType))
                throw new ArgumentException($"invalid gradient type '{fillType}'.", nameof(fillType));
            if (degree is not null && (double.IsNaN(degree.Value) || degree.Value < 0 || degree.Value > 360))
                throw new ArgumentOutOfRangeException(nameof(degree), degree, "degree must be between 0 and 360");
            foreach (var (name, value) in new[] { ("left", left), ("right", right), ("top", top), ("bottom", bottom) })
            {
                if (value is not null && (double.IsNaN(value.Value) || value.Value < 0 || value.Value > 1))
                    throw new ArgumentOutOfRangeException(name, value, $"{name} must be between 0 and 1");
            }
            if (fillType == "path" && degree is not null)
                throw new ArgumentException("path gradients have no degree; use linear.", nameof(degree));
            _stops = stop?.ToArray() ?? Array.Empty<Stop>();
            if (_stops.Length == 0)
                throw new ArgumentException("a gradient needs at least one stop.", nameof(stop));
            if (_stops.Any(s => s is null))
                throw new ArgumentException("stop must not contain null entries.", nameof(stop));

            FillType = fillType;
            Degree = degree;
            Left = left;
            Right = right;
            Top = top;
            Bottom = bottom;
        }

        public bool Equals(GradientFill? other)
        {
            if (other is null) return false;
            if (ReferenceEquals(this, other)) return true;
            return FillType == other.FillType && Nullable.Equals(Degree, other.Degree)
                && Nullable.Equals(Left, other.Left) && Nullable.Equals(Right, other.Right)
                && Nullable.Equals(Top, other.Top) && Nullable.Equals(Bottom, other.Bottom)
                && _stops.SequenceEqual(other._stops);
        }

        public override bool Equals(object? obj) => Equals(obj as GradientFill);

        public override int GetHashCode()
        {
            var hash = new HashCode();
            hash.Add(FillType);
            hash.Add(Degree);
            hash.Add(Left);
            hash.Add(Right);
            hash.Add(Top);
            hash.Add(Bottom);
            foreach (Stop stopItem in _stops)
                hash.Add(stopItem);
            return hash.ToHashCode();
        }
    }

    /// <summary>One border edge.</summary>
    public sealed record Side
    {
        private string? _style;

        public string? Style
        {
            get => _style;
            init
            {
                if (value is not null && !StyleValidation.BorderStyles.Contains(value))
                    throw new ArgumentException($"invalid border style '{value}'.", nameof(Style));
                _style = value;
            }
        }

        public Color? Color { get; init; }

        public Side()
        {
        }

        public Side(string? style = null, Color? color = null)
        {
            Style = style;
            Color = color;
        }

        internal bool IsEmpty => Style is null && Color is null;
    }

    /// <summary>An openpyxl-like border. All-<c>null</c> means "no border override".</summary>
    public sealed record Border
    {
        private string? _diagonalDirection;

        public Side? Left { get; init; }
        public Side? Right { get; init; }
        public Side? Top { get; init; }
        public Side? Bottom { get; init; }
        public Side? Diagonal { get; init; }

        public string? DiagonalDirection
        {
            get => _diagonalDirection;
            init
            {
                if (value is not null && !StyleValidation.DiagonalDirections.Contains(value))
                    throw new ArgumentException($"invalid diagonal_direction '{value}'.", nameof(DiagonalDirection));
                _diagonalDirection = value;
            }
        }

        public Side? Vertical { get; init; }
        public Side? Horizontal { get; init; }
        public Side? Start { get; init; }
        public Side? End { get; init; }
        public bool? DiagonalUp { get; init; }
        public bool? DiagonalDown { get; init; }
        public bool? Outline { get; init; }

        public Border()
        {
        }

        public Border(Side? left = null, Side? right = null, Side? top = null, Side? bottom = null,
            Side? diagonal = null, string? diagonalDirection = null, Side? vertical = null,
            Side? horizontal = null, Side? start = null, Side? end = null, bool? diagonalUp = null,
            bool? diagonalDown = null, bool? outline = null)
        {
            Left = left;
            Right = right;
            Top = top;
            Bottom = bottom;
            Diagonal = diagonal;
            DiagonalDirection = diagonalDirection;
            Vertical = vertical;
            Horizontal = horizontal;
            Start = start;
            End = end;
            DiagonalUp = diagonalUp;
            DiagonalDown = diagonalDown;
            Outline = outline;
        }

        internal bool EffectiveDiagonalUp => DiagonalUp ?? DiagonalDirection is "up" or "both";
        internal bool EffectiveDiagonalDown => DiagonalDown ?? DiagonalDirection is "down" or "both";

        internal bool IsEmpty =>
            (Left is null || Left.IsEmpty) && (Right is null || Right.IsEmpty)
            && (Top is null || Top.IsEmpty) && (Bottom is null || Bottom.IsEmpty)
            && (Diagonal is null || Diagonal.IsEmpty) && (Vertical is null || Vertical.IsEmpty)
            && (Horizontal is null || Horizontal.IsEmpty) && (Start is null || Start.IsEmpty)
            && (End is null || End.IsEmpty)
            && !EffectiveDiagonalUp && !EffectiveDiagonalDown
            && Outline is null or true;
    }

    /// <summary>An openpyxl-like alignment. All-<c>null</c> means "no override".</summary>
    public sealed record Alignment
    {
        private string? _horizontal;
        private string? _vertical;
        private int? _indent;
        private int? _textRotation;
        private int? _relativeIndent;
        private int? _readingOrder;

        public string? Horizontal
        {
            get => _horizontal;
            init
            {
                if (value is not null && !StyleValidation.HorizontalAlignments.Contains(value))
                    throw new ArgumentException($"invalid horizontal alignment '{value}'.", nameof(Horizontal));
                _horizontal = value;
            }
        }

        public string? Vertical
        {
            get => _vertical;
            init
            {
                if (value is not null && !StyleValidation.VerticalAlignments.Contains(value))
                    throw new ArgumentException($"invalid vertical alignment '{value}'.", nameof(Vertical));
                _vertical = value;
            }
        }

        public bool? WrapText { get; init; }
        public bool? ShrinkToFit { get; init; }

        public int? Indent
        {
            get => _indent;
            init
            {
                if (value is < 0 or > 250)
                    throw new ArgumentOutOfRangeException(nameof(Indent), value, "indent must be 0..250");
                _indent = value;
            }
        }

        public int? TextRotation
        {
            get => _textRotation;
            init
            {
                if (value is not null && !(value is >= 0 and <= 180 or 255))
                    throw new ArgumentOutOfRangeException(nameof(TextRotation), value,
                        "text_rotation must be 0..180 or 255 (vertical text)");
                _textRotation = value;
            }
        }

        public int? RelativeIndent
        {
            get => _relativeIndent;
            init
            {
                if (value is < 0 or > 250)
                    throw new ArgumentOutOfRangeException(nameof(RelativeIndent), value, "relative_indent must be 0..250");
                _relativeIndent = value;
            }
        }

        public bool? JustifyLastLine { get; init; }

        public int? ReadingOrder
        {
            get => _readingOrder;
            init
            {
                if (value is not null && value is not (0 or 1 or 2))
                    throw new ArgumentOutOfRangeException(nameof(ReadingOrder), value,
                        "reading_order must be 0, 1, or 2");
                _readingOrder = value;
            }
        }

        public Alignment()
        {
        }

        public Alignment(string? horizontal = null, string? vertical = null, bool? wrapText = null,
            bool? shrinkToFit = null, int? indent = null, int? textRotation = null,
            int? relativeIndent = null, bool? justifyLastLine = null, int? readingOrder = null)
        {
            Horizontal = horizontal;
            Vertical = vertical;
            WrapText = wrapText;
            ShrinkToFit = shrinkToFit;
            Indent = indent;
            TextRotation = textRotation;
            RelativeIndent = relativeIndent;
            JustifyLastLine = justifyLastLine;
            ReadingOrder = readingOrder;
        }

        internal bool IsEmpty =>
            Horizontal is null && Vertical is null && WrapText is null && ShrinkToFit is null
            && Indent is null && TextRotation is null && RelativeIndent is null
            && JustifyLastLine is null && ReadingOrder is null;
    }

    /// <summary>Cell protection flags. All-<c>null</c> means "no override".</summary>
    public sealed record Protection
    {
        public bool? Locked { get; init; }
        public bool? Hidden { get; init; }

        public Protection()
        {
        }

        public Protection(bool? locked = null, bool? hidden = null)
        {
            Locked = locked;
            Hidden = hidden;
        }

        internal bool IsEmpty => Locked is null && Hidden is null;
    }

    /// <summary>
    /// The conditional-formatting style (openpyxl <c>dxf</c>): font, fill, border,
    /// number format, alignment and protection. Used by conditional formatting rules.
    /// </summary>
    public sealed record DifferentialStyle
    {
        public Font? Font { get; init; }
        public IFill? Fill { get; init; }
        public Border? Border { get; init; }
        public string? NumberFormat { get; init; }
        public Alignment? Alignment { get; init; }
        public Protection? Protection { get; init; }

        public DifferentialStyle()
        {
        }

        public DifferentialStyle(Font? font = null, IFill? fill = null, Border? border = null,
            string? numberFormat = null, Alignment? alignment = null, Protection? protection = null)
        {
            Font = font;
            Fill = fill;
            Border = border;
            NumberFormat = numberFormat;
            Alignment = alignment;
            Protection = protection;
        }
    }

    /// <summary>
    /// A named cell style (openpyxl <c>NamedStyle</c>) with font, fill, border,
    /// alignment, number format and protection. Model type used by the workbook
    /// model; streaming writers wire named styles in a later phase.
    /// </summary>
    public sealed class NamedStyle
    {
        public string Name { get; set; }
        public Font? Font { get; set; }
        public IFill? Fill { get; set; }
        public Border? Border { get; set; }
        public Alignment? Alignment { get; set; }
        public string? NumberFormat { get; set; }
        public Protection? Protection { get; set; }
        public int? BuiltinId { get; set; }
        public bool Hidden { get; set; }

        public NamedStyle(string name = "Normal")
        {
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("Named style name must not be empty.", nameof(name));
            Name = name;
        }

        public NamedStyle(string name, Font? font, IFill? fill, Border? border, Alignment? alignment,
            string? numberFormat, Protection? protection, int? builtinId = null, bool hidden = false)
            : this(name)
        {
            Font = font;
            Fill = fill;
            Border = border;
            Alignment = alignment;
            NumberFormat = numberFormat;
            Protection = protection;
            BuiltinId = builtinId;
            Hidden = hidden;
        }

        /// <summary>The direct cell formatting equivalent of this named style.</summary>
        public CellStyle ToCellStyle() => new()
        {
            Font = Font,
            PatternFill = Fill as PatternFill,
            GradientFill = Fill as GradientFill,
            Border = Border,
            Alignment = Alignment,
            NumberFormat = NumberFormat,
            Protection = Protection,
        };
    }

    internal static class StyleValidation
    {
        internal static readonly HashSet<string> FontUnderlines =
            new(StringComparer.Ordinal) { "none", "single", "double", "singleAccounting", "doubleAccounting" };
        internal static readonly HashSet<string> FontVertAligns =
            new(StringComparer.Ordinal) { "superscript", "subscript", "baseline" };
        internal static readonly HashSet<string> FontSchemes =
            new(StringComparer.Ordinal) { "major", "minor" };
        internal static readonly HashSet<string> PatternTypes =
            new(StringComparer.Ordinal)
            {
                "none", "solid", "gray125", "darkGray", "mediumGray", "lightGray", "gray0625",
                "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis",
                "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis",
            };
        internal static readonly HashSet<string> BorderStyles =
            new(StringComparer.Ordinal)
            {
                "thin", "medium", "thick", "double", "dotted", "dashed", "dashDot", "dashDotDot",
                "slantDashDot", "hair", "mediumDashed", "mediumDashDot", "mediumDashDotDot",
            };
        internal static readonly HashSet<string> DiagonalDirections =
            new(StringComparer.Ordinal) { "up", "down", "both" };
        internal static readonly HashSet<string> GradientTypes =
            new(StringComparer.Ordinal) { "linear", "path" };
        internal static readonly HashSet<string> HorizontalAlignments =
            new(StringComparer.Ordinal)
            {
                "general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed",
            };
        internal static readonly HashSet<string> VerticalAlignments =
            new(StringComparer.Ordinal) { "top", "center", "bottom", "justify", "distributed" };
    }

    /// <summary>
    /// A cell value paired with a per-cell <see cref="SpreadSheetTasks.CellStyle"/>, the C#
    /// counterpart of xlspy's <c>(value, Style)</c> tuples. The style is laid on top of
    /// the sheet's header and range styles, overriding only the properties it sets.
    /// </summary>
    public readonly struct StyledCell
    {
        public object? Value { get; }
        public CellStyle Style { get; }

        public StyledCell(object? value, CellStyle style)
        {
            Value = value;
            Style = style ?? throw new ArgumentNullException(nameof(style));
        }
    }

    /// <summary>
    /// Turns the flat and structured properties of a <see cref="CellStyle"/> into the
    /// canonical component values shared by the writers. Structured objects win per
    /// property; a <c>null</c> sub-property falls back to the flat shorthand.
    /// </summary>
    internal static class StyleResolver
    {
        internal static Font? ResolveFont(CellStyle style)
        {
            Color? flatColor = style.FontColor is null ? null : new Color(rgb: style.FontColor);
            string? flatUnderline = style.Underline is bool underline
                ? (underline ? "single" : "none")
                : null;
            Font? structured = style.Font;
            if (structured is not null)
            {
                Font effective = new(
                    name: structured.Name,
                    size: structured.Size,
                    bold: structured.Bold ?? style.Bold,
                    italic: structured.Italic ?? style.Italic,
                    strike: structured.Strike,
                    underline: structured.Underline ?? flatUnderline,
                    vertAlign: structured.VertAlign,
                    color: structured.Color ?? flatColor,
                    charset: structured.Charset,
                    family: structured.Family,
                    scheme: structured.Scheme,
                    outline: structured.Outline,
                    shadow: structured.Shadow,
                    condense: structured.Condense,
                    extend: structured.Extend);
                if (IsEmpty(effective))
                {
                    return null;
                }
                return effective;
            }
            if (style.Bold is null && style.Italic is null && flatUnderline is null && flatColor is null)
            {
                return null;
            }
            return new Font(bold: style.Bold, italic: style.Italic, underline: flatUnderline, color: flatColor);
        }

        private static bool IsEmpty(Font font) =>
            font.Name is null && font.Size is null && font.Bold is null && font.Italic is null
            && font.Strike is null && font.Underline is null && font.VertAlign is null
            && font.Color is null && font.Charset is null && font.Family is null
            && font.Scheme is null && font.Outline is null && font.Shadow is null
            && font.Condense is null && font.Extend is null;

        internal static IFill? ResolveFill(CellStyle style)
        {
            if (style.PatternFill is not null && !style.PatternFill.IsEmpty)
            {
                return style.PatternFill;
            }
            if (style.GradientFill is not null)
            {
                return style.GradientFill;
            }
            if (style.Fill is not null)
            {
                return new PatternFill(fillType: "solid", startColor: new Color(rgb: "FF" + style.Fill));
            }
            return null;
        }

        internal static Border? ResolveBorder(CellStyle style)
        {
            Border? border = style.Border;
            if (border is null || border.IsEmpty)
            {
                return null;
            }
            return new Border(
                left: border.Left,
                right: border.Right,
                top: border.Top,
                bottom: border.Bottom,
                diagonal: border.Diagonal,
                diagonalDirection: null,
                vertical: border.Vertical,
                horizontal: border.Horizontal,
                start: border.Start,
                end: border.End,
                diagonalUp: border.EffectiveDiagonalUp,
                diagonalDown: border.EffectiveDiagonalDown,
                outline: border.Outline);
        }

        internal static Alignment? ResolveAlignment(CellStyle style)
        {
            Alignment? structured = style.Alignment;
            Alignment effective = structured is null
                ? new Alignment(horizontal: style.Horizontal, vertical: style.Vertical, wrapText: style.Wrap)
                : new Alignment(
                    horizontal: structured.Horizontal ?? style.Horizontal,
                    vertical: structured.Vertical ?? style.Vertical,
                    wrapText: structured.WrapText ?? style.Wrap,
                    shrinkToFit: structured.ShrinkToFit,
                    indent: structured.Indent,
                    textRotation: structured.TextRotation,
                    relativeIndent: structured.RelativeIndent,
                    justifyLastLine: structured.JustifyLastLine,
                    readingOrder: structured.ReadingOrder);
            return effective.IsEmpty ? null : effective;
        }

        internal static Protection? ResolveProtection(CellStyle style)
        {
            Protection? protection = style.Protection;
            return protection is null || protection.IsEmpty ? null : protection;
        }
    }
}
