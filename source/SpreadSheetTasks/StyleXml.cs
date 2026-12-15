using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace SpreadSheetTasks
{
    /// <summary>Renders style components as SpreadsheetML fragments for XLSX writers.</summary>
    internal static class StyleXml
    {
        internal static string EscapeAttribute(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;")
            .Replace("\"", "&quot;")
            .Replace("'", "&apos;");

        internal static string FormatNumber(double value) => Color.FormatNumber(value);

        internal static string ColorAttributes(Color color)
        {
            if (color.Rgb is not null)
            {
                return $"rgb=\"{color.Rgb}\"";
            }
            if (color.Indexed is not null)
            {
                return $"indexed=\"{color.Indexed.Value.ToString(CultureInfo.InvariantCulture)}\"";
            }
            if (color.Auto == true)
            {
                return "auto=\"1\"";
            }
            string attrs = $"theme=\"{color.Theme!.Value.ToString(CultureInfo.InvariantCulture)}\"";
            if (color.Tint is not null)
            {
                attrs += $" tint=\"{FormatNumber(color.Tint.Value)}\"";
            }
            return attrs;
        }

        internal static string ColorElement(Color color) => $"<color {ColorAttributes(color)}/>";

        internal static string FontXml(Font font, bool forDxf = false)
        {
            var parts = new List<string>();
            if (font.Size is not null)
            {
                parts.Add($"<sz val=\"{FormatNumber(font.Size.Value)}\"/>");
            }
            if (forDxf)
            {
                if (font.Color is not null)
                {
                    parts.Add(ColorElement(font.Color));
                }
                if (font.Name is not null)
                {
                    parts.Add($"<name val=\"{EscapeAttribute(font.Name)}\"/>");
                }
                if (font.Family is not null)
                {
                    parts.Add($"<family val=\"{font.Family.Value.ToString(CultureInfo.InvariantCulture)}\"/>");
                }
                if (font.Scheme is not null)
                {
                    parts.Add($"<scheme val=\"{EscapeAttribute(font.Scheme)}\"/>");
                }
            }
            else
            {
                parts.Add(font.Color is null ? "<color theme=\"1\"/>" : ColorElement(font.Color));
                parts.Add($"<name val=\"{EscapeAttribute(font.Name ?? "Calibri")}\"/>");
                parts.Add($"<family val=\"{(font.Family ?? 2).ToString(CultureInfo.InvariantCulture)}\"/>");
                if (font.Scheme is not null)
                {
                    parts.Add($"<scheme val=\"{EscapeAttribute(font.Scheme)}\"/>");
                }
                else if (font.Name is null)
                {
                    // Only the built-in Calibri default carries scheme="minor"; a scheme
                    // next to an explicit font name makes Excel substitute the theme font.
                    parts.Add("<scheme val=\"minor\"/>");
                }
            }
            if (font.Charset is not null)
            {
                parts.Add($"<charset val=\"{font.Charset.Value.ToString(CultureInfo.InvariantCulture)}\"/>");
            }
            if (font.Bold == true) parts.Add("<b/>");
            if (font.Italic == true) parts.Add("<i/>");
            if (font.Underline is not null)
            {
                parts.Add(font.Underline == "single" ? "<u/>" : $"<u val=\"{EscapeAttribute(font.Underline)}\"/>");
            }
            if (font.Strike == true) parts.Add("<strike/>");
            if (font.VertAlign is not null) parts.Add($"<vertAlign val=\"{EscapeAttribute(font.VertAlign)}\"/>");
            if (font.Outline == true) parts.Add("<outline/>");
            if (font.Shadow == true) parts.Add("<shadow/>");
            if (font.Condense == true) parts.Add("<condense/>");
            if (font.Extend == true) parts.Add("<extend/>");
            return $"<font>{string.Concat(parts)}</font>";
        }

        internal static string FillXml(IFill fill, bool forDxf = false)
        {
            if (fill is GradientFill gradient)
            {
                var attrs = new StringBuilder();
                attrs.Append("type=\"").Append(EscapeAttribute(gradient.FillType)).Append('"');
                if (gradient.Degree is not null)
                    attrs.Append(" degree=\"").Append(FormatNumber(gradient.Degree.Value)).Append('"');
                if (gradient.Left is not null)
                    attrs.Append(" left=\"").Append(FormatNumber(gradient.Left.Value)).Append('"');
                if (gradient.Right is not null)
                    attrs.Append(" right=\"").Append(FormatNumber(gradient.Right.Value)).Append('"');
                if (gradient.Top is not null)
                    attrs.Append(" top=\"").Append(FormatNumber(gradient.Top.Value)).Append('"');
                if (gradient.Bottom is not null)
                    attrs.Append(" bottom=\"").Append(FormatNumber(gradient.Bottom.Value)).Append('"');
                var stops = new StringBuilder();
                foreach (Stop stopItem in gradient.Stops)
                {
                    stops.Append("<stop position=\"").Append(FormatNumber(stopItem.Position)).Append("\">")
                        .Append(ColorElement(stopItem.Color)).Append("</stop>");
                }
                return $"<fill><gradientFill {attrs}>{stops}</gradientFill></fill>";
            }

            PatternFill pattern = (PatternFill)fill;
            string patternType = pattern.FillType ?? "none";
            string fgXml = pattern.StartColor is null ? string.Empty : $"<fgColor {ColorAttributes(pattern.StartColor)}/>";
            string bgXml;
            if (patternType == "solid")
            {
                if (pattern.EndColor is not null)
                {
                    bgXml = $"<bgColor {ColorAttributes(pattern.EndColor)}/>";
                }
                else if (forDxf)
                {
                    // A conditional format paints a solid fill with its background color,
                    // so a fill given only start_color would not show.
                    bgXml = pattern.StartColor is null ? string.Empty : $"<bgColor {ColorAttributes(pattern.StartColor)}/>";
                }
                else
                {
                    bgXml = "<bgColor indexed=\"64\"/>";
                }
            }
            else
            {
                bgXml = pattern.EndColor is null ? string.Empty : $"<bgColor {ColorAttributes(pattern.EndColor)}/>";
            }
            return $"<fill><patternFill patternType=\"{EscapeAttribute(patternType)}\">{fgXml}{bgXml}</patternFill></fill>";
        }

        internal static string BorderXml(Border border)
        {
            var attrs = new StringBuilder();
            if (border.EffectiveDiagonalUp) attrs.Append(" diagonalUp=\"1\"");
            if (border.EffectiveDiagonalDown) attrs.Append(" diagonalDown=\"1\"");
            if (border.Outline is false) attrs.Append(" outline=\"0\"");
            var parts = new StringBuilder();
            if (border.Start is not null && !border.Start.IsEmpty)
                parts.Append(SideXml("start", border.Start));
            if (border.End is not null && !border.End.IsEmpty)
                parts.Append(SideXml("end", border.End));
            parts.Append(SideXml("left", border.Left));
            parts.Append(SideXml("right", border.Right));
            parts.Append(SideXml("top", border.Top));
            parts.Append(SideXml("bottom", border.Bottom));
            parts.Append(SideXml("diagonal", border.Diagonal));
            if (border.Vertical is not null && !border.Vertical.IsEmpty)
                parts.Append(SideXml("vertical", border.Vertical));
            if (border.Horizontal is not null && !border.Horizontal.IsEmpty)
                parts.Append(SideXml("horizontal", border.Horizontal));
            return $"<border{attrs}>{parts}</border>";
        }

        private static string SideXml(string tag, Side? side)
        {
            if (side is null || side.IsEmpty)
                return $"<{tag}/>";
            var sb = new StringBuilder();
            sb.Append('<').Append(tag);
            if (side.Style is not null)
                sb.Append(" style=\"").Append(EscapeAttribute(side.Style)).Append('"');
            sb.Append('>');
            if (side.Color is not null)
                sb.Append(ColorElement(side.Color));
            sb.Append("</").Append(tag).Append('>');
            return sb.ToString();
        }

        internal static string AlignmentXml(Alignment? alignment)
        {
            if (alignment is null || alignment.IsEmpty)
                return string.Empty;
            var attrs = new List<string>();
            if (alignment.Horizontal is not null) attrs.Add($"horizontal=\"{EscapeAttribute(alignment.Horizontal)}\"");
            if (alignment.Vertical is not null) attrs.Add($"vertical=\"{EscapeAttribute(alignment.Vertical)}\"");
            if (alignment.WrapText is not null) attrs.Add($"wrapText=\"{(alignment.WrapText.Value ? 1 : 0)}\"");
            if (alignment.ShrinkToFit is not null) attrs.Add($"shrinkToFit=\"{(alignment.ShrinkToFit.Value ? 1 : 0)}\"");
            if (alignment.Indent is not null) attrs.Add($"indent=\"{alignment.Indent.Value.ToString(CultureInfo.InvariantCulture)}\"");
            if (alignment.TextRotation is not null) attrs.Add($"textRotation=\"{alignment.TextRotation.Value.ToString(CultureInfo.InvariantCulture)}\"");
            if (alignment.RelativeIndent is not null) attrs.Add($"relativeIndent=\"{alignment.RelativeIndent.Value.ToString(CultureInfo.InvariantCulture)}\"");
            if (alignment.JustifyLastLine is not null) attrs.Add($"justifyLastLine=\"{(alignment.JustifyLastLine.Value ? 1 : 0)}\"");
            if (alignment.ReadingOrder is not null) attrs.Add($"readingOrder=\"{alignment.ReadingOrder.Value.ToString(CultureInfo.InvariantCulture)}\"");
            return $"<alignment {string.Join(" ", attrs)}/>";
        }

        internal static string ProtectionXml(Protection? protection)
        {
            if (protection is null || protection.IsEmpty)
                return string.Empty;
            var attrs = new List<string>();
            if (protection.Locked is not null) attrs.Add($"locked=\"{(protection.Locked.Value ? 1 : 0)}\"");
            if (protection.Hidden is not null) attrs.Add($"hidden=\"{(protection.Hidden.Value ? 1 : 0)}\"");
            return $"<protection {string.Join(" ", attrs)}/>";
        }
    }
}
