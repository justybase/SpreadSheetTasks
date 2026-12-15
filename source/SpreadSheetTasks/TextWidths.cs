using System.Globalization;
using System.Text;

namespace SpreadSheetTasks;

/// <summary>
/// Excel-accurate automatic column widths measured with Calibri advances at
/// 96 DPI (see <see cref="CalibriMetrics"/>: design units, per-size GDI
/// hinting, fallback fonts, ascent-based margin and italic slant), plus
/// Excel AutoFit's margin/spare pixel, converted to column-width characters
/// (one unit is the width of the digit 0 in Calibri 11, 7 pixels) including
/// the 5-pixel cell padding stored in the file. Mirrors xlspy's <c>_widths</c>
/// measurement for Calibri regular/bold/italic at any size; other families
/// are not yet measured (Calibri only).
/// </summary>
internal static class TextWidths
{
    internal const double DigitPixels = 7.0;
    internal const double CellPaddingChars = 5.0 / 7.0;
    internal const double DefaultWidthChars = 8.43;
    internal const double FilterButtonChars = 16.0 / 7.0;
    private const int SparePixels = 1;

    /// <summary>The stored width of Excel's default column (8.43 chars plus padding).</summary>
    internal static double StoredDefaultWidth => DefaultWidthChars + CellPaddingChars;

    /// <summary>A font's em in pixels at 96 DPI for a size in points (11pt: 15px).</summary>
    internal static int PixelSize(double sizePoints)
        => Math.Max(1, (int)Math.Floor(sizePoints * 4.0 / 3.0 + 0.5));

    /// <summary>
    /// The stored column width (characters, file padding included, rounded to
    /// two decimals like xlspy) that shows <paramref name="text"/> whole;
    /// 0 for empty text. <paramref name="extraPixels"/> (the autofilter
    /// drop-down button, 16px) is added to the column pixels.
    /// </summary>
    internal static double MeasureColumnWidth(string? text, bool bold, bool italic = false,
        double sizePoints = 11.0, int extraPixels = 0)
    {
        if (string.IsNullOrEmpty(text))
            return 0;
        int pixels = PixelSize(sizePoints);
        int textPixels = TextPixels(text, bold, italic, pixels);
        if (textPixels == 0 && extraPixels == 0)
            return 0;
        int margin = CalibriMetrics.MarginPixels(CalibriMetrics.DigitAdvance(bold, italic, pixels));
        int slant = CalibriMetrics.ItalicSlant(bold, italic, pixels);
        int measured = textPixels + slant;
        int columnPixels = Math.Max(measured + margin, measured * 29 / 28 + margin - 2) + SparePixels + extraPixels;
        double chars = Math.Max(DefaultWidthChars, columnPixels / DigitPixels);
        return Math.Round(chars + CellPaddingChars, 2);
    }

    /// <summary>
    /// The stored column width for a cell <paramref name="value"/> as Excel
    /// shows it: booleans and dates are measured by their longest locale
    /// rendering, numbers by the widest General-format room, formulas by
    /// their cached value, hyperlinks by their display text.
    /// </summary>
    internal static double MeasureValue(object? value, bool bold = false, bool italic = false, double sizePoints = 11.0)
    {
        return value switch
        {
            null or DBNull => 0,
            string text => MeasureColumnWidth(text, bold, italic, sizePoints),
            bool => MeasureColumnWidth("PRAWDA", bold, italic, sizePoints),
            DateTime => MeasureColumnWidth("12/31/2024 23:45", bold, italic, sizePoints),
            DateOnly => MeasureColumnWidth("12/31/2024", bold, italic, sizePoints),
            Formula formula => formula.ArrayRef is null ? MeasureValue(formula.Value, bold, italic, sizePoints) : 0,
            Hyperlink hyperlink => MeasureColumnWidth(hyperlink.Text, bold, italic, sizePoints),
            CellRichText rich => MeasureColumnWidth(rich.ToString(), bold, italic, sizePoints),
            sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal
                => MeasureColumnWidth(GeneralRoomText(value), bold, italic, sizePoints),
            _ => MeasureColumnWidth(value.ToString(), bold, italic, sizePoints),
        };
    }

    /// <summary>
    /// The widest text Excel's General format may show for a number (the
    /// decimal point as wide as a digit, a negative exponent as E+).
    /// </summary>
    internal static string GeneralRoomText(object value)
    {
        string text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "0";
        string digits = text.TrimStart('-').Replace(".", "", StringComparison.Ordinal);
        if (!text.Contains('E') && !text.Contains('e') && digits.Length <= 11)
        {
            if (text.EndsWith(".0", StringComparison.Ordinal))
                text = text[..^2];
            return text.Replace('.', '0');
        }
        return text.Replace('.', '0').Replace("E-", "E+", StringComparison.Ordinal);
    }

    /// <summary>Pixel width of one line of text at 96 DPI in Calibri.</summary>
    internal static int TextPixels(string text, bool bold, bool italic, int pixels)
    {
        int total = 0;
        foreach (Rune rune in text.EnumerateRunes())
        {
            if (rune.Value is '\n' or '\r')
                continue;
            total += RunePixels(rune, bold, italic, pixels);
        }
        return total;
    }

    private static int RunePixels(Rune rune, bool bold, bool italic, int pixels)
    {
        int advance = CalibriMetrics.Advance(rune.Value, bold, italic, pixels);
        if (advance >= 0)
            return advance;
        // Characters the font and its fallbacks lack: marks and controls take
        // no room, wide (CJK/emoji) characters about an em, half-width about
        // half an em, anything else measures as a digit (xlspy's rules).
        UnicodeCategory category = Rune.GetUnicodeCategory(rune);
        if (category is UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark
            or UnicodeCategory.Control or UnicodeCategory.Format)
        {
            return 0;
        }
        int cp = rune.Value;
        if (cp >= 0x10000 || IsWide(cp))
            return (pixels * 16 + 14) / 15;
        if (IsHalfWidth(cp))
            return (pixels * 8 + 14) / 15;
        return CalibriMetrics.DigitAdvance(bold, italic, pixels);
    }

    private static bool IsWide(int cp) =>
        (cp >= 0x1100 && cp <= 0x115F)
        || (cp >= 0x2E80 && cp <= 0xA4CF)
        || (cp >= 0xAC00 && cp <= 0xD7A3)
        || (cp >= 0xF900 && cp <= 0xFAFF)
        || (cp >= 0xFE10 && cp <= 0xFE19)
        || (cp >= 0xFE30 && cp <= 0xFE6F)
        || (cp >= 0xFF00 && cp <= 0xFF60)
        || (cp >= 0xFFE0 && cp <= 0xFFE6);

    private static bool IsHalfWidth(int cp) =>
        (cp >= 0xFF61 && cp <= 0xFFDC) || (cp >= 0xFFE8 && cp <= 0xFFEE);
}
