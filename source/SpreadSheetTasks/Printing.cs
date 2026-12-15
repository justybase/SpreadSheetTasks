using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace SpreadSheetTasks
{
    /// <summary>
    /// Page margins in inches, mirroring xlspy's <c>PageMargins</c>. Defaults
    /// match Excel's historical layout (0.7 left/right, 0.75 top/bottom,
    /// 0.3 header/footer).
    /// </summary>
    public sealed class PageMargins
    {
        public PageMargins(
            double left = 0.7,
            double right = 0.7,
            double top = 0.75,
            double bottom = 0.75,
            double header = 0.3,
            double footer = 0.3)
        {
            Left = CheckMargin(left, "left");
            Right = CheckMargin(right, "right");
            Top = CheckMargin(top, "top");
            Bottom = CheckMargin(bottom, "bottom");
            Header = CheckMargin(header, "header");
            Footer = CheckMargin(footer, "footer");
        }

        public double Left { get; }
        public double Right { get; }
        public double Top { get; }
        public double Bottom { get; }
        public double Header { get; }
        public double Footer { get; }

        private static double CheckMargin(double value, string name)
        {
            if (double.IsNaN(value) || double.IsInfinity(value) || value < 0 || value > 50)
            {
                throw new ArgumentException($"margin {name} must be between 0 and 50 inches", nameof(value));
            }
            return value;
        }
    }

    /// <summary>
    /// Print layout for one worksheet, mirroring xlspy's <c>PrintSettings</c>.
    /// Pass it through <see cref="SheetOptions.PrintSettings"/>; both
    /// <see cref="XlsxWriter"/> and <see cref="XlsbWriter"/> emit the sheet
    /// print records, and print areas/titles become built-in workbook names.
    /// </summary>
    public sealed class PrintSettings
    {
        private static readonly Dictionary<string, int> PaperSizes = new(StringComparer.Ordinal)
        {
            ["letter"] = 1,
            ["tabloid"] = 3,
            ["ledger"] = 4,
            ["legal"] = 5,
            ["statement"] = 6,
            ["executive"] = 7,
            ["a3"] = 8,
            ["a4"] = 9,
            ["a4_small"] = 10,
            ["a5"] = 11,
            ["b4"] = 12,
            ["b5"] = 13,
            ["folio"] = 14,
            ["quarto"] = 15,
            ["envelope_10"] = 20,
            ["envelope_dl"] = 27,
            ["envelope_c5"] = 28,
            ["envelope_monarch"] = 37,
        };

        private const int MaxHeaderLength = 255;
        private const int MaxRowBreakIndex = 1_048_576;
        private const int MaxColumnBreakIndex = 16_384;

        private readonly int[]? _rowBreaks;
        private readonly int[]? _colBreaks;

        /// <summary>Creates print settings for one worksheet.</summary>
        /// <param name="orientation"><c>portrait</c> or <c>landscape</c>.</param>
        /// <param name="paperSize">A paper-size name such as <c>A4</c>/<c>letter</c> or an OOXML code 1-255.</param>
        /// <param name="margins">Page margins in inches; defaults to <see cref="PageMargins"/> when omitted.</param>
        /// <param name="printArea">A1 range or comma-separated ranges such as <c>A1:H100</c>.</param>
        /// <param name="repeatRows">Row range such as <c>1:2</c> repeated on each printed page.</param>
        /// <param name="repeatColumns">Column range such as <c>A:B</c> repeated on each printed page.</param>
        /// <param name="fitToWidth">Pages wide to fit to; switches the sheet to fit-to-page scaling.</param>
        /// <param name="fitToHeight">Pages tall to fit to; 0 follows the content.</param>
        /// <param name="scale">Print scale 10-400 percent; cannot be combined with fit-to-page.</param>
        /// <param name="centerHorizontally">Centre the printout horizontally.</param>
        /// <param name="centerVertically">Centre the printout vertically.</param>
        /// <param name="header">Raw Excel header codes such as <c>&amp;LReport&amp;RPage &amp;P of &amp;N</c> (max 255 characters).</param>
        /// <param name="footer">Raw Excel footer codes (max 255 characters).</param>
        /// <param name="rowBreaks">Manual row breaks: the 1-based row after which a page break is placed.</param>
        /// <param name="colBreaks">Manual column breaks: the 1-based column after which a page break is placed.</param>
        public PrintSettings(
            string? orientation = null,
            object? paperSize = null,
            PageMargins? margins = null,
            string? printArea = null,
            string? repeatRows = null,
            string? repeatColumns = null,
            int? fitToWidth = null,
            int? fitToHeight = null,
            int? scale = null,
            bool centerHorizontally = false,
            bool centerVertically = false,
            string? header = null,
            string? footer = null,
            IEnumerable<int>? rowBreaks = null,
            IEnumerable<int>? colBreaks = null)
        {
            if (orientation is not null && orientation != "portrait" && orientation != "landscape")
            {
                throw new ArgumentException($"orientation must be 'portrait' or 'landscape', got '{orientation}'", nameof(orientation));
            }
            Orientation = orientation;

            PaperSize = NormalizePaperSize(paperSize);
            Margins = margins;

            if (printArea is not null)
            {
                if (printArea.Length == 0)
                {
                    throw new ArgumentException("print_area must be an A1 range such as 'A1:H100'", nameof(printArea));
                }
                foreach (string part in printArea.Split(','))
                {
                    try
                    {
                        A1Reference.ParseRangeBounds(part);
                    }
                    catch (ArgumentException ex)
                    {
                        throw new ArgumentException($"print_area must be an A1 range such as 'A1:H100' ({ex.Message})", nameof(printArea), ex);
                    }
                }
            }
            PrintArea = printArea;
            RepeatRows = NormalizeRepeatRows(repeatRows);
            RepeatColumns = NormalizeRepeatColumns(repeatColumns);

            CheckOptionalInt(fitToWidth, "fit_to_width", 0, 32767);
            CheckOptionalInt(fitToHeight, "fit_to_height", 0, 32767);
            CheckOptionalInt(scale, "scale", 10, 400);
            FitToWidth = fitToWidth;
            FitToHeight = fitToHeight;
            Scale = scale;
            if (scale is not null && FitToPage)
            {
                throw new ArgumentException("scale cannot be combined with fit_to_width or fit_to_height", nameof(scale));
            }

            CenterHorizontally = centerHorizontally;
            CenterVertically = centerVertically;
            CheckHeader(header, "header");
            CheckHeader(footer, "footer");
            Header = header;
            Footer = footer;
            _rowBreaks = NormalizeBreaks(rowBreaks, "row_breaks", MaxRowBreakIndex);
            _colBreaks = NormalizeBreaks(colBreaks, "col_breaks", MaxColumnBreakIndex);
        }

        public string? Orientation { get; }

        /// <summary>Normalized OOXML paper-size code, or <c>null</c>.</summary>
        public int? PaperSize { get; }

        public PageMargins? Margins { get; }
        public string? PrintArea { get; }
        public string? RepeatRows { get; }
        public string? RepeatColumns { get; }
        public int? FitToWidth { get; }
        public int? FitToHeight { get; }
        public int? Scale { get; }
        public bool CenterHorizontally { get; }
        public bool CenterVertically { get; }
        public string? Header { get; }
        public string? Footer { get; }
        public IReadOnlyList<int>? RowBreaks => _rowBreaks;
        public IReadOnlyList<int>? ColBreaks => _colBreaks;

        /// <summary>True when a page count to fit the width or height to is set.</summary>
        public bool FitToPage => FitToWidth is not null || FitToHeight is not null;

        private static int? NormalizePaperSize(object? value)
        {
            if (value is null)
            {
                return null;
            }
            if (value is bool)
            {
                throw new ArgumentException("paper_size must be a name such as 'A4' or an int code", "paperSize");
            }
            if (value is string name)
            {
                string key = name.ToLowerInvariant().Replace(' ', '_').Replace('-', '_');
                if (!PaperSizes.TryGetValue(key, out int code))
                {
                    throw new ArgumentException(
                        $"unknown paper_size '{name}'; expected one of {string.Join(", ", PaperSizes.Keys.OrderBy(k => k, StringComparer.Ordinal))}",
                        "paperSize");
                }
                return code;
            }
            if (value is sbyte or byte or short or ushort or int or uint or long or ulong)
            {
                long code = Convert.ToInt64(value, CultureInfo.InvariantCulture);
                if (code < 1 || code > 255)
                {
                    throw new ArgumentException("paper_size code must be between 1 and 255", "paperSize");
                }
                return (int)code;
            }
            throw new ArgumentException("paper_size must be a name such as 'A4' or an int code", "paperSize");
        }

        private static void CheckOptionalInt(int? value, string name, int minimum, int maximum)
        {
            if (value is not null && (value < minimum || value > maximum))
            {
                throw new ArgumentException($"{name} must be between {minimum} and {maximum}", name);
            }
        }

        private static void CheckHeader(string? value, string name)
        {
            if (value is not null && value.Length > MaxHeaderLength)
            {
                throw new ArgumentException($"{name} must be at most {MaxHeaderLength} characters", name);
            }
        }

        private static string? NormalizeRepeatRows(string? value)
        {
            if (value is null)
            {
                return null;
            }
            int colon = value.IndexOf(':');
            if (colon <= 0 || colon != value.LastIndexOf(':') || colon == value.Length - 1)
            {
                throw new ArgumentException($"repeat_rows must look like '1:2', got '{value}'", nameof(value));
            }
            string first = value[..colon];
            string last = value[(colon + 1)..];
            if (!first.All(char.IsAsciiDigit) || !last.All(char.IsAsciiDigit)
                || !long.TryParse(first, NumberStyles.None, CultureInfo.InvariantCulture, out long firstRow)
                || !long.TryParse(last, NumberStyles.None, CultureInfo.InvariantCulture, out long lastRow)
                || firstRow < 1 || firstRow > lastRow)
            {
                throw new ArgumentException($"repeat_rows must look like '1:2', got '{value}'", nameof(value));
            }
            return value;
        }

        private static string? NormalizeRepeatColumns(string? value)
        {
            if (value is null)
            {
                return null;
            }
            int colon = value.IndexOf(':');
            if (colon <= 0 || colon != value.LastIndexOf(':') || colon == value.Length - 1)
            {
                throw new ArgumentException($"repeat_columns must look like 'A:B', got '{value}'", nameof(value));
            }
            string first = value[..colon];
            string last = value[(colon + 1)..];
            if (!first.All(char.IsAsciiLetter) || !last.All(char.IsAsciiLetter))
            {
                throw new ArgumentException($"repeat_columns must look like 'A:B', got '{value}'", nameof(value));
            }
            string upperFirst = first.ToUpperInvariant();
            string upperLast = last.ToUpperInvariant();
            try
            {
                A1Reference.ParseRangeBounds($"{upperFirst}1:{upperLast}1");
            }
            catch (ArgumentException)
            {
                throw new ArgumentException($"repeat_columns must look like 'A:B', got '{value}'", nameof(value));
            }
            return $"{upperFirst}:{upperLast}";
        }

        private static int[]? NormalizeBreaks(IEnumerable<int>? values, string name, int limit)
        {
            if (values is null)
            {
                return null;
            }
            var result = new SortedSet<int>();
            foreach (int value in values)
            {
                if (value < 1 || value >= limit)
                {
                    throw new ArgumentException($"{name} entries must be positive ints below {limit}", name);
                }
                result.Add(value);
            }
            return result.ToArray();
        }
    }

    /// <summary>Rendering helpers shared by the XLSX and XLSB writers for <see cref="PrintSettings"/>.</summary>
    internal static class PrintSettingsWriter
    {
        private static readonly PageMargins DefaultMargins = new();

        public static string QuoteSheetName(string sheetName)
            => "'" + sheetName.Replace("'", "''") + "'";

        public static string PrintAreaName(string sheetName, string area)
        {
            string quoted = QuoteSheetName(sheetName);
            var parts = new List<string>();
            foreach (string part in area.Split(','))
            {
                var bounds = A1Reference.ParseRangeBounds(part);
                string first = $"${UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)}${bounds.FirstRow + 1}";
                string last = $"${UpdaterXmlUtils.ColumnToLetters(bounds.LastColumn)}${bounds.LastRow + 1}";
                parts.Add($"{quoted}!{first}" + (part.Contains(':') ? $":{last}" : string.Empty));
            }
            return string.Join(",", parts);
        }

        public static string? PrintTitlesName(string sheetName, PrintSettings settings)
        {
            string quoted = QuoteSheetName(sheetName);
            var parts = new List<string>();
            if (settings.RepeatRows is not null)
            {
                int colon = settings.RepeatRows.IndexOf(':');
                parts.Add($"{quoted}!${settings.RepeatRows[..colon]}:${settings.RepeatRows[(colon + 1)..]}");
            }
            if (settings.RepeatColumns is not null)
            {
                int colon = settings.RepeatColumns.IndexOf(':');
                parts.Add($"{quoted}!${settings.RepeatColumns[..colon]}:${settings.RepeatColumns[(colon + 1)..]}");
            }
            return parts.Count == 0 ? null : string.Join(",", parts);
        }

        public static string BuildXlsxSheetTailXml(PrintSettings? settings)
        {
            var builder = new StringBuilder();
            if (settings is not null && (settings.CenterHorizontally || settings.CenterVertically))
            {
                builder.Append("<printOptions");
                if (settings.CenterHorizontally) builder.Append(" horizontalCentered=\"1\"");
                if (settings.CenterVertically) builder.Append(" verticalCentered=\"1\"");
                builder.Append("/>");
            }

            PageMargins margins = settings?.Margins ?? DefaultMargins;
            builder.Append("<pageMargins left=\"").Append(FormatNumber(margins.Left))
                .Append("\" right=\"").Append(FormatNumber(margins.Right))
                .Append("\" top=\"").Append(FormatNumber(margins.Top))
                .Append("\" bottom=\"").Append(FormatNumber(margins.Bottom))
                .Append("\" header=\"").Append(FormatNumber(margins.Header))
                .Append("\" footer=\"").Append(FormatNumber(margins.Footer)).Append("\"/>");

            if (settings is not null)
            {
                var attrs = new List<string>();
                if (settings.PaperSize is { } paper)
                {
                    attrs.Add($"paperSize=\"{paper.ToString(CultureInfo.InvariantCulture)}\"");
                }
                if (settings.FitToPage)
                {
                    int width = settings.FitToWidth ?? 1;
                    int height = settings.FitToHeight ?? 1;
                    attrs.Add($"fitToWidth=\"{width.ToString(CultureInfo.InvariantCulture)}\" fitToHeight=\"{height.ToString(CultureInfo.InvariantCulture)}\"");
                }
                else if (settings.Scale is { } scale)
                {
                    attrs.Add($"scale=\"{scale.ToString(CultureInfo.InvariantCulture)}\"");
                }
                if (settings.Orientation is not null)
                {
                    attrs.Add($"orientation=\"{settings.Orientation}\"");
                }
                if (attrs.Count > 0)
                {
                    builder.Append("<pageSetup ").Append(string.Join(" ", attrs)).Append("/>");
                }

                if (settings.Header is not null || settings.Footer is not null)
                {
                    builder.Append("<headerFooter>");
                    if (settings.Header is not null)
                    {
                        builder.Append("<oddHeader>").Append(EscapeXml(settings.Header)).Append("</oddHeader>");
                    }
                    if (settings.Footer is not null)
                    {
                        builder.Append("<oddFooter>").Append(EscapeXml(settings.Footer)).Append("</oddFooter>");
                    }
                    builder.Append("</headerFooter>");
                }

                AppendBreaks(builder, "rowBreaks", settings.RowBreaks, 16383);
                AppendBreaks(builder, "colBreaks", settings.ColBreaks, 1048575);
            }

            return builder.ToString();
        }

        public static string BuildXlsxSheetPrExtra(PrintSettings? settings)
            => settings?.FitToPage == true ? "<pageSetUpPr fitToPage=\"1\"/>" : string.Empty;

        private static void AppendBreaks(StringBuilder builder, string tag, IReadOnlyList<int>? breaks, int maxValue)
        {
            if (breaks is not { Count: > 0 })
            {
                return;
            }
            builder.Append('<').Append(tag).Append(" count=\"").Append(breaks.Count.ToString(CultureInfo.InvariantCulture))
                .Append("\" manualBreakCount=\"").Append(breaks.Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
            foreach (int value in breaks)
            {
                builder.Append("<brk id=\"").Append(value.ToString(CultureInfo.InvariantCulture))
                    .Append("\" max=\"").Append(maxValue.ToString(CultureInfo.InvariantCulture)).Append("\" man=\"1\"/>");
            }
            builder.Append("</").Append(tag).Append('>');
        }

        private static string FormatNumber(double value)
        {
            if (value == Math.Truncate(value) && Math.Abs(value) <= 1e15)
            {
                return ((long)value).ToString(CultureInfo.InvariantCulture);
            }
            return value.ToString("R", CultureInfo.InvariantCulture);
        }

        private static string EscapeXml(string value)
            => value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

        // ---- XLSB print records and defined names ----

        public static byte[] BuildXlsbPrintRecords(PrintSettings settings)
        {
            using var stream = new MemoryStream();
            ushort options = 0x10;
            if (settings.CenterHorizontally) options |= 0x01;
            if (settings.CenterVertically) options |= 0x02;
            TableRules.WriteBrtRecord(stream, 0x1DD, BitConverter.GetBytes(options));

            PageMargins margins = settings.Margins ?? DefaultMargins;
            byte[] marginPayload = new byte[48];
            double[] values = [margins.Left, margins.Right, margins.Top, margins.Bottom, margins.Header, margins.Footer];
            for (int i = 0; i < values.Length; i++)
            {
                BitConverter.TryWriteBytes(marginPayload.AsSpan(i * 8, 8), values[i]);
            }
            TableRules.WriteBrtRecord(stream, 0x1DC, marginPayload);

            if (settings.PaperSize is not null || settings.FitToPage || settings.Scale is not null || settings.Orientation is not null)
            {
                uint paper = (uint)(settings.PaperSize ?? 1);
                uint scale = (uint)(settings.Scale ?? 100);
                uint fitWidth = settings.FitToPage ? (uint)(settings.FitToWidth ?? 1) : 1;
                uint fitHeight = settings.FitToPage ? (uint)(settings.FitToHeight ?? 1) : 1;
                ushort flags = settings.Orientation switch
                {
                    "landscape" => 0x02,
                    "portrait" => 0x00,
                    _ => 0x40,
                };
                byte[] pageSetup = new byte[38];
                uint[] ints = [paper, scale, 600, 600, 1, 1, fitWidth, fitHeight];
                for (int i = 0; i < ints.Length; i++)
                {
                    BitConverter.TryWriteBytes(pageSetup.AsSpan(i * 4, 4), ints[i]);
                }
                BitConverter.TryWriteBytes(pageSetup.AsSpan(32, 2), flags);
                BitConverter.TryWriteBytes(pageSetup.AsSpan(34, 4), 0xFFFFFFFFu);
                TableRules.WriteBrtRecord(stream, 0x1DE, pageSetup);
            }

            if (settings.Header is not null || settings.Footer is not null)
            {
                byte[] beginPayload = BuildHeaderFooterPayload(settings);
                TableRules.WriteBrtRecord(stream, 0x1DF, beginPayload);
                TableRules.WriteBrtRecord(stream, 0x1E0, Array.Empty<byte>());
            }

            AppendBinBreaks(stream, 0x188, 0x189, settings.RowBreaks, 16383);
            AppendBinBreaks(stream, 0x18A, 0x18B, settings.ColBreaks, 1048575);
            return stream.ToArray();
        }

        private static byte[] BuildHeaderFooterPayload(PrintSettings settings)
        {
            using var stream = new MemoryStream();
            ushort flags = 0x0C;
            stream.Write(BitConverter.GetBytes(flags));
            foreach (string? text in new[] { settings.Header, settings.Footer, null, null, null, null })
            {
                byte[] encoded = TableRules.NullableWideString(text);
                stream.Write(encoded, 0, encoded.Length);
            }
            return stream.ToArray();
        }

        private static void AppendBinBreaks(Stream stream, uint beginId, uint endId, IReadOnlyList<int>? breaks, int last)
        {
            if (breaks is not { Count: > 0 })
            {
                return;
            }
            byte[] begin = new byte[8];
            BitConverter.TryWriteBytes(begin.AsSpan(0, 4), (uint)breaks.Count);
            BitConverter.TryWriteBytes(begin.AsSpan(4, 4), (uint)breaks.Count);
            TableRules.WriteBrtRecord(stream, beginId, begin);
            foreach (int value in breaks)
            {
                byte[] payload = new byte[20];
                BitConverter.TryWriteBytes(payload.AsSpan(0, 4), (uint)value);
                BitConverter.TryWriteBytes(payload.AsSpan(4, 4), 0u);
                BitConverter.TryWriteBytes(payload.AsSpan(8, 4), (uint)last);
                BitConverter.TryWriteBytes(payload.AsSpan(12, 4), 1u);
                BitConverter.TryWriteBytes(payload.AsSpan(16, 4), 0u);
                TableRules.WriteBrtRecord(stream, 0x18C, payload);
            }
            TableRules.WriteBrtRecord(stream, endId, Array.Empty<byte>());
        }

        public static byte[] BuildArea3dTokens(int xti, int firstRow, int lastRow, int firstColumn, int lastColumn)
        {
            byte[] tokens = new byte[15];
            tokens[0] = 0x3B;
            BitConverter.TryWriteBytes(tokens.AsSpan(1, 2), (ushort)xti);
            BitConverter.TryWriteBytes(tokens.AsSpan(3, 4), (uint)firstRow);
            BitConverter.TryWriteBytes(tokens.AsSpan(7, 4), (uint)lastRow);
            BitConverter.TryWriteBytes(tokens.AsSpan(11, 2), (ushort)firstColumn);
            BitConverter.TryWriteBytes(tokens.AsSpan(13, 2), (ushort)lastColumn);
            return tokens;
        }

        public static byte[] BuildCell3dTokens(int xti, int row, int column)
        {
            byte[] tokens = new byte[9];
            tokens[0] = 0x3A;
            BitConverter.TryWriteBytes(tokens.AsSpan(1, 2), (ushort)xti);
            BitConverter.TryWriteBytes(tokens.AsSpan(3, 4), (uint)row);
            BitConverter.TryWriteBytes(tokens.AsSpan(7, 2), (ushort)column);
            return tokens;
        }

        public static byte[] BuildPrintAreaTokens(string printArea, int xti)
        {
            var tokens = new List<byte>();
            string[] parts = printArea.Split(',');
            for (int i = 0; i < parts.Length; i++)
            {
                string part = parts[i];
                var bounds = A1Reference.ParseRangeBounds(part);
                byte[] token = part.Contains(':')
                    ? BuildArea3dTokens(xti, bounds.FirstRow, bounds.LastRow, bounds.FirstColumn, bounds.LastColumn)
                    : BuildCell3dTokens(xti, bounds.FirstRow, bounds.FirstColumn);
                tokens.AddRange(token);
                if (i > 0)
                {
                    tokens.Add(0x10); // PtgUnion
                }
            }
            return tokens.ToArray();
        }

        public static byte[] BuildPrintTitlesTokens(PrintSettings settings, int xti)
        {
            var tokens = new List<byte>();
            if (settings.RepeatRows is not null)
            {
                int colon = settings.RepeatRows.IndexOf(':');
                int first = int.Parse(settings.RepeatRows[..colon], CultureInfo.InvariantCulture) - 1;
                int last = int.Parse(settings.RepeatRows[(colon + 1)..], CultureInfo.InvariantCulture) - 1;
                tokens.AddRange(BuildArea3dTokens(xti, first, last, 0, 16383));
            }
            if (settings.RepeatColumns is not null)
            {
                int colon = settings.RepeatColumns.IndexOf(':');
                int first = UpdaterXmlUtils.ColumnFromLetters(settings.RepeatColumns[..colon]);
                int last = UpdaterXmlUtils.ColumnFromLetters(settings.RepeatColumns[(colon + 1)..]);
                if (tokens.Count > 0)
                {
                    // The union token follows the second reference.
                    tokens.AddRange(BuildArea3dTokens(xti, 0, 1048575, first, last));
                    tokens.Add(0x10);
                }
                else
                {
                    tokens.AddRange(BuildArea3dTokens(xti, 0, 1048575, first, last));
                }
            }
            return tokens.ToArray();
        }

        public static byte[] BuildXlsbExternalsBlock(IReadOnlyList<int> xtiSheets)
        {
            using var stream = new MemoryStream();
            TableRules.WriteBrtRecord(stream, 0x161, Array.Empty<byte>());
            TableRules.WriteBrtRecord(stream, 0x165, Array.Empty<byte>());
            byte[] payload = new byte[4 + xtiSheets.Count * 12];
            BitConverter.TryWriteBytes(payload.AsSpan(0, 4), (uint)xtiSheets.Count);
            for (int i = 0; i < xtiSheets.Count; i++)
            {
                int sheet = xtiSheets[i];
                BitConverter.TryWriteBytes(payload.AsSpan(4 + i * 12, 4), 0u);
                BitConverter.TryWriteBytes(payload.AsSpan(8 + i * 12, 4), (uint)sheet);
                BitConverter.TryWriteBytes(payload.AsSpan(12 + i * 12, 4), (uint)sheet);
            }
            TableRules.WriteBrtRecord(stream, 0x16A, payload);
            TableRules.WriteBrtRecord(stream, 0x162, Array.Empty<byte>());
            return stream.ToArray();
        }

        public static byte[] BuildXlsbNameRecord(uint flags, int scopeSheet, string name, byte[] tokens)
        {
            using var payload = new MemoryStream();
            payload.Write(BitConverter.GetBytes(flags));
            payload.WriteByte(0); // key
            payload.Write(BitConverter.GetBytes((uint)scopeSheet));
            byte[] wideName = TableRules.NullableWideString(name);
            payload.Write(wideName, 0, wideName.Length);
            payload.Write(BitConverter.GetBytes((uint)tokens.Length));
            payload.Write(tokens, 0, tokens.Length);
            payload.Write(BitConverter.GetBytes(0u)); // extra data length
            payload.Write(BitConverter.GetBytes(0xFFFFFFFFu)); // no comment
            using var stream = new MemoryStream();
            TableRules.WriteBrtRecord(stream, 0x27, payload.ToArray());
            return stream.ToArray();
        }
    }
}
