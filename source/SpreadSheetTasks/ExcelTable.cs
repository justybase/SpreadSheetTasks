using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks
{
    /// <summary>
    /// An Excel table (ListObject) bound to a rectangular range, mirroring
    /// xlspy's <c>ExcelTable</c>. The range must have a header row whose cells
    /// match the column names (when <see cref="HeaderRow"/> is true); table
    /// names must be unique in the workbook and may not read as a cell
    /// reference (<c>T1</c>, <c>AB12</c>), because Excel refuses such files.
    /// </summary>
    /// <remarks>
    /// Supported by both <see cref="XlsxWriter"/> and <see cref="XlsbWriter"/>
    /// through <see cref="SheetOptions.Tables"/>. A totals row uses the last
    /// row of the range and maps each cell to a totals function (text is a
    /// label, a number is <c>sum</c>, a formula is <c>custom</c>). XLSB
    /// custom totals formulas need the BIFF12 formula compiler (planned) and
    /// are refused with <see cref="UnsupportedFeatureException"/> for now.
    /// </remarks>
    public sealed class ExcelTable
    {
        private static readonly Regex NamePattern = new(
            @"^[A-Za-z_][A-Za-z0-9_.]*\z", RegexOptions.CultureInvariant);

        private static readonly Regex A1NamePattern = new(
            @"^([A-Za-z]{1,3})([0-9]+)\z", RegexOptions.CultureInvariant);

        private static readonly Regex R1C1NamePattern = new(
            @"^(?:[Rr][0-9]*[Cc][0-9]*|[Rr][0-9]*|[Cc][0-9]*)\z", RegexOptions.CultureInvariant);

        internal static readonly string[] TotalsFunctionNames =
        [
            "average", "count", "countNums", "custom", "label", "max",
            "min", "none", "stdDev", "sum", "var",
        ];

        internal static readonly HashSet<string> TotalsFunctionNameSet =
            new(TotalsFunctionNames, StringComparer.Ordinal);

        private readonly string[]? _columns;
        private readonly string?[]? _totalsRowFunctions;

        /// <summary>Creates a table description bound to an A1 range.</summary>
        /// <param name="displayName">Unique table name; letters, digits, underscores and dots, starting with a letter or underscore.</param>
        /// <param name="reference">A1 range such as <c>"A1:C10"</c>.</param>
        /// <param name="columns">Optional column names; must match the header cells (ignoring case).</param>
        /// <param name="headerRow">Whether the first row of the range is a header row.</param>
        /// <param name="totalsRow">Whether the last row of the range is a totals row.</param>
        /// <param name="styleName">Built-in or custom table style name.</param>
        /// <param name="showFirstColumn">Emphasize the first column.</param>
        /// <param name="showLastColumn">Emphasize the last column.</param>
        /// <param name="showRowStripes">Show banded rows.</param>
        /// <param name="showColumnStripes">Show banded columns.</param>
        /// <param name="totalsRowFunctions">Optional per-column totals functions (<c>none</c>, <c>average</c>, <c>count</c>, <c>countNums</c>, <c>max</c>, <c>min</c>, <c>sum</c>, <c>stdDev</c>, <c>var</c>, <c>custom</c>, <c>label</c> or <c>null</c> to infer from the cell).</param>
        public ExcelTable(
            string displayName,
            string reference,
            IReadOnlyList<string>? columns = null,
            bool headerRow = true,
            bool totalsRow = false,
            string styleName = "TableStyleMedium9",
            bool showFirstColumn = false,
            bool showLastColumn = false,
            bool showRowStripes = true,
            bool showColumnStripes = false,
            IReadOnlyList<string?>? totalsRowFunctions = null)
        {
            ArgumentNullException.ThrowIfNull(displayName);
            ArgumentNullException.ThrowIfNull(reference);
            ArgumentNullException.ThrowIfNull(styleName);
            if (!NamePattern.IsMatch(displayName))
            {
                throw new ArgumentException($"invalid table display name '{displayName}'", nameof(displayName));
            }
            if (IsReferenceLike(displayName))
            {
                throw new ArgumentException(
                    $"invalid table display name '{displayName}': it reads as a cell reference, which Excel refuses",
                    nameof(displayName));
            }

            TableBounds bounds = TableBounds.Parse(reference);
            DisplayName = displayName;
            Ref = reference;
            Bounds = bounds;
            HeaderRow = headerRow;
            TotalsRow = totalsRow;
            StyleName = styleName;
            ShowFirstColumn = showFirstColumn;
            ShowLastColumn = showLastColumn;
            ShowRowStripes = showRowStripes;
            ShowColumnStripes = showColumnStripes;

            if (columns is not null)
            {
                _columns = new string[columns.Count];
                for (int i = 0; i < columns.Count; i++)
                {
                    string? column = columns[i];
                    if (column is null)
                    {
                        throw new ArgumentException("columns must be a list of strings or None", nameof(columns));
                    }
                    _columns[i] = column;
                }
                if (headerRow && _columns.Length != bounds.Width)
                {
                    throw new ArgumentException("len(columns) must match the table ref width", nameof(columns));
                }
            }

            if (totalsRow)
            {
                int rows = bounds.LastRow - bounds.FirstRow + 1;
                if (rows <= (headerRow ? 1 : 0) + 1)
                {
                    throw new ArgumentException(
                        $"table '{displayName}': a totals row needs at least one data row",
                        nameof(totalsRow));
                }
            }

            if (totalsRowFunctions is not null)
            {
                if (!totalsRow)
                {
                    throw new ArgumentException("totals_row_functions needs totals_row=True", nameof(totalsRowFunctions));
                }
                if (totalsRowFunctions.Count != bounds.Width)
                {
                    throw new ArgumentException(
                        "len(totals_row_functions) must match the table ref width",
                        nameof(totalsRowFunctions));
                }
                _totalsRowFunctions = new string?[totalsRowFunctions.Count];
                for (int i = 0; i < totalsRowFunctions.Count; i++)
                {
                    string? function = totalsRowFunctions[i];
                    if (function is not null && !TotalsFunctionNameSet.Contains(function))
                    {
                        throw new ArgumentException(
                            $"invalid totals function '{function}'; expected one of {string.Join(", ", TotalsFunctionNames)} or None",
                            nameof(totalsRowFunctions));
                    }
                    _totalsRowFunctions[i] = function;
                }
            }
        }

        /// <summary>Table name, written as both <c>name</c> and <c>displayName</c>.</summary>
        public string DisplayName { get; }

        /// <summary>A1 range the table covers.</summary>
        public string Ref { get; }

        /// <summary>Explicit column names, or <c>null</c> to take them from the header cells.</summary>
        public IReadOnlyList<string>? Columns => _columns;

        public bool HeaderRow { get; }
        public bool TotalsRow { get; }
        public string StyleName { get; }
        public bool ShowFirstColumn { get; }
        public bool ShowLastColumn { get; }
        public bool ShowRowStripes { get; }
        public bool ShowColumnStripes { get; }

        /// <summary>Explicit totals-row functions, or <c>null</c> to infer them from the cells.</summary>
        public IReadOnlyList<string?>? TotalsRowFunctions => _totalsRowFunctions;

        internal TableBounds Bounds { get; }

        private static bool IsReferenceLike(string name)
        {
            Match match = A1NamePattern.Match(name);
            if (match.Success)
            {
                long column = 0;
                foreach (char c in match.Groups[1].Value)
                {
                    column = column * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
                }
                if (long.TryParse(match.Groups[2].Value, NumberStyles.None, CultureInfo.InvariantCulture, out long row)
                    && column <= 16_384 && row >= 1 && row <= 1_048_576)
                {
                    return true;
                }
            }
            return R1C1NamePattern.IsMatch(name);
        }
    }

    internal readonly record struct TableBounds(int FirstRow, int FirstColumn, int LastRow, int LastColumn)
    {
        public int Width => LastColumn - FirstColumn + 1;

        public string CanonicalRef =>
            $"{UpdaterXmlUtils.ColumnToLetters(FirstColumn)}{FirstRow + 1}:{UpdaterXmlUtils.ColumnToLetters(LastColumn)}{LastRow + 1}";

        public static TableBounds Parse(string reference)
        {
            var bounds = A1Reference.ParseRangeBounds(reference);
            return new TableBounds(bounds.FirstRow, bounds.FirstColumn, bounds.LastRow, bounds.LastColumn);
        }
    }

    /// <summary>Per-sheet table bookkeeping shared by both writers while rows stream past.</summary>
    internal sealed class TableWriteState
    {
        public TableWriteState(ExcelTable table, int id)
        {
            Table = table;
            Id = id;
            Bounds = table.Bounds;
        }

        public ExcelTable Table { get; }
        public int Id { get; }
        public TableBounds Bounds { get; }
        public string[]? ColumnNames { get; private set; }
        public object?[]? TotalsCells { get; private set; }

        public void CaptureRow(int absoluteRow, int startingColumn, int columnCount, Func<int, object?> getValue)
        {
            if (Table.HeaderRow && Bounds.FirstRow == absoluteRow)
            {
                object?[] cells = TableRules.SliceRow(Bounds, startingColumn, columnCount, getValue);
                ColumnNames = TableRules.TableColumnNames(Table, cells);
            }

            if (Table.TotalsRow && Bounds.LastRow == absoluteRow)
            {
                object?[] cells = TableRules.SliceRow(Bounds, startingColumn, columnCount, getValue);
                for (int i = 0; i < cells.Length; i++)
                {
                    cells[i] = TableRules.UnwrapCell(cells[i]);
                }
                TotalsCells = cells;
            }
        }

        public string[] ResolveColumnNames()
            => ColumnNames ?? TableRules.TableColumnNames(Table, null);

        public (string Function, string? Label, string? Formula)[] ResolveTotalsChoices()
        {
            int width = Bounds.Width;
            var result = new (string Function, string? Label, string? Formula)[width];
            for (int i = 0; i < width; i++)
            {
                object? cell = Table.TotalsRow && TotalsCells is not null && i < TotalsCells.Length
                    ? TotalsCells[i]
                    : null;
                string? chosen = Table.TotalsRowFunctions is not null && i < Table.TotalsRowFunctions.Count
                    ? Table.TotalsRowFunctions[i]
                    : null;
                result[i] = TableRules.TotalsChoice(cell, chosen);
            }
            return result;
        }
    }

    internal static class TableRules
    {
        private static readonly Regex XstringSpecial = new(
            "[\\x00-\\x08\\x0B-\\x1F\\uFFFE\\uFFFF]|_(?=x[0-9A-Fa-f]{4}_)",
            RegexOptions.CultureInvariant);

        public static object? UnwrapCell(object? value)
        {
            while (true)
            {
                if (value is null or DBNull)
                {
                    return null;
                }
                if (value is StyledCell styled)
                {
                    value = styled.Value;
                    continue;
                }
                if (value is FormattedCell formatted)
                {
                    value = formatted.Value;
                    continue;
                }
                return value;
            }
        }

        public static object?[] SliceRow(TableBounds bounds, int startingColumn, int columnCount, Func<int, object?> getValue)
        {
            var cells = new object?[bounds.Width];
            for (int i = 0; i < cells.Length; i++)
            {
                int absoluteColumn = bounds.FirstColumn + i;
                int relative = absoluteColumn - startingColumn;
                cells[i] = relative >= 0 && relative < columnCount ? getValue(relative) : null;
            }
            return cells;
        }

        /// <summary>Column names for <paramref name="table"/>, checked against its header cells.</summary>
        public static string[] TableColumnNames(ExcelTable table, object?[]? headerCells)
        {
            TableBounds bounds = table.Bounds;
            int width = bounds.Width;
            if (!table.HeaderRow)
            {
                if (table.Columns is not null)
                {
                    return table.Columns.ToArray();
                }
                return Enumerable.Range(1, width).Select(i => $"Column{i}").ToArray();
            }

            var names = new List<string>(width);
            for (int offset = 0; offset < width; offset++)
            {
                int column = bounds.FirstColumn + offset;
                string cellRef = $"{UpdaterXmlUtils.ColumnToLetters(column)}{bounds.FirstRow + 1}";
                object? raw = headerCells is not null && offset < headerCells.Length ? headerCells[offset] : null;
                object? cell = UnwrapCell(raw);
                if (cell is Hyperlink link)
                {
                    cell = link.Text;
                }
                if (cell is not string text || text.Length == 0)
                {
                    throw new ArgumentException(
                        $"table '{table.DisplayName}': header cell {cellRef} must hold text " +
                        $"(found {FormatValue(cell)}); Excel requires a text header for every table column");
                }

                string name;
                if (table.Columns is not null)
                {
                    name = table.Columns[offset];
                    if (!string.Equals(name, text, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new ArgumentException(
                            $"table '{table.DisplayName}': column name '{name}' does not match " +
                            $"header cell {cellRef} ({text}); Excel requires them to be equal");
                    }
                }
                else
                {
                    name = text;
                }
                names.Add(name);
            }

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string name in names)
            {
                if (!seen.Add(name))
                {
                    throw new ArgumentException(
                        $"table '{table.DisplayName}': duplicate column name '{name}'; " +
                        "Excel requires unique table column names");
                }
            }
            return names.ToArray();
        }

        private static string FormatValue(object? value)
            => value switch
            {
                null => "None",
                string text => $"'{text}'",
                _ => value.ToString() ?? string.Empty,
            };

        public static (string Function, string? Label, string? Formula) TotalsChoice(object? cell, string? chosen)
        {
            cell = UnwrapCell(cell);
            if (chosen is null)
            {
                string function = TotalsFunction(cell);
                if (function == "custom")
                {
                    return ("custom", null, TotalsFormula(cell));
                }
                if (function == "sum")
                {
                    return ("sum", null, null);
                }
                string? label = TotalsLabel(cell);
                return (label is not null ? "label" : "none", label, null);
            }

            if (chosen == "label")
            {
                string? label = TotalsLabel(cell);
                if (label is null && !IsEmptyCell(cell))
                {
                    throw new ArgumentException("a label totals cell must hold text");
                }
                return ("label", label, null);
            }
            if (chosen == "none")
            {
                string? label = TotalsLabel(cell);
                if (label is null && !IsEmptyCell(cell))
                {
                    throw new ArgumentException("a none totals cell must hold text or be empty");
                }
                return ("none", label, null);
            }
            if (chosen == "custom")
            {
                string? formula = TotalsFormula(cell);
                if (formula is null)
                {
                    throw new ArgumentException("a custom totals cell must hold a formula");
                }
                return ("custom", null, formula);
            }
            if (TotalsFormula(cell) is not null)
            {
                throw new ArgumentException($"a {chosen} totals cell cannot hold a formula");
            }
            return (chosen, null, null);
        }

        private static bool IsEmptyCell(object? cell) => cell is null || (cell is string text && text.Length == 0);

        private static string TotalsFunction(object? cell)
        {
            switch (cell)
            {
                case null:
                    return "none";
                case Formula:
                    return "custom";
                case string text when text.StartsWith("=", StringComparison.Ordinal):
                    return "custom";
                case string:
                    return "none";
                case CellRichText:
                case Hyperlink:
                    return "none";
                default:
                    return "sum";
            }
        }

        private static string? TotalsLabel(object? cell)
        {
            return cell switch
            {
                Hyperlink link => link.Text,
                CellRichText rich => rich.ToString(),
                string text when text.Length > 0 && !text.StartsWith("=", StringComparison.Ordinal) => text,
                _ => null,
            };
        }

        private static string? TotalsFormula(object? cell)
        {
            if (cell is Formula formula)
            {
                return NormalizeFormula(formula.Text);
            }
            if (cell is string text && text.StartsWith("=", StringComparison.Ordinal))
            {
                return text[1..].TrimStart();
            }
            return null;
        }

        private static string NormalizeFormula(string text)
        {
            string body = text.Trim();
            if (body.StartsWith("=", StringComparison.Ordinal))
            {
                body = body[1..].TrimStart();
            }
            return body;
        }

        /// <summary>True when <paramref name="bounds"/> equals a table's full range.</summary>
        public static bool IsTableRange(IEnumerable<TableWriteState>? tables, int firstColumn, int firstRow, int lastColumn, int lastRow)
        {
            if (tables is null)
            {
                return false;
            }
            foreach (TableWriteState state in tables)
            {
                TableBounds b = state.Bounds;
                if (b.FirstColumn == firstColumn && b.FirstRow == firstRow
                    && b.LastColumn == lastColumn && b.LastRow == lastRow)
                {
                    return true;
                }
            }
            return false;
        }

        public static string BuildTableXml(
            ExcelTable table,
            int tableId,
            string[] names,
            (string Function, string? Label, string? Formula)[] totals)
        {
            TableBounds bounds = table.Bounds;
            string refText = bounds.CanonicalRef;
            int filterLastRow = table.TotalsRow ? bounds.LastRow - 1 : bounds.LastRow;
            string filterRef =
                $"{UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)}{bounds.FirstRow + 1}:" +
                $"{UpdaterXmlUtils.ColumnToLetters(bounds.LastColumn)}{filterLastRow + 1}";
            string name = XstringEscape(EscapeAttrBasic(table.DisplayName));
            var builder = new StringBuilder();
            builder.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            builder.Append("<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"");
            builder.Append(tableId.ToString(CultureInfo.InvariantCulture));
            builder.Append("\" name=\"").Append(name).Append("\" displayName=\"").Append(name);
            builder.Append("\" ref=\"").Append(refText).Append('"');
            if (table.TotalsRow)
            {
                builder.Append(" totalsRowCount=\"1\" totalsRowShown=\"1\"");
            }
            builder.Append(" headerRowCount=\"").Append(table.HeaderRow ? "1" : "0").Append("\">");
            if (table.HeaderRow)
            {
                builder.Append("<autoFilter ref=\"").Append(filterRef).Append("\"/>");
            }
            builder.Append("<tableColumns count=\"").Append(names.Length.ToString(CultureInfo.InvariantCulture)).Append("\">");
            for (int index = 0; index < names.Length; index++)
            {
                builder.Append("<tableColumn id=\"").Append((index + 1).ToString(CultureInfo.InvariantCulture));
                builder.Append("\" name=\"").Append(XstringEscape(EscapeAttrWithNewlines(names[index]))).Append('"');
                string? child = null;
                if (table.TotalsRow)
                {
                    var choice = totals[index];
                    if (choice.Function == "custom")
                    {
                        builder.Append(" totalsRowFunction=\"custom\"");
                        child = $"<totalsRowFormula>{EscapeXmlBasic(choice.Formula ?? string.Empty)}</totalsRowFormula>";
                    }
                    else if (choice.Function is "label" or "none")
                    {
                        if (choice.Label is not null)
                        {
                            builder.Append(" totalsRowLabel=\"").Append(EscapeAttrWithNewlines(choice.Label)).Append('"');
                        }
                    }
                    else
                    {
                        builder.Append(" totalsRowFunction=\"").Append(choice.Function).Append('"');
                    }
                }
                if (child is not null)
                {
                    builder.Append('>').Append(child).Append("</tableColumn>");
                }
                else
                {
                    builder.Append("/>");
                }
            }
            builder.Append("</tableColumns><tableStyleInfo name=\"");
            builder.Append(EscapeAttrBasic(table.StyleName));
            builder.Append("\" showFirstColumn=\"").Append(table.ShowFirstColumn ? "1" : "0");
            builder.Append("\" showLastColumn=\"").Append(table.ShowLastColumn ? "1" : "0");
            builder.Append("\" showRowStripes=\"").Append(table.ShowRowStripes ? "1" : "0");
            builder.Append("\" showColumnStripes=\"").Append(table.ShowColumnStripes ? "1" : "0");
            builder.Append("\"/></table>");
            return builder.ToString();
        }

        public static string XstringEscape(string text)
        {
            if (!text.Contains("_x", StringComparison.Ordinal) && text.All(c => c >= 0x20 && c != 0x7F && c != '\uFFFE' && c != '\uFFFF'))
            {
                return text;
            }
            if (!XstringSpecial.IsMatch(text))
            {
                return text;
            }
            return XstringSpecial.Replace(text, match =>
                match.Value == "_"
                    ? "_x005F_"
                    : $"_x{(int)match.Value[0]:X4}_");
        }

        private static string EscapeXmlBasic(string value)
            => value
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;");

        private static string EscapeAttrBasic(string value)
            => EscapeXmlBasic(value).Replace("\"", "&quot;");

        private static string EscapeAttrWithNewlines(string value)
            => EscapeXmlBasic(value)
                .Replace("\"", "&quot;")
                .Replace("\n", "&#10;")
                .Replace("\t", "&#9;");

        public static byte[] Acuid(string key)
        {
            Guid namespaceId = new("6f1c2a52-7b1e-4f0b-9a7e-58a3c1d0b6e4");
            Guid guid = Uuid5(namespaceId, key);
            byte[] payload = [1, 0, 2, 0x10, 0, 0x80];
            byte[] guidBytes = guid.ToByteArray();
            using var stream = new MemoryStream();
            WriteBrtRecord(stream, 0x25, payload);
            WriteBrtRecord(stream, 0xC00, guidBytes);
            WriteBrtRecord(stream, 0x26, Array.Empty<byte>());
            return stream.ToArray();
        }

        internal static Guid Uuid5(Guid namespaceId, string name)
        {
            byte[] nsBytes = namespaceId.ToByteArray();
            // Namespace bytes in UUID big-endian order, as Python uuid.bytes.
            (nsBytes[0], nsBytes[3]) = (nsBytes[3], nsBytes[0]);
            (nsBytes[1], nsBytes[2]) = (nsBytes[2], nsBytes[1]);
            (nsBytes[4], nsBytes[5]) = (nsBytes[5], nsBytes[4]);
            (nsBytes[6], nsBytes[7]) = (nsBytes[7], nsBytes[6]);
            byte[] nameBytes = Encoding.UTF8.GetBytes(name);
            byte[] input = new byte[nsBytes.Length + nameBytes.Length];
            Buffer.BlockCopy(nsBytes, 0, input, 0, nsBytes.Length);
            Buffer.BlockCopy(nameBytes, 0, input, nsBytes.Length, nameBytes.Length);
            byte[] hash = SHA1.HashData(input);
            byte[] uuidBytes = hash[..16];
            uuidBytes[6] = (byte)((uuidBytes[6] & 0x0F) | 0x50);
            uuidBytes[8] = (byte)((uuidBytes[8] & 0x3F) | 0x80);
            // Convert big-endian UUID bytes to Guid (whose byte layout is little-endian for the first fields).
            (uuidBytes[0], uuidBytes[3]) = (uuidBytes[3], uuidBytes[0]);
            (uuidBytes[1], uuidBytes[2]) = (uuidBytes[2], uuidBytes[1]);
            (uuidBytes[4], uuidBytes[5]) = (uuidBytes[5], uuidBytes[4]);
            (uuidBytes[6], uuidBytes[7]) = (uuidBytes[7], uuidBytes[6]);
            return new Guid(uuidBytes);
        }

        public static void WriteBrtRecord(Stream stream, uint type, byte[] payload)
        {
            WriteVarint(stream, type);
            WriteVarint(stream, (uint)payload.Length);
            stream.Write(payload, 0, payload.Length);
        }

        private static void WriteVarint(Stream stream, uint value)
        {
            while (value >= 0x80)
            {
                stream.WriteByte((byte)((value & 0x7F) | 0x80));
                value >>= 7;
            }
            stream.WriteByte((byte)value);
        }

        public static byte[] NullableWideString(string? value)
        {
            if (value is null)
            {
                return BitConverter.GetBytes(0xFFFFFFFFu);
            }
            byte[] encoded = Encoding.Unicode.GetBytes(value);
            byte[] result = new byte[4 + encoded.Length];
            BitConverter.TryWriteBytes(result.AsSpan(0, 4), (uint)value.Length);
            Buffer.BlockCopy(encoded, 0, result, 4, encoded.Length);
            return result;
        }

        public static byte[] Rfx(int firstColumn, int firstRow, int lastColumn, int lastRow)
        {
            byte[] result = new byte[16];
            BitConverter.TryWriteBytes(result.AsSpan(0, 4), (uint)firstRow);
            BitConverter.TryWriteBytes(result.AsSpan(4, 4), (uint)lastRow);
            BitConverter.TryWriteBytes(result.AsSpan(8, 4), (uint)firstColumn);
            BitConverter.TryWriteBytes(result.AsSpan(12, 4), (uint)lastColumn);
            return result;
        }
    }
}
