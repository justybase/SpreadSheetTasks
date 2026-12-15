using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks
{
    /// <summary>
    /// The font of one rich-text run. Mirrors openpyxl/xlspy's <c>InlineFont</c>:
    /// name, bold, italic, underline, strike, size, color, vertical alignment,
    /// family, charset, scheme and the outline/shadow/condense/extend flags.
    /// </summary>
    public sealed record InlineFont
    {
        private static readonly HashSet<string> RichUnderlines =
            new(StringComparer.Ordinal) { "single", "double", "singleAccounting", "doubleAccounting" };
        private static readonly HashSet<string> RichVertAligns =
            new(StringComparer.Ordinal) { "superscript", "subscript", "baseline" };

        private double? _size;
        private string? _underline;
        private string? _vertAlign;
        private int? _charset;
        private int? _family;
        private string? _scheme;

        /// <summary>Font name (<c>rFont</c> in SpreadsheetML).</summary>
        public string? Name { get; init; }

        public bool? Bold { get; init; }
        public bool? Italic { get; init; }

        /// <summary>Underline style: <c>single</c>, <c>double</c>, <c>singleAccounting</c> or <c>doubleAccounting</c>.</summary>
        public string? Underline
        {
            get => _underline;
            init
            {
                if (value is not null && !RichUnderlines.Contains(value))
                    throw new ArgumentException($"u must be one of {string.Join(", ", RichUnderlines)}; got '{value}'.", nameof(Underline));
                _underline = value;
            }
        }

        public bool? Strike { get; init; }

        /// <summary>Font size in points (1..409).</summary>
        public double? Size
        {
            get => _size;
            init
            {
                if (value is not null && (double.IsNaN(value.Value) || value < 1 || value > 409))
                    throw new ArgumentOutOfRangeException(nameof(Size), value, "sz must be a font size between 1 and 409 points.");
                _size = value;
            }
        }

        public Color? Color { get; init; }

        /// <summary>Baseline: <c>superscript</c>, <c>subscript</c> or <c>baseline</c>.</summary>
        public string? VertAlign
        {
            get => _vertAlign;
            init
            {
                if (value is not null && !RichVertAligns.Contains(value))
                    throw new ArgumentException($"vertAlign must be one of {string.Join(", ", RichVertAligns)}.", nameof(VertAlign));
                _vertAlign = value;
            }
        }

        public int? Family
        {
            get => _family;
            init
            {
                if (value is < 0 or > 14)
                    throw new ArgumentOutOfRangeException(nameof(Family), value, "family must be 0..14.");
                _family = value;
            }
        }

        public int? Charset
        {
            get => _charset;
            init
            {
                if (value is < 0 or > 255)
                    throw new ArgumentOutOfRangeException(nameof(Charset), value, "charset must be 0..255.");
                _charset = value;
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

        public InlineFont()
        {
        }

        public InlineFont(string? name = null, double? size = null, bool? bold = null, bool? italic = null,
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

    /// <summary>A rich-text run: <see cref="Text"/> rendered with <see cref="Font"/>.</summary>
    public sealed record TextBlock
    {
        public InlineFont Font { get; }
        public string Text { get; }

        public TextBlock(InlineFont font, string text)
        {
            Font = font ?? throw new ArgumentNullException(nameof(font));
            Text = text ?? throw new ArgumentNullException(nameof(text));
        }

        public override string ToString() => Text;
    }

    /// <summary>
    /// A cell value made of plain strings and <see cref="TextBlock"/> runs, mirroring
    /// openpyxl/xlspy's <c>CellRichText</c>. <see cref="ToString"/> returns the plain text.
    /// Both writers emit the runs (XLSX as <c>&lt;r&gt;</c> runs, XLSB as a rich
    /// shared-string record); readers return the concatenated plain text.
    /// </summary>
    public sealed class CellRichText : IReadOnlyList<object>
    {
        private readonly List<object> _parts = new();

        public CellRichText(params object[] parts)
        {
            ArgumentNullException.ThrowIfNull(parts);
            foreach (object part in parts)
                AddPart(part);
        }

        public CellRichText(IEnumerable<object> parts)
        {
            ArgumentNullException.ThrowIfNull(parts);
            foreach (object part in parts)
                AddPart(part);
        }

        public int Count => _parts.Count;

        public object this[int index] => _parts[index];

        /// <summary>Adds a plain string part and returns this container for chaining.</summary>
        public CellRichText Append(string part)
        {
            ArgumentNullException.ThrowIfNull(part);
            _parts.Add(part);
            return this;
        }

        /// <summary>Adds a formatted run and returns this container for chaining.</summary>
        public CellRichText Append(TextBlock part)
        {
            ArgumentNullException.ThrowIfNull(part);
            _parts.Add(part);
            return this;
        }

        /// <summary>Adds several parts (strings or <see cref="TextBlock"/>s).</summary>
        public CellRichText Extend(IEnumerable<object> parts)
        {
            ArgumentNullException.ThrowIfNull(parts);
            foreach (object part in parts)
                AddPart(part);
            return this;
        }

        private void AddPart(object part)
        {
            if (part is null)
                throw new ArgumentNullException(nameof(part));
            if (part is not (string or TextBlock))
                throw new ArgumentException("CellRichText parts must be string or TextBlock.", nameof(part));
            _parts.Add(part);
        }

        /// <summary>The concatenated plain text of every part.</summary>
        public override string ToString()
        {
            var builder = new StringBuilder();
            foreach (object part in _parts)
                builder.Append(part is TextBlock block ? block.Text : (string)part);
            return builder.ToString();
        }

        /// <summary>The parts as plain strings, without their formatting.</summary>
        public List<string> AsList()
        {
            var result = new List<string>(_parts.Count);
            foreach (object part in _parts)
                result.Add(part is TextBlock block ? block.Text : (string)part);
            return result;
        }

        /// <summary>
        /// The SpreadsheetML <c>&lt;r&gt;</c> runs for an <c>&lt;si&gt;</c> or
        /// <c>&lt;is&gt;</c> element (empty parts are skipped; empty text yields <c>&lt;t/&gt;</c>).
        /// </summary>
        public string RunsXml(string prefix = "") => RichTextXml.RunsXml(this, prefix);

        public IEnumerator<object> GetEnumerator() => _parts.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    internal static class RichTextXml
    {
        private static readonly Regex XstringSpecial = new(
            "[\\x00-\\x08\\x0B-\\x1F\\uFFFE\\uFFFF]|_(?=x[0-9A-Fa-f]{4}_)",
            RegexOptions.CultureInvariant);

        /// <summary>
        /// Escapes text for SpreadsheetML (ST_Xstring): control characters and literal
        /// <c>_xHHHH_</c> sequences use Excel's <c>_xHHHH_</c> escapes, then XML specials
        /// are entity-escaped.
        /// </summary>
        internal static string EscapeText(string value)
        {
            if (value.Length == 0)
                return string.Empty;
            if (XstringSpecial.IsMatch(value))
            {
                value = XstringSpecial.Replace(value, match =>
                {
                    if (match.Value == "_")
                        return "_x005F_";
                    return $"_x{(int)match.Value[0]:X4}_";
                });
            }
            if (value.IndexOfAny(['&', '<', '>', '"', '\'']) < 0)
                return value;
            return value
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\"", "&quot;")
                .Replace("'", "&apos;");
        }

        private static bool NeedsPreserveSpace(string text)
            => text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]));

        internal static string RunPropertiesXml(InlineFont font, string prefix = "")
        {
            var parts = new StringBuilder();
            string open = prefix.Length == 0 ? "<" : "<" + prefix;

            void Flag(string name, bool? value)
            {
                if (value == true)
                    parts.Append(open).Append(name).Append("/>");
            }

            Flag("b", font.Bold);
            Flag("i", font.Italic);
            Flag("strike", font.Strike);
            Flag("condense", font.Condense);
            Flag("extend", font.Extend);
            Flag("outline", font.Outline);
            Flag("shadow", font.Shadow);
            if (font.Underline is not null)
            {
                parts.Append(open).Append("u");
                if (font.Underline != "single")
                    parts.Append(" val=\"").Append(StyleXml.EscapeAttribute(font.Underline)).Append('"');
                parts.Append("/>");
            }
            if (font.VertAlign is not null)
                parts.Append(open).Append("vertAlign val=\"").Append(StyleXml.EscapeAttribute(font.VertAlign)).Append("\"/>");
            if (font.Size is not null)
                parts.Append(open).Append("sz val=\"").Append(Color.FormatNumber(font.Size.Value)).Append("\"/>");
            if (font.Color is not null)
                parts.Append(open).Append("color ").Append(StyleXml.ColorAttributes(font.Color)).Append("/>");
            if (font.Name is not null)
                parts.Append(open).Append("rFont val=\"").Append(StyleXml.EscapeAttribute(font.Name)).Append("\"/>");
            if (font.Family is not null)
                parts.Append(open).Append("family val=\"").Append(font.Family.Value.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
            if (font.Charset is not null)
                parts.Append(open).Append("charset val=\"").Append(font.Charset.Value.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
            if (font.Scheme is not null)
                parts.Append(open).Append("scheme val=\"").Append(StyleXml.EscapeAttribute(font.Scheme)).Append("\"/>");

            if (parts.Length == 0)
                return string.Empty;
            string close = prefix.Length == 0 ? "</rPr>" : "</" + prefix + "rPr>";
            return (prefix.Length == 0 ? "<rPr>" : "<" + prefix + "rPr>") + parts + close;
        }

        internal static string RunsXml(CellRichText rich, string prefix = "")
        {
            var builder = new StringBuilder();
            string open = prefix.Length == 0 ? "<" : "<" + prefix;
            foreach (object part in rich)
            {
                string text;
                string fontXml;
                if (part is TextBlock block)
                {
                    text = block.Text;
                    fontXml = RunPropertiesXml(block.Font, prefix);
                }
                else
                {
                    text = (string)part;
                    fontXml = string.Empty;
                }
                if (text.Length == 0)
                    continue;

                builder.Append(open).Append("r>")
                    .Append(fontXml)
                    .Append(open).Append("t");
                if (NeedsPreserveSpace(text))
                    builder.Append(" xml:space=\"preserve\"");
                builder.Append('>')
                    .Append(EscapeText(text))
                    .Append("</").Append(prefix).Append("t></").Append(prefix).Append("r>");
            }
            if (builder.Length == 0)
                return $"{open}t/>";
            return builder.ToString();
        }
    }

    /// <summary>One shared-string table entry: plain text or a rich-text item.</summary>
    internal sealed class SharedStringEntry
    {
        public string Text { get; init; } = string.Empty;
        /// <summary>XLSX rich runs XML (inner XML of <c>&lt;si&gt;</c>).</summary>
        public string? RichRunsXml { get; init; }
        /// <summary>XLSB rich Str payload for BrtSSTItem.</summary>
        public byte[]? RichBinPayload { get; init; }
        public bool IsRich => RichRunsXml is not null || RichBinPayload is not null;
    }

    /// <summary>
    /// Shared-string table shared by the XLSX and XLSB writers. Plain strings and rich
    /// items share one index space and insertion order; rich items never collide with
    /// the same text stored plain.
    /// </summary>
    internal sealed class SharedStringTable
    {
        private readonly List<SharedStringEntry> _entries = new();
        private readonly Dictionary<string, int> _plain = new(StringComparer.Ordinal);
        private readonly Dictionary<string, int> _rich = new(StringComparer.Ordinal);

        public IReadOnlyList<SharedStringEntry> Entries => _entries;
        public int Count => _entries.Count;
        public int TotalReferences { get; private set; }
        public bool HasRich { get; private set; }

        public int GetOrAddPlain(string text)
        {
            if (!_plain.TryGetValue(text, out int index))
            {
                index = _entries.Count;
                _plain[text] = index;
                _entries.Add(new SharedStringEntry { Text = text });
            }
            TotalReferences++;
            return index;
        }

        public int GetOrAddRich(string key, SharedStringEntry entry)
        {
            if (!_rich.TryGetValue(key, out int index))
            {
                index = _entries.Count;
                _rich[key] = index;
                _entries.Add(entry);
                HasRich = true;
            }
            TotalReferences++;
            return index;
        }
    }
}
