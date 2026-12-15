using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace SpreadSheetTasks
{
    /// <summary>
    /// A classic Excel cell note, including its VML display shape. Width and
    /// height are pixels at 96 DPI (defaults 144 x 79, matching xlspy).
    /// </summary>
    public sealed class Comment
    {
        public Comment(string text, string author, double width = 144, double height = 79)
        {
            if (text is null)
            {
                throw new ArgumentNullException(nameof(text));
            }
            if (author is null)
            {
                throw new ArgumentNullException(nameof(author));
            }
            XmlTextRules.CheckXmlText(text, "comment text", nameof(text));
            if (text.Length > ExcelWriter.MaxCellTextLength)
            {
                throw new ArgumentException(
                    $"comment text exceeds Excel's {ExcelWriter.MaxCellTextLength}-character limit ({text.Length} UTF-16 code units)",
                    nameof(text));
            }
            XmlTextRules.CheckXmlText(author, "comment author", nameof(author));
            if (!double.IsFinite(width) || width <= 0)
            {
                throw new ArgumentException("width must be a positive finite number", nameof(width));
            }
            if (!double.IsFinite(height) || height <= 0)
            {
                throw new ArgumentException("height must be a positive finite number", nameof(height));
            }

            Text = text;
            Author = author;
            Width = width;
            Height = height;
        }

        public string Text { get; }
        public string Author { get; }
        public double Width { get; }
        public double Height { get; }
    }

    /// <summary>A normalized cell note reference paired with its <see cref="Comment"/>.</summary>
    internal sealed record SheetComment(string Reference, Comment Comment);

    /// <summary>Shared classic-comment XML, VML and BIFF12 binary builders.</summary>
    internal static class CommentParts
    {
        private const string CommentsNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string VmlNamespace = "urn:schemas-microsoft-com:vml";
        private const string OfficeNamespace = "urn:schemas-microsoft-com:office:office";
        private const string ExcelNamespace = "urn:schemas-microsoft-com:office:excel";

        private const uint BeginComments = 0x274;
        private const uint EndComments = 0x275;
        private const uint BeginAuthors = 0x276;
        private const uint EndAuthors = 0x277;
        private const uint AuthorRecord = 0x278;
        private const uint BeginList = 0x279;
        private const uint EndList = 0x27A;
        private const uint BeginComment = 0x27B;
        private const uint EndComment = 0x27C;
        private const uint TextRecord = 0x27D;

        private static readonly byte[] CommentNamespace =
        [
            0xC1, 0xF3, 0xA9, 0xD2, 0x5E, 0x47, 0x4B, 0x8C,
            0xA6, 0xD1, 0x7F, 0x20, 0xE9, 0x4B, 0x3C, 0x58,
        ];

        internal static string NormalizeReference(string reference)
        {
            if (reference is null)
            {
                throw new ArgumentNullException(nameof(reference));
            }
            if (reference.Contains(':', StringComparison.Ordinal))
            {
                throw new ArgumentException("a single cell reference is required", nameof(reference));
            }
            var bounds = A1Reference.ParseRangeBounds(reference);
            return UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)
                + (bounds.FirstRow + 1).ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Canonicalizes updater comment changes (null removes a note),
        /// refusing duplicates after canonicalization and notes on merged
        /// cells other than their top-left cell.
        /// </summary>
        internal static Dictionary<string, Comment?> NormalizeCommentChanges(
            IReadOnlyDictionary<string, Comment?> comments,
            IReadOnlyList<(int FirstRow, int LastRow, int FirstColumn, int LastColumn)> merges)
        {
            ArgumentNullException.ThrowIfNull(comments);
            var result = new Dictionary<string, Comment?>(StringComparer.Ordinal);
            foreach (var (key, comment) in comments)
            {
                string reference = NormalizeReference(key);
                if (!result.TryAdd(reference, comment))
                    throw new ArgumentException($"duplicate comment reference: {reference}");
                if (comment is not null)
                {
                    var bounds = A1Reference.ParseRangeBounds(reference);
                    foreach (var merge in merges)
                    {
                        bool inside = bounds.FirstRow >= merge.FirstRow && bounds.FirstRow <= merge.LastRow
                            && bounds.FirstColumn >= merge.FirstColumn && bounds.FirstColumn <= merge.LastColumn;
                        if (inside && (bounds.FirstRow != merge.FirstRow || bounds.FirstColumn != merge.FirstColumn))
                            throw new ArgumentException("comments on merged cells must use the top-left cell");
                    }
                }
            }
            return result;
        }

        internal static string BuildCommentsXml(IReadOnlyList<SheetComment> comments)
        {
            var authorIndexes = new Dictionary<string, int>(StringComparer.Ordinal);
            var authors = new List<string>();
            var commentXml = new StringBuilder();
            foreach (SheetComment entry in comments)
            {
                string escapedAuthor = TableRules.XstringEscape(entry.Comment.Author);
                if (!authorIndexes.TryGetValue(escapedAuthor, out int authorIndex))
                {
                    authorIndex = authors.Count;
                    authorIndexes[escapedAuthor] = authorIndex;
                    authors.Add(escapedAuthor);
                }
                string escapedText = EscapeXmlText(TableRules.XstringEscape(entry.Comment.Text));
                commentXml.Append("<comment ref=\"").Append(entry.Reference)
                    .Append("\" authorId=\"").Append(authorIndex.ToString(CultureInfo.InvariantCulture))
                    .Append("\"><text><t xml:space=\"preserve\">")
                    .Append(escapedText)
                    .Append("</t></text></comment>");
            }

            var builder = new StringBuilder();
            builder.Append("<comments xmlns=\"").Append(CommentsNamespace).Append("\"><authors>");
            foreach (string author in authors)
            {
                builder.Append("<author>").Append(EscapeXmlText(author)).Append("</author>");
            }
            builder.Append("</authors><commentList>").Append(commentXml).Append("</commentList></comments>");
            return builder.ToString();
        }

        internal static string BuildVmlXml(IReadOnlyList<SheetComment> comments)
        {
            var builder = new StringBuilder();
            builder.Append("<xml xmlns:v=\"").Append(VmlNamespace)
                .Append("\" xmlns:o=\"").Append(OfficeNamespace)
                .Append("\" xmlns:x=\"").Append(ExcelNamespace).Append("\">");
            builder.Append(BuildVmlShapetypeXml("_xlspy_t202"));
            int shapeId = 1025;
            foreach (SheetComment entry in comments)
            {
                builder.Append(BuildVmlShapeXml(entry,
                    "_x0000_s" + shapeId.ToString(CultureInfo.InvariantCulture), "_xlspy_t202"));
                shapeId++;
            }
            builder.Append("</xml>");
            return builder.ToString();
        }

        internal static string BuildVmlShapetypeXml(string typeId)
        {
            return "<v:shapetype xmlns:v=\"" + VmlNamespace
                + "\" xmlns:o=\"" + OfficeNamespace
                + "\" id=\"" + typeId + "\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">"
                + "<v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>";
        }

        internal static string BuildVmlShapeXml(SheetComment entry, string shapeId, string typeId)
        {
            var bounds = A1Reference.ParseRangeBounds(entry.Reference);
            string width = FormatPoints(entry.Comment.Width);
            string height = FormatPoints(entry.Comment.Height);
            return "<v:shape xmlns:v=\"" + VmlNamespace
                + "\" xmlns:o=\"" + OfficeNamespace
                + "\" xmlns:x=\"" + ExcelNamespace
                + "\" id=\"" + shapeId
                + "\" type=\"#" + typeId + "\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:"
                + width + "pt;height:" + height
                + "pt;z-index:1;visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">"
                + "<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>"
                + "<v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"/></v:textbox>"
                + "<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill>"
                + "<x:Row>" + bounds.FirstRow.ToString(CultureInfo.InvariantCulture)
                + "</x:Row><x:Column>" + bounds.FirstColumn.ToString(CultureInfo.InvariantCulture)
                + "</x:Column></x:ClientData></v:shape>";
        }

        internal static byte[] BuildXlsbCommentsBin(int sheetId, IReadOnlyList<SheetComment> comments)
        {
            string part = $"xl/comments/comment{sheetId}.bin";
            var authorIndexes = new Dictionary<string, int>(StringComparer.Ordinal);
            var authors = new List<string>();
            foreach (SheetComment entry in comments)
            {
                if (!authorIndexes.ContainsKey(entry.Comment.Author))
                {
                    authorIndexes[entry.Comment.Author] = authors.Count;
                    authors.Add(entry.Comment.Author);
                }
            }

            using var output = new MemoryStream();
            WriteRecord(output, BeginComments, ReadOnlySpan<byte>.Empty);
            WriteRecord(output, BeginAuthors, ReadOnlySpan<byte>.Empty);
            foreach (string author in authors)
            {
                WriteRecord(output, AuthorRecord, WideString(author));
            }
            WriteRecord(output, EndAuthors, ReadOnlySpan<byte>.Empty);
            WriteRecord(output, BeginList, ReadOnlySpan<byte>.Empty);
            foreach (SheetComment entry in comments)
            {
                var bounds = A1Reference.ParseRangeBounds(entry.Reference);
                int authorIndex = authorIndexes[entry.Comment.Author];
                byte[] header = new byte[36];
                BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(0, 4), authorIndex);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4, 4), (uint)bounds.FirstRow);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(8, 4), (uint)bounds.FirstRow);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(12, 4), (uint)bounds.FirstColumn);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(16, 4), (uint)bounds.FirstColumn);
                byte[] guid = CommentGuidBytesLe($"{part}:{entry.Reference}");
                guid.CopyTo(header.AsSpan(20, 16));

                WriteRecord(output, BeginComment, header);
                byte[] wideText = WideString(entry.Comment.Text);
                byte[] textPayload = new byte[1 + wideText.Length];
                wideText.CopyTo(textPayload, 1);
                WriteRecord(output, TextRecord, textPayload);
                WriteRecord(output, EndComment, ReadOnlySpan<byte>.Empty);
            }
            WriteRecord(output, EndList, ReadOnlySpan<byte>.Empty);
            WriteRecord(output, EndComments, ReadOnlySpan<byte>.Empty);
            return output.ToArray();
        }

        internal static byte[] BuildXlsbLegacyDrawingRecord(string vmlRelationshipId)
        {
            using var output = new MemoryStream();
            WriteRecord(output, 0x227, WideString(vmlRelationshipId));
            return output.ToArray();
        }

        private static readonly Regex XstringPattern = new("_x([0-9A-Fa-f]{4})_", RegexOptions.CultureInvariant);

        internal static string XstringUnescape(string value)
            => XstringPattern.Replace(value, match =>
                ((char)int.Parse(match.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture)).ToString());

        internal static bool IsThreadedCompanionAuthor(string author)
            => author.StartsWith("tc={", StringComparison.Ordinal) && author.EndsWith('}');

        /// <summary>
        /// Reads classic notes from a comments part (threaded-companion notes
        /// included), keyed by canonical cell reference, in document order.
        /// </summary>
        internal static Dictionary<string, Comment> ParseCommentsXml(string xml)
        {
            XDocument document = XDocument.Parse(xml);
            XElement root = document.Root ?? throw new InvalidDataException("The comments part has no root element.");
            XNamespace ns = root.Name.Namespace;
            var authors = new List<string>();
            XElement? authorsElement = root.Element(ns + "authors");
            if (authorsElement is not null)
            {
                foreach (XElement author in authorsElement.Elements(ns + "author"))
                    authors.Add(XstringUnescape(author.Value));
            }

            var result = new Dictionary<string, Comment>(StringComparer.Ordinal);
            XElement? list = root.Element(ns + "commentList");
            if (list is null)
                return result;
            foreach (XElement node in list.Elements(ns + "comment"))
            {
                string reference = NormalizeReference(node.Attribute("ref")?.Value
                    ?? throw new InvalidDataException("A comment element has no ref attribute."));
                string authorId = node.Attribute("authorId")?.Value
                    ?? throw new InvalidDataException("A comment element has no authorId attribute.");
                if (!int.TryParse(authorId, NumberStyles.Integer, CultureInfo.InvariantCulture, out int authorIndex)
                    || authorIndex < 0 || authorIndex >= authors.Count)
                {
                    throw new InvalidDataException("A comment element has an invalid authorId attribute.");
                }
                string text = string.Concat(node.Descendants(ns + "t").Select(t => t.Value));
                result[reference] = new Comment(XstringUnescape(text), authors[authorIndex]);
            }
            return result;
        }

        /// <summary>
        /// Patches targeted comments in a comments part; untouched comments
        /// (including rich text) keep their XML. Null values remove targeted
        /// notes; new authors are appended to the existing list.
        /// </summary>
        internal static string PatchCommentsXml(string? existingXml, IReadOnlyDictionary<string, Comment?> changes)
        {
            string xml = existingXml
                ?? $"<comments xmlns=\"{CommentsNamespace}\"><authors/><commentList/></comments>";
            XDocument document = XDocument.Parse(xml);
            XElement root = document.Root!;
            XNamespace ns = root.Name.Namespace;
            var authors = new Dictionary<string, int>(StringComparer.Ordinal);
            int count = 0;
            XElement? authorsElement = root.Element(ns + "authors");
            if (authorsElement is not null)
            {
                foreach (XElement author in authorsElement.Elements(ns + "author"))
                {
                    authors.TryAdd(author.Value, count);
                    count++;
                }
            }

            var newAuthors = new StringBuilder();
            foreach (Comment? comment in changes.Values)
            {
                if (comment is null)
                    continue;
                string escaped = TableRules.XstringEscape(comment.Author);
                if (!authors.ContainsKey(escaped))
                {
                    authors[escaped] = count++;
                    newAuthors.Append("<author xmlns=\"").Append(ns.NamespaceName).Append("\">")
                        .Append(EscapeXmlText(escaped)).Append("</author>");
                }
            }
            if (newAuthors.Length > 0)
                xml = UpdaterXmlUtils.AppendChild(xml, "authors", newAuthors.ToString());

            var seen = new HashSet<string>(StringComparer.Ordinal);
            xml = UpdaterXmlUtils.ElementPattern("comment").Replace(xml, match =>
            {
                string? reference = GetFragmentAttribute(match.Value, "ref");
                if (reference is null)
                    return match.Value;
                string canonical;
                try
                {
                    canonical = NormalizeReference(reference);
                }
                catch (ArgumentException)
                {
                    return match.Value;
                }
                if (!changes.TryGetValue(canonical, out Comment? replacement))
                    return match.Value;
                seen.Add(canonical);
                return replacement is null ? string.Empty : BuildCommentXml(canonical, replacement, authors);
            });

            var added = new StringBuilder();
            foreach (var (reference, comment) in changes)
            {
                if (comment is not null && !seen.Contains(reference))
                    added.Append(BuildCommentXml(reference, comment, authors));
            }
            if (added.Length > 0)
                xml = UpdaterXmlUtils.AppendChild(xml, "commentList", added.ToString());
            return xml;
        }

        private static string BuildCommentXml(string reference, Comment comment, Dictionary<string, int> authors)
        {
            int index = authors[TableRules.XstringEscape(comment.Author)];
            string escapedText = EscapeXmlText(TableRules.XstringEscape(comment.Text));
            return "<comment xmlns=\"" + CommentsNamespace + "\" ref=\"" + reference
                + "\" authorId=\"" + index.ToString(CultureInfo.InvariantCulture)
                + "\"><text><t xml:space=\"preserve\">" + escapedText + "</t></text></comment>";
        }

        /// <summary>
        /// Patches targeted note shapes in a VML part: shapes for targeted
        /// cells are removed and fresh ones appended for non-null changes;
        /// other shapes (header/footer pictures, controls) are kept.
        /// </summary>
        internal static string PatchVmlXml(string? existingXml, IReadOnlyDictionary<string, Comment?> changes)
        {
            string xml = existingXml
                ?? $"<xml xmlns:v=\"{VmlNamespace}\" xmlns:o=\"{OfficeNamespace}\" xmlns:x=\"{ExcelNamespace}\"/>";
            XDocument document = XDocument.Parse(xml);
            var shapeIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (XElement element in document.Descendants())
            {
                foreach (XAttribute attribute in element.Attributes())
                {
                    if (attribute.Name.LocalName == "id")
                        shapeIds.Add(attribute.Value);
                }
            }
            string typeId = "_xlspy_t202";
            while (shapeIds.Contains(typeId))
                typeId += "_";

            var seen = new HashSet<string>(StringComparer.Ordinal);
            xml = UpdaterXmlUtils.ElementPattern("shape").Replace(xml, match =>
            {
                XElement? shape = ParseFragmentElement(xml, match.Value);
                if (shape is null)
                    return match.Value;
                XElement? client = shape.Descendants().FirstOrDefault(e => e.Name.LocalName == "ClientData");
                if (client is null
                    || !string.Equals(client.Attribute("ObjectType")?.Value, "Note", StringComparison.Ordinal))
                {
                    return match.Value;
                }
                XElement? row = client.Descendants().FirstOrDefault(e => e.Name.LocalName == "Row");
                XElement? column = client.Descendants().FirstOrDefault(e => e.Name.LocalName == "Column");
                if (row is null || column is null
                    || !int.TryParse(row.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int rowNumber)
                    || !int.TryParse(column.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int columnNumber))
                {
                    throw new InvalidDataException("unsupported VML note without Row/Column; no changes were made");
                }
                string reference = UpdaterXmlUtils.ColumnToLetters(columnNumber)
                    + (rowNumber + 1).ToString(CultureInfo.InvariantCulture);
                if (!changes.ContainsKey(reference))
                    return match.Value;
                if (!seen.Add(reference))
                    throw new InvalidDataException("duplicate VML notes; no changes were made");
                return string.Empty;
            });

            var additions = new StringBuilder();
            bool hasAdditions = changes.Values.Any(comment => comment is not null);
            if (hasAdditions)
            {
                additions.Append(BuildVmlShapetypeXml(typeId));
                int nextId = 1025;
                foreach (var (reference, comment) in changes)
                {
                    if (comment is null)
                        continue;
                    string shapeId;
                    do
                    {
                        shapeId = "_x0000_s" + nextId.ToString(CultureInfo.InvariantCulture);
                        nextId++;
                    }
                    while (shapeIds.Contains(shapeId));
                    additions.Append(BuildVmlShapeXml(new SheetComment(reference, comment), shapeId, typeId));
                }
                xml = UpdaterXmlUtils.AppendChild(xml, "xml", additions.ToString());
            }
            return xml;
        }

        internal static bool VmlHasShapes(string xml)
        {
            XDocument document = XDocument.Parse(xml);
            return document.Descendants().Any(element => element.Name.LocalName == "shape");
        }

        internal static XElement? ParseFragmentElement(string sourceXml, string fragment)
        {
            Match rootMatch = Regex.Match(sourceXml, "<(?![?!])[^>]+>", RegexOptions.CultureInvariant);
            string declarations = string.Empty;
            if (rootMatch.Success)
            {
                declarations = string.Join(" ", Regex
                    .Matches(rootMatch.Value, "xmlns(?::[\\w.-]+)?\\s*=\\s*(?:\"[^\"]*\"|'[^']*')",
                        RegexOptions.CultureInvariant)
                    .Select(m => m.Value));
            }
            XDocument wrapper = XDocument.Parse($"<wrapper {declarations}>{fragment}</wrapper>");
            return wrapper.Root?.Elements().FirstOrDefault();
        }

        private static string? GetFragmentAttribute(string fragment, string name)
        {
            Match opening = Regex.Match(fragment, "<[\\w:.-]+\\b([^>]*?)(?:/?>)", RegexOptions.CultureInvariant);
            if (!opening.Success)
                return null;
            foreach (Match attribute in Regex.Matches(opening.Groups[1].Value,
                "([\\w:.-]+)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')", RegexOptions.CultureInvariant))
            {
                string local = attribute.Groups[1].Value;
                local = local[(local.LastIndexOf(':') + 1)..];
                if (string.Equals(local, name, StringComparison.Ordinal))
                {
                    string value = attribute.Groups[2].Success ? attribute.Groups[2].Value : attribute.Groups[3].Value;
                    return value.Replace("&quot;", "\"", StringComparison.Ordinal)
                        .Replace("&apos;", "'", StringComparison.Ordinal)
                        .Replace("&lt;", "<", StringComparison.Ordinal)
                        .Replace("&gt;", ">", StringComparison.Ordinal)
                        .Replace("&amp;", "&", StringComparison.Ordinal);
                }
            }
            return null;
        }

        private sealed record XlsbCommentBlock(string Reference, int Start, byte[] Bytes);

        private static (List<SheetComment> Notes, List<string> Authors, Dictionary<string, XlsbCommentBlock> Blocks)
            ParseXlsbCommentBlocks(byte[] data)
        {
            var authors = new List<string>();
            var notes = new List<SheetComment>();
            var blocks = new Dictionary<string, XlsbCommentBlock>(StringComparer.Ordinal);
            string? currentReference = null;
            string currentAuthor = string.Empty;
            string currentText = string.Empty;
            int currentStart = 0;
            int? pendingStart = null;
            var seen = new HashSet<string>(StringComparer.Ordinal);

            foreach (var record in XlsbFormulaContext.ReadRecords(data))
            {
                int length = record.DataEnd - record.DataStart;
                if (record.Id == AuthorRecord)
                {
                    authors.Add(XlsbFormulaContext.ReadWideString(data, record.DataStart, out _));
                }
                else if (record.Id == 0x25 && currentReference is null)
                {
                    pendingStart = record.HeaderStart;
                }
                else if (record.Id == BeginComment)
                {
                    if (length != 36 || currentReference is not null)
                        throw new InvalidDataException("Malformed XLSB comment header.");
                    int authorIndex = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(record.DataStart, 4));
                    uint firstRow = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 4, 4));
                    uint lastRow = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 8, 4));
                    uint firstColumn = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 12, 4));
                    uint lastColumn = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(record.DataStart + 16, 4));
                    if (firstRow != lastRow || firstColumn != lastColumn
                        || authorIndex < 0 || authorIndex >= authors.Count)
                    {
                        throw new InvalidDataException("Invalid XLSB comment range or author.");
                    }
                    currentReference = UpdaterXmlUtils.ColumnToLetters((int)firstColumn)
                        + ((int)firstRow + 1).ToString(CultureInfo.InvariantCulture);
                    if (!seen.Add(currentReference))
                        throw new InvalidDataException("Duplicate XLSB comment.");
                    currentAuthor = authors[authorIndex];
                    currentText = string.Empty;
                    currentStart = pendingStart ?? record.HeaderStart;
                    pendingStart = null;
                }
                else if (record.Id == TextRecord && currentReference is not null)
                {
                    if (length < 1)
                        throw new InvalidDataException("Truncated XLSB rich comment text.");
                    currentText = XlsbFormulaContext.ReadWideString(data, record.DataStart + 1, out _);
                }
                else if (record.Id == EndComment)
                {
                    if (currentReference is null)
                        throw new InvalidDataException("XLSB comment end without header.");
                    notes.Add(new SheetComment(currentReference, new Comment(currentText, currentAuthor)));
                    int blockLength = record.DataEnd - currentStart;
                    var bytes = new byte[blockLength];
                    Array.Copy(data, currentStart, bytes, 0, blockLength);
                    blocks[currentReference] = new XlsbCommentBlock(currentReference, currentStart, bytes);
                    currentReference = null;
                }
            }
            if (currentReference is not null)
                throw new InvalidDataException("Unterminated XLSB comment.");
            return (notes, authors, blocks);
        }

        /// <summary>Reads classic notes from a binary comments part, in document order.</summary>
        internal static List<SheetComment> ParseXlsbComments(byte[] data)
            => ParseXlsbCommentBlocks(data).Notes;

        /// <summary>
        /// Patches targeted notes in a binary comments part; untouched comment
        /// blocks (rich text, GUIDs) are kept byte-for-byte, new authors are
        /// appended to the existing list.
        /// </summary>
        internal static byte[] BuildXlsbCommentsBinChanges(
            string part, byte[]? existing, IReadOnlyDictionary<string, Comment?> changes)
        {
            byte[] source;
            if (existing is null)
            {
                using var skeleton = new MemoryStream();
                WriteRecord(skeleton, BeginComments, ReadOnlySpan<byte>.Empty);
                WriteRecord(skeleton, BeginAuthors, ReadOnlySpan<byte>.Empty);
                WriteRecord(skeleton, EndAuthors, ReadOnlySpan<byte>.Empty);
                WriteRecord(skeleton, BeginList, ReadOnlySpan<byte>.Empty);
                WriteRecord(skeleton, EndList, ReadOnlySpan<byte>.Empty);
                WriteRecord(skeleton, EndComments, ReadOnlySpan<byte>.Empty);
                source = skeleton.ToArray();
            }
            else
            {
                source = existing;
            }

            var (_, authors, blocks) = ParseXlsbCommentBlocks(source);
            var authorAdditions = new List<byte[]>();
            foreach (Comment? comment in changes.Values)
            {
                if (comment is not null && !authors.Contains(comment.Author))
                {
                    authors.Add(comment.Author);
                    using var record = new MemoryStream();
                    WriteRecord(record, AuthorRecord, WideString(comment.Author));
                    authorAdditions.Add(record.ToArray());
                }
            }

            var replacements = new List<(string Reference, byte[] Bytes)>();
            foreach (var (reference, comment) in changes)
            {
                if (comment is null)
                {
                    replacements.Add((reference, Array.Empty<byte>()));
                    continue;
                }
                var bounds = A1Reference.ParseRangeBounds(reference);
                int authorIndex = authors.IndexOf(comment.Author);
                byte[] header = new byte[36];
                BinaryPrimitives.WriteInt32LittleEndian(header.AsSpan(0, 4), authorIndex);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4, 4), (uint)bounds.FirstRow);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(8, 4), (uint)bounds.FirstRow);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(12, 4), (uint)bounds.FirstColumn);
                BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(16, 4), (uint)bounds.FirstColumn);
                CommentGuidBytesLe($"{part}:{reference}").CopyTo(header.AsSpan(20, 16));
                using var block = new MemoryStream();
                WriteRecord(block, BeginComment, header);
                byte[] wideText = WideString(comment.Text);
                byte[] textPayload = new byte[1 + wideText.Length];
                wideText.CopyTo(textPayload, 1);
                WriteRecord(block, TextRecord, textPayload);
                WriteRecord(block, EndComment, ReadOnlySpan<byte>.Empty);
                replacements.Add((reference, block.ToArray()));
            }
            Dictionary<string, byte[]> replacementByReference = replacements
                .ToDictionary(entry => entry.Reference, entry => entry.Bytes, StringComparer.Ordinal);
            var blockStarts = new Dictionary<int, (string Reference, byte[] Bytes)>();
            foreach (XlsbCommentBlock block in blocks.Values)
                blockStarts[block.Start] = (block.Reference, block.Bytes);

            var emitted = new HashSet<string>(StringComparer.Ordinal);
            using var output = new MemoryStream();
            int skipEnd = -1;
            foreach (var record in XlsbFormulaContext.ReadRecords(source))
            {
                if (record.HeaderStart < skipEnd)
                    continue;
                if (blockStarts.TryGetValue(record.HeaderStart, out var entry)
                    && replacementByReference.TryGetValue(entry.Reference, out byte[]? replacement))
                {
                    output.Write(replacement, 0, replacement.Length);
                    emitted.Add(entry.Reference);
                    skipEnd = record.HeaderStart + entry.Bytes.Length;
                    continue;
                }
                if (record.Id == EndAuthors)
                {
                    foreach (byte[] addition in authorAdditions)
                        output.Write(addition, 0, addition.Length);
                }
                if (record.Id == EndList)
                {
                    foreach (var (reference, bytes) in replacements)
                    {
                        if (!emitted.Contains(reference) && !blocks.ContainsKey(reference))
                            output.Write(bytes, 0, bytes.Length);
                    }
                }
                output.Write(source, record.HeaderStart, record.DataEnd - record.HeaderStart);
            }
            return output.ToArray();
        }

        private static string FormatPoints(double pixels)
        {
            double points = pixels * 0.75;
            return points.ToString("G6", CultureInfo.InvariantCulture);
        }

        private static string EscapeXmlText(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;");

        private static byte[] WideString(string value)
        {
            int byteCount = Encoding.Unicode.GetByteCount(value);
            byte[] result = new byte[4 + byteCount];
            BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(0, 4), (uint)value.Length);
            Encoding.Unicode.GetBytes(value, 0, value.Length, result, 4);
            return result;
        }

        private static byte[] CommentGuidBytesLe(string name)
        {
            byte[] input = new byte[CommentNamespace.Length + Encoding.UTF8.GetByteCount(name)];
            CommentNamespace.CopyTo(input, 0);
            Encoding.UTF8.GetBytes(name, 0, name.Length, input, CommentNamespace.Length);
            byte[] hash = SHA1.HashData(input);
            byte[] rfc = new byte[16];
            Array.Copy(hash, rfc, 16);
            rfc[6] = (byte)((rfc[6] & 0x0F) | 0x50);
            rfc[8] = (byte)((rfc[8] & 0x3F) | 0x80);
            byte[] littleEndian = new byte[16];
            littleEndian[0] = rfc[3];
            littleEndian[1] = rfc[2];
            littleEndian[2] = rfc[1];
            littleEndian[3] = rfc[0];
            littleEndian[4] = rfc[5];
            littleEndian[5] = rfc[4];
            littleEndian[6] = rfc[7];
            littleEndian[7] = rfc[6];
            Array.Copy(rfc, 8, littleEndian, 8, 8);
            return littleEndian;
        }

        private static void WriteRecord(Stream stream, uint recordId, ReadOnlySpan<byte> payload)
        {
            WriteVarint(stream, recordId);
            WriteVarint(stream, (uint)payload.Length);
            stream.Write(payload);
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
    }
}
