using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;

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
            builder.Append("<v:shapetype xmlns:v=\"").Append(VmlNamespace)
                .Append("\" xmlns:o=\"").Append(OfficeNamespace)
                .Append("\" id=\"_xlspy_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">")
                .Append("<v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>");
            int shapeId = 1025;
            foreach (SheetComment entry in comments)
            {
                var bounds = A1Reference.ParseRangeBounds(entry.Reference);
                string width = FormatPoints(entry.Comment.Width);
                string height = FormatPoints(entry.Comment.Height);
                builder.Append("<v:shape xmlns:v=\"").Append(VmlNamespace)
                    .Append("\" xmlns:o=\"").Append(OfficeNamespace)
                    .Append("\" xmlns:x=\"").Append(ExcelNamespace)
                    .Append("\" id=\"_x0000_s").Append(shapeId.ToString(CultureInfo.InvariantCulture))
                    .Append("\" type=\"#_xlspy_t202\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:")
                    .Append(width).Append("pt;height:").Append(height)
                    .Append("pt;z-index:1;visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">")
                    .Append("<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/>")
                    .Append("<v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"/></v:textbox>")
                    .Append("<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:AutoFill>False</x:AutoFill>")
                    .Append("<x:Row>").Append(bounds.FirstRow.ToString(CultureInfo.InvariantCulture))
                    .Append("</x:Row><x:Column>").Append(bounds.FirstColumn.ToString(CultureInfo.InvariantCulture))
                    .Append("</x:Column></x:ClientData></v:shape>");
                shapeId++;
            }
            builder.Append("</xml>");
            return builder.ToString();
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
