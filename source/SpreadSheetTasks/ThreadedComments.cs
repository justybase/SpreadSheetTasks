using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace SpreadSheetTasks
{
    /// <summary>
    /// One message in an Excel 365 threaded comment conversation anchored to a cell.
    /// <see cref="Replies"/> are one level deep; use <see cref="Reply"/> to append.
    /// <see cref="Id"/> is generated deterministically on save when it is null.
    /// </summary>
    public sealed class ThreadedComment
    {
        private string _text;
        private string _author;
        private DateTime? _created;
        private bool _resolved;
        private string? _id;

        public ThreadedComment(
            string text,
            string author,
            DateTime? created = null,
            bool resolved = false,
            string? id = null,
            IEnumerable<ThreadedComment>? replies = null)
        {
            _text = ValidateText(text);
            _author = ValidateAuthor(author);
            _created = created;
            _resolved = resolved;
            _id = ValidateId(id);
            if (replies is not null)
            {
                foreach (ThreadedComment reply in replies)
                {
                    ValidateReply(reply, checkAssignedParent: true);
                    Replies.Add(reply);
                }
            }
        }

        /// <summary>Message text (at most Excel's 32 767 UTF-16 code units).</summary>
        public string Text
        {
            get => _text;
            set => _text = ValidateText(value);
        }

        /// <summary>Display name of the message author.</summary>
        public string Author
        {
            get => _author;
            set => _author = ValidateAuthor(value);
        }

        /// <summary>Optional creation timestamp written as ISO 8601 with milliseconds.</summary>
        public DateTime? Created
        {
            get => _created;
            set => _created = value;
        }

        /// <summary>Whether the conversation is resolved (only valid on the first message).</summary>
        public bool Resolved
        {
            get => _resolved;
            set => _resolved = value;
        }

        /// <summary>Message GUID; generated on save and normalized to braces when null.</summary>
        public string? Id
        {
            get => _id;
            set => _id = ValidateId(value);
        }

        /// <summary>The id of the first message this reply answers, or null for the first message.</summary>
        public string? ParentId { get; internal set; }

        /// <summary>Replies to this conversation, in insertion order.</summary>
        public List<ThreadedComment> Replies { get; } = [];

        /// <summary>The first message followed by its replies.</summary>
        public IReadOnlyList<ThreadedComment> Messages
        {
            get
            {
                var result = new ThreadedComment[Replies.Count + 1];
                result[0] = this;
                Replies.CopyTo(result, 1);
                return result;
            }
        }

        /// <summary>Appends a reply to this conversation and returns it.</summary>
        public ThreadedComment Reply(string text, string author, DateTime? created = null, string? id = null)
        {
            var reply = new ThreadedComment(text, author, created, resolved: false, id: id);
            Replies.Add(reply);
            return reply;
        }

        internal void ValidateTree()
        {
            foreach (ThreadedComment reply in Replies)
            {
                ValidateReply(reply, checkAssignedParent: false);
                if (reply.Replies.Count > 0)
                {
                    throw new ArgumentException("a threaded comment reply cannot have replies", nameof(Replies));
                }
            }
        }

        private static void ValidateReply(ThreadedComment? reply, bool checkAssignedParent)
        {
            if (reply is null)
            {
                throw new ArgumentException("replies must contain ThreadedComment objects", "replies");
            }
            if (reply.Replies.Count > 0)
            {
                throw new ArgumentException("a threaded comment reply cannot have replies", "replies");
            }
            if (reply.Resolved)
            {
                throw new ArgumentException("only the first threaded comment of a conversation can be resolved", "replies");
            }
            if (checkAssignedParent && reply.ParentId is not null)
            {
                throw new ArgumentException("a reply's parent is its conversation, not another message", "replies");
            }
        }

        private static string ValidateText(string text)
        {
            if (text is null)
            {
                throw new ArgumentNullException(nameof(text));
            }
            XmlTextRules.CheckXmlText(text, "threaded comment text", nameof(text));
            if (text.Length > ExcelWriter.MaxCellTextLength)
            {
                throw new ArgumentException(
                    $"cell text exceeds Excel's {ExcelWriter.MaxCellTextLength}-character limit ({text.Length} UTF-16 code units)",
                    nameof(text));
            }
            return text;
        }

        private static string ValidateAuthor(string author)
        {
            if (author is null)
            {
                throw new ArgumentNullException(nameof(author));
            }
            XmlTextRules.CheckXmlText(author, "threaded comment author", nameof(author));
            return author;
        }

        private static string? ValidateId(string? id)
        {
            if (id is null)
            {
                return null;
            }
            ThreadedCommentParts.NormalizeId(id);
            return id;
        }
    }

    internal sealed record SheetThreadedComment(string Reference, ThreadedComment Thread);

    internal sealed record ThreadedPerson(string DisplayName, string Id, string UserId, string ProviderId = "None");

    /// <summary>Threaded-comment XML and people parts matching xlspy byte-for-byte.</summary>
    internal static class ThreadedCommentParts
    {
        internal const string ThreadedNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
        internal const string MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        internal const string ThreadedCommentsContentType = "application/vnd.ms-excel.threadedcomments+xml";
        internal const string PersonsContentType = "application/vnd.ms-excel.person+xml";
        internal const string ThreadedRelationshipType = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
        internal const string PersonRelationshipType = "http://schemas.microsoft.com/office/2017/10/relationships/person";
        internal const string PersonsPartPath = "xl/persons/person.xml";

        private static readonly byte[] UrlNamespace =
        [
            0x6b, 0xa7, 0xb8, 0x11, 0x9d, 0xad, 0x11, 0xd1,
            0x80, 0xb4, 0x00, 0xc0, 0x4f, 0xd4, 0x30, 0xc8,
        ];

        internal static string NormalizeId(string id)
        {
            if (id is null)
            {
                throw new ArgumentNullException(nameof(id));
            }
            if (string.IsNullOrWhiteSpace(id))
            {
                throw new ArgumentException("threaded comment ids must be non-empty strings", nameof(id));
            }
            string value = id.Trim();
            if (!(value.StartsWith('{') && value.EndsWith('}')))
            {
                value = "{" + value + "}";
            }
            return value;
        }

        internal static string BuildThreadedCommentsXml(
            IReadOnlyList<SheetThreadedComment> threads,
            string scope,
            out Dictionary<string, ThreadedPerson> people)
        {
            var personsById = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            var personsByName = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            var usedIds = new HashSet<string>(StringComparer.Ordinal);
            var builder = new StringBuilder();
            builder.Append("<ThreadedComments xmlns=\"").Append(ThreadedNamespace)
                .Append("\" xmlns:x=\"").Append(MainNamespace).Append("\"></ThreadedComments>");
            var messages = new StringBuilder();

            foreach (SheetThreadedComment entry in threads)
            {
                ThreadedComment thread = entry.Thread;
                thread.ValidateTree();
                string rootId = thread.Id is not null && thread.Id.Trim().Length > 0
                    ? NormalizeId(thread.Id)
                    : GenerateMessageId(scope, entry.Reference, thread.Author, thread.Text, thread.Created, parent: null, index: 0);
                if (!usedIds.Add(rootId))
                {
                    throw new ArgumentException($"duplicate threaded comment id '{rootId}'");
                }
                thread.Id = rootId;
                ThreadedPerson rootPerson = PersonFor(thread.Author, personsById, personsByName);
                AppendMessageXml(messages, entry.Reference, thread, rootId, null, rootPerson, thread.Resolved);

                for (int index = 0; index < thread.Replies.Count; index++)
                {
                    ThreadedComment reply = thread.Replies[index];
                    string replyId = reply.Id is not null && reply.Id.Trim().Length > 0
                        ? NormalizeId(reply.Id)
                        : GenerateMessageId(
                            scope,
                            entry.Reference,
                            reply.Author,
                            reply.Text,
                            reply.Created,
                            parent: rootId,
                            index: index + 1);
                    if (!usedIds.Add(replyId))
                    {
                        throw new ArgumentException($"duplicate threaded comment id '{replyId}'");
                    }
                    reply.Id = replyId;
                    reply.ParentId = rootId;
                    ThreadedPerson replyPerson = PersonFor(reply.Author, personsById, personsByName);
                    AppendMessageXml(messages, entry.Reference, reply, replyId, rootId, replyPerson, false);
                }
            }

            // The empty root is replaced by inserting the messages before its closing tag.
            builder.Length -= "</ThreadedComments>".Length;
            builder.Append(messages).Append("</ThreadedComments>");
            people = personsById;
            return builder.ToString();
        }

        internal static string BuildPersonsXml(IReadOnlyDictionary<string, ThreadedPerson> people)
        {
            var sorted = people.Values
                .OrderBy(person => person.DisplayName, StringComparer.OrdinalIgnoreCase)
                .ThenBy(person => person.Id, StringComparer.Ordinal)
                .ToList();
            var builder = new StringBuilder();
            builder.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><personList xmlns=\"")
                .Append(ThreadedNamespace).Append("\" xmlns:x=\"").Append(MainNamespace).Append("\">");
            foreach (ThreadedPerson person in sorted)
            {
                builder.Append("<person displayName=").Append(QuoteAttribute(TableRules.XstringEscape(person.DisplayName)))
                    .Append(" id=").Append(QuoteAttribute(TableRules.XstringEscape(person.Id)))
                    .Append(" userId=").Append(QuoteAttribute(TableRules.XstringEscape(person.UserId)))
                    .Append(" providerId=").Append(QuoteAttribute(TableRules.XstringEscape(person.ProviderId)))
                    .Append("/>");
            }
            builder.Append("</personList>");
            return builder.ToString();
        }

        internal static Comment ClassicCompanion(ThreadedComment thread, string rootId)
        {
            string identifier = NormalizeId(rootId);
            var text = new StringBuilder();
            text.Append("[Threaded comment]\n\n");
            text.Append("Your version of Excel allows you to read this threaded comment; however, any changes ")
                .Append("you make to it will be lost when you open the file in a newer version of Excel. ")
                .Append("Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n");
            text.Append("Comment:\n    ").Append(thread.Text);
            foreach (ThreadedComment reply in thread.Replies)
            {
                text.Append("\n\n").Append(reply.Author).Append(":\n    ").Append(reply.Text);
            }
            return new Comment(text.ToString(), "tc=" + identifier);
        }

        internal static bool IsThreadedCompanion(Comment comment)
        {
            string author = comment.Author;
            return author.StartsWith("tc={", StringComparison.Ordinal) && author.EndsWith('}');
        }

        private static void AppendMessageXml(
            StringBuilder builder,
            string reference,
            ThreadedComment message,
            string messageId,
            string? parentId,
            ThreadedPerson person,
            bool resolved)
        {
            builder.Append("<threadedComment ref=\"").Append(reference).Append("\" personId=")
                .Append(QuoteAttribute(TableRules.XstringEscape(person.Id)))
                .Append(" id=").Append(QuoteAttribute(TableRules.XstringEscape(messageId)));
            if (message.Created is { } created)
            {
                builder.Append(" dT=\"").Append(FormatMilliseconds(created)).Append('"');
            }
            if (parentId is not null)
            {
                builder.Append(" parentId=").Append(QuoteAttribute(TableRules.XstringEscape(parentId)));
            }
            if (resolved)
            {
                builder.Append(" done=\"1\"");
            }
            string escapedText = EscapeXmlText(TableRules.XstringEscape(message.Text));
            builder.Append('>').Append("<text").Append(XmlSpaceAttribute(message.Text)).Append('>')
                .Append(escapedText).Append("</text></threadedComment>");
        }

        private static ThreadedPerson PersonFor(
            string author,
            Dictionary<string, ThreadedPerson> byId,
            Dictionary<string, ThreadedPerson> byName)
        {
            if (byName.TryGetValue(author, out ThreadedPerson? existing))
            {
                return existing;
            }
            string id = "{" + Uuid5Hex($"xlspy:threaded-person:{author}") + "}";
            string userId = Uuid5Hex($"xlspy:threaded-user:{author}").Replace("-", string.Empty, StringComparison.Ordinal).ToLowerInvariant();
            var person = new ThreadedPerson(author, id, userId);
            byId[person.Id] = person;
            byName[author] = person;
            return person;
        }

        private static string GenerateMessageId(
            string scope,
            string reference,
            string author,
            string text,
            DateTime? created,
            string? parent,
            int index)
        {
            string stamp = created is { } value ? FormatIsoformatAuto(value) : string.Empty;
            string seed = $"xlspy:threaded-comment:{scope}:{reference}:{parent ?? string.Empty}:{index}:{author}:{stamp}:{text}";
            return "{" + Uuid5Hex(seed) + "}";
        }

        /// <summary>Upper-case UUIDv5 string without braces (matches uuid.uuid5(...).upper()).</summary>
        private static string Uuid5Hex(string name)
        {
            byte[] nameBytes = Encoding.UTF8.GetBytes(name);
            byte[] input = new byte[UrlNamespace.Length + nameBytes.Length];
            UrlNamespace.CopyTo(input, 0);
            nameBytes.CopyTo(input, UrlNamespace.Length);
            byte[] hash = SHA1.HashData(input);
            Span<byte> uuid = hash.AsSpan(0, 16);
            uuid[6] = (byte)((uuid[6] & 0x0F) | 0x50);
            uuid[8] = (byte)((uuid[8] & 0x3F) | 0x80);
            string hex = Convert.ToHexString(uuid);
            return $"{hex[..8]}-{hex[8..12]}-{hex[12..16]}-{hex[16..20]}-{hex[20..32]}";
        }

        private static string FormatIsoformatAuto(DateTime value)
        {
            string result = value.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
            long microseconds = (value.Ticks % TimeSpan.TicksPerSecond) / 10;
            if (microseconds != 0)
            {
                result += "." + microseconds.ToString("D6", CultureInfo.InvariantCulture);
            }
            return result + OffsetSuffix(value);
        }

        private static string FormatMilliseconds(DateTime value)
        {
            long milliseconds = (value.Ticks % TimeSpan.TicksPerSecond) / TimeSpan.TicksPerMillisecond;
            return value.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture)
                + "." + milliseconds.ToString("D3", CultureInfo.InvariantCulture)
                + OffsetSuffix(value);
        }

        private static string OffsetSuffix(DateTime value)
        {
            TimeSpan offset;
            if (value.Kind == DateTimeKind.Utc)
            {
                offset = TimeSpan.Zero;
            }
            else if (value.Kind == DateTimeKind.Local)
            {
                offset = TimeZoneInfo.Local.GetUtcOffset(value);
            }
            else
            {
                return string.Empty;
            }
            char sign = offset < TimeSpan.Zero ? '-' : '+';
            TimeSpan duration = offset.Duration();
            return $"{sign}{duration.Hours:D2}:{duration.Minutes:D2}";
        }

        private static string XmlSpaceAttribute(string value)
        {
            bool preserve = value.Length > 0
                && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[^1])
                    || value.Contains('\t') || value.Contains('\n') || value.Contains('\r'));
            return preserve ? " xml:space=\"preserve\"" : string.Empty;
        }

        private static string EscapeXmlText(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;");

        /// <summary>Mirrors Python xml.sax.saxutils.quoteattr, including its quote choice.</summary>
        private static string QuoteAttribute(string value)
        {
            string escaped = value
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\n", "&#10;")
                .Replace("\r", "&#13;")
                .Replace("\t", "&#9;");
            if (escaped.Contains('"'))
            {
                if (escaped.Contains('\''))
                {
                    return "\"" + escaped.Replace("\"", "&quot;") + "\"";
                }
                return "'" + escaped + "'";
            }
            return "\"" + escaped + "\"";
        }
    }
}
