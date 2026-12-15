using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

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

        /// <summary>
        /// The workbook person this message was read with (updaters only), so
        /// a round trip keeps the original person id instead of deriving one.
        /// </summary>
        internal ThreadedPerson? Person { get; set; }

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

        /// <summary>
        /// Canonicalizes updater threaded-comment changes (null removes a
        /// conversation), refusing duplicates after canonicalization and
        /// conversations on merged cells other than their top-left cell.
        /// </summary>
        internal static Dictionary<string, ThreadedComment?> NormalizeThreadedChanges(
            IReadOnlyDictionary<string, ThreadedComment?> comments,
            IReadOnlyList<(int FirstRow, int LastRow, int FirstColumn, int LastColumn)> merges)
        {
            ArgumentNullException.ThrowIfNull(comments);
            var result = new Dictionary<string, ThreadedComment?>(StringComparer.Ordinal);
            foreach (var (key, thread) in comments)
            {
                string reference = CommentParts.NormalizeReference(key);
                if (!result.TryAdd(reference, thread))
                    throw new ArgumentException($"duplicate threaded comment reference: {reference}");
                if (thread is not null)
                {
                    var bounds = A1Reference.ParseRangeBounds(reference);
                    foreach (var merge in merges)
                    {
                        bool inside = bounds.FirstRow >= merge.FirstRow && bounds.FirstRow <= merge.LastRow
                            && bounds.FirstColumn >= merge.FirstColumn && bounds.FirstColumn <= merge.LastColumn;
                        if (inside && (bounds.FirstRow != merge.FirstRow || bounds.FirstColumn != merge.FirstColumn))
                            throw new ArgumentException("threaded comments on merged cells must use the top-left cell");
                    }
                }
            }
            return result;
        }

        internal static Dictionary<string, ThreadedPerson> ReadPersons(byte[] bytes)
        {
            using var stream = new MemoryStream(bytes, writable: false);
            XDocument document = XDocument.Load(stream);
            XElement root = document.Root!;
            XNamespace ns = root.Name.Namespace;
            var people = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            foreach (XElement node in root.Elements(ns + "person"))
            {
                string? id = node.Attribute("id")?.Value;
                if (string.IsNullOrEmpty(id))
                    throw new InvalidDataException("a person entry has no id");
                people[id] = new ThreadedPerson(
                    CommentParts.XstringUnescape(node.Attribute("displayName")?.Value ?? string.Empty),
                    id,
                    CommentParts.XstringUnescape(node.Attribute("userId")?.Value ?? string.Empty),
                    CommentParts.XstringUnescape(node.Attribute("providerId")?.Value ?? string.Empty));
            }
            return people;
        }

        internal static Dictionary<string, ThreadedComment> ReadThreadedComments(
            string xml, IReadOnlyDictionary<string, ThreadedPerson> people)
        {
            XDocument document = XDocument.Parse(xml);
            XElement root = document.Root!;
            XNamespace ns = root.Name.Namespace;
            var byReference = new Dictionary<string, List<(ThreadedComment Message, string? ParentId)>>(StringComparer.Ordinal);
            foreach (XElement node in root.Elements(ns + "threadedComment"))
            {
                string? referenceAttribute = node.Attribute("ref")?.Value;
                if (string.IsNullOrEmpty(referenceAttribute))
                    throw new InvalidDataException("a threaded comment has no cell reference");
                string reference;
                try
                {
                    reference = CommentParts.NormalizeReference(referenceAttribute);
                }
                catch (ArgumentException ex)
                {
                    throw new InvalidDataException($"a threaded comment has an invalid cell reference '{referenceAttribute}'", ex);
                }
                string? messageId = node.Attribute("id")?.Value;
                if (string.IsNullOrEmpty(messageId))
                    throw new InvalidDataException($"a threaded comment on {reference} has no id");
                ThreadedPerson? person = null;
                string? personId = node.Attribute("personId")?.Value;
                if (personId is not null)
                    people.TryGetValue(personId, out person);
                string author = person?.DisplayName ?? "Unknown";
                XElement? textElement = node.Element(ns + "text");
                string text;
                if (textElement is null)
                {
                    text = string.Empty;
                }
                else
                {
                    var runs = textElement.Elements(ns + "t")
                        .Concat(textElement.Elements(ns + "r").Elements(ns + "t"))
                        .Select(run => run.Value)
                        .ToList();
                    text = runs.Count > 0 ? string.Concat(runs) : textElement.Value;
                }
                DateTime? created = null;
                string? createdText = node.Attribute("dT")?.Value;
                if (!string.IsNullOrEmpty(createdText)
                    && DateTime.TryParse(createdText, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime parsed))
                {
                    created = parsed;
                }
                string? parentId = node.Attribute("parentId")?.Value;
                bool resolved = string.Equals(node.Attribute("done")?.Value, "1", StringComparison.Ordinal)
                    && parentId is null;
                var message = new ThreadedComment(
                    CommentParts.XstringUnescape(text), author, created, resolved, messageId)
                {
                    Person = person,
                };
                if (!byReference.TryGetValue(reference, out var list))
                {
                    list = [];
                    byReference[reference] = list;
                }
                list.Add((message, parentId));
            }

            var result = new Dictionary<string, ThreadedComment>(StringComparer.Ordinal);
            foreach (var (reference, messages) in byReference)
            {
                var roots = messages.Where(entry => entry.ParentId is null).Select(entry => entry.Message).ToList();
                if (roots.Count != 1)
                    throw new InvalidDataException($"threaded comments on {reference} need exactly one first message");
                ThreadedComment thread = roots[0];
                foreach ((ThreadedComment reply, _) in messages.Where(entry => entry.ParentId is not null))
                {
                    reply.ParentId = thread.Id;
                    thread.Replies.Add(reply);
                }
                result[reference] = thread;
            }
            return result;
        }

        internal static Dictionary<string, ThreadedPerson> CollectPeople(IEnumerable<ThreadedComment> threads)
        {
            var byId = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            var byName = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            foreach (ThreadedComment thread in threads)
            {
                foreach (ThreadedComment message in thread.Messages)
                {
                    if (message.Person is { } existing
                        && string.Equals(existing.DisplayName, message.Author, StringComparison.Ordinal))
                    {
                        byId.TryAdd(existing.Id, existing);
                        byName.TryAdd(existing.DisplayName, existing);
                        continue;
                    }
                    PersonFor(message.Author, byId, byName);
                }
            }
            return byId;
        }

        /// <summary>
        /// Encodes a sheet's conversations after an edit, replacing only the
        /// refs in <paramref name="changedRefs"/>; untouched messages keep
        /// their original XML. Assigns ids to changed messages like xlspy.
        /// </summary>
        internal static (string Xml, Dictionary<string, ThreadedPerson> People) PatchThreadedCommentsXml(
            string? existingXml,
            IReadOnlyDictionary<string, ThreadedComment> threads,
            IReadOnlyCollection<string> changedRefs,
            IReadOnlyDictionary<string, ThreadedPerson> existingPeople,
            string scope)
        {
            string xml = existingXml
                ?? $"<ThreadedComments xmlns=\"{ThreadedNamespace}\" xmlns:x=\"{MainNamespace}\"></ThreadedComments>";
            _ = XDocument.Parse(xml);
            var replacementRefs = new HashSet<string>(changedRefs, StringComparer.Ordinal);
            var keptIds = new HashSet<string>(StringComparer.Ordinal);
            var seenRefs = new HashSet<string>(StringComparer.Ordinal);
            xml = UpdaterXmlUtils.ElementPattern("threadedComment").Replace(xml, match =>
            {
                XElement? node = CommentParts.ParseFragmentElement(xml, match.Value);
                string? referenceAttribute = node?.Attribute("ref")?.Value;
                string canonical = string.Empty;
                if (!string.IsNullOrEmpty(referenceAttribute))
                {
                    try
                    {
                        canonical = CommentParts.NormalizeReference(referenceAttribute);
                    }
                    catch (ArgumentException)
                    {
                        canonical = string.Empty;
                    }
                }
                if (canonical.Length > 0 && replacementRefs.Contains(canonical))
                {
                    seenRefs.Add(canonical);
                    return string.Empty;
                }
                string? messageId = node?.Attribute("id")?.Value;
                if (!string.IsNullOrEmpty(messageId))
                    keptIds.Add(messageId);
                return match.Value;
            });
            _ = seenRefs;

            var allPeople = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            foreach (var (id, person) in existingPeople)
                allPeople[id] = person;
            var byName = new Dictionary<string, ThreadedPerson>(StringComparer.Ordinal);
            foreach (ThreadedPerson person in allPeople.Values)
                byName.TryAdd(person.DisplayName, person);
            foreach (ThreadedComment thread in threads.Values)
            {
                foreach (ThreadedComment message in thread.Messages)
                {
                    if (message.Person is { } existing
                        && string.Equals(existing.DisplayName, message.Author, StringComparison.Ordinal))
                    {
                        allPeople.TryAdd(existing.Id, existing);
                        byName.TryAdd(existing.DisplayName, existing);
                        continue;
                    }
                    PersonFor(message.Author, allPeople, byName);
                }
            }

            var usedIds = new HashSet<string>(keptIds, StringComparer.Ordinal);
            foreach ((string reference, ThreadedComment thread) in threads)
            {
                if (!replacementRefs.Contains(reference))
                    continue;
                thread.ValidateTree();
                string rootId = !string.IsNullOrWhiteSpace(thread.Id)
                    ? NormalizeId(thread.Id!)
                    : GenerateMessageId(scope, reference, thread.Author, thread.Text, thread.Created, parent: null, index: 0);
                if (!usedIds.Add(rootId))
                    throw new ArgumentException($"duplicate threaded comment id '{rootId}'");
                thread.Id = rootId;
                ThreadedPerson rootPerson = thread.Person ?? PersonFor(thread.Author, allPeople, byName);
                var fragments = new StringBuilder();
                AppendMessageXml(fragments, reference, thread, rootId, null, rootPerson, thread.Resolved);
                for (int index = 0; index < thread.Replies.Count; index++)
                {
                    ThreadedComment reply = thread.Replies[index];
                    string replyId = !string.IsNullOrWhiteSpace(reply.Id)
                        ? NormalizeId(reply.Id!)
                        : GenerateMessageId(scope, reference, reply.Author, reply.Text, reply.Created, rootId, index + 1);
                    if (replyId == rootId || !usedIds.Add(replyId))
                        throw new ArgumentException($"duplicate threaded comment id '{replyId}'");
                    reply.Id = replyId;
                    ThreadedPerson replyPerson = reply.Person ?? PersonFor(reply.Author, allPeople, byName);
                    AppendMessageXml(fragments, reference, reply, replyId, rootId, replyPerson, false);
                    reply.ParentId = rootId;
                }
                xml = UpdaterXmlUtils.AppendChild(xml, "ThreadedComments", fragments.ToString());
            }
            return (xml, allPeople);
        }

        internal static Dictionary<string, Comment?> CompanionChanges(
            IReadOnlyDictionary<string, ThreadedComment?> changes,
            IReadOnlyDictionary<string, Comment> existingComments)
        {
            var result = new Dictionary<string, Comment?>(StringComparer.Ordinal);
            foreach ((string reference, ThreadedComment? thread) in changes)
            {
                if (thread is null)
                {
                    if (existingComments.TryGetValue(reference, out Comment? current) && IsThreadedCompanion(current))
                        result[reference] = null;
                }
                else
                {
                    string rootId = !string.IsNullOrWhiteSpace(thread.Id)
                        ? thread.Id!
                        : throw new ArgumentException(
                            "the conversation needs an id before its classic note can be written");
                    result[reference] = ClassicCompanion(thread, rootId);
                }
            }
            return result;
        }

        internal static (string Part, string RelationshipId)? FindThreadedPart(
            Func<string, byte[]?> getPart, string sheetPath)
        {
            string relationshipsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
            byte[]? bytes = getPart(relationshipsPath);
            if (bytes is null)
                return null;
            XDocument relationships = CommentPartEditing.LoadRelationships(bytes);
            return FindSingleRelationship(
                relationships, sheetPath, "threadedComment", "threadedComments",
                "threaded comment relationships cannot be external");
        }

        internal static (string Part, string RelationshipId)? FindPersonPart(
            Func<string, byte[]?> getPart, string workbookPart)
        {
            string relationshipsPath = CommentPartEditing.RelationshipsPathFor(workbookPart);
            byte[]? bytes = getPart(relationshipsPath);
            if (bytes is null)
                return null;
            XDocument relationships = CommentPartEditing.LoadRelationships(bytes);
            return FindSingleRelationship(
                relationships, workbookPart, "person", null,
                "person relationships cannot be external");
        }

        private static (string Part, string RelationshipId)? FindSingleRelationship(
            XDocument relationships, string sourcePart, string kind, string? alternateKind, string externalMessage)
        {
            (string Part, string RelationshipId)? found = null;
            XElement root = relationships.Root!;
            XNamespace ns = root.Name.Namespace;
            foreach (XElement relationship in root.Elements(ns + "Relationship"))
            {
                string type = relationship.Attribute("Type")?.Value ?? string.Empty;
                string relationshipKind = type[(type.LastIndexOf('/') + 1)..];
                if (relationshipKind != kind && relationshipKind != alternateKind)
                    continue;
                if (string.Equals(relationship.Attribute("TargetMode")?.Value, "External", StringComparison.Ordinal))
                    throw new InvalidDataException(externalMessage);
                string? target = relationship.Attribute("Target")?.Value;
                string? id = relationship.Attribute("Id")?.Value;
                if (string.IsNullOrEmpty(target) || string.IsNullOrEmpty(id) || found is not null)
                    throw new InvalidDataException("unsupported relationships");
                found = (CommentPartEditing.ResolveSheetTarget(sourcePart, target), id);
            }
            return found;
        }

        internal static string AddRelationship(XDocument relationships, string type, string target)
        {
            XElement root = relationships.Root!;
            XNamespace ns = root.Name.Namespace;
            var usedIds = new HashSet<string>(StringComparer.Ordinal);
            foreach (XElement relationship in root.Elements(ns + "Relationship"))
            {
                string? id = relationship.Attribute("Id")?.Value;
                if (id is not null)
                    usedIds.Add(id);
            }
            int index = 1;
            string rid;
            do
            {
                rid = $"rId{index}";
                index++;
            }
            while (usedIds.Contains(rid));
            root.Add(new XElement(ns + "Relationship",
                new XAttribute("Id", rid),
                new XAttribute("Type", type),
                new XAttribute("Target", target)));
            return rid;
        }

        internal static void WriteThreadedPart(
            string sheetPath,
            IReadOnlyList<string> names,
            XDocument relationships,
            (string Part, string RelationshipId)? threaded,
            bool hasThreads,
            string? updatedData,
            XDocument types,
            Dictionary<string, byte[]> updates,
            List<string> removed,
            ref bool typesChanged)
        {
            if (hasThreads)
            {
                string part;
                if (threaded is not null)
                {
                    part = threaded.Value.Part;
                }
                else
                {
                    int index = 1;
                    do
                    {
                        part = $"xl/threadedComments/threadedComment{index}.xml";
                        index++;
                    }
                    while (names.Contains(part, StringComparer.Ordinal) || updates.ContainsKey(part));
                    AddRelationship(
                        relationships,
                        ThreadedRelationshipType,
                        CommentPartEditing.RelativeTarget(sheetPath, part));
                }
                updates[part] = Encoding.UTF8.GetBytes(updatedData
                    ?? throw new InvalidOperationException("Threaded comments data is missing."));
                typesChanged |= CommentPartEditing.AddContentTypeOverride(
                    types, part, ThreadedCommentsContentType);
                return;
            }
            if (threaded is null)
                return;
            string threadedPart = threaded.Value.Part;
            XElement root = relationships.Root!;
            XNamespace ns = root.Name.Namespace;
            XElement? relationship = root.Elements(ns + "Relationship")
                .FirstOrDefault(element => string.Equals(
                    element.Attribute("Id")?.Value, threaded.Value.RelationshipId, StringComparison.Ordinal));
            relationship?.Remove();
            updates.Remove(threadedPart);
            if (!removed.Contains(threadedPart))
                removed.Add(threadedPart);
            typesChanged |= CommentPartEditing.RemoveContentTypeOverride(types, threadedPart);
        }

        internal static void WritePeoplePart(
            Func<string, byte[]?> getPart,
            IReadOnlyList<string> sheetPaths,
            string sheetPath,
            IReadOnlyList<string> names,
            IReadOnlyDictionary<string, ThreadedPerson> existingPeople,
            (string Part, string RelationshipId)? peoplePart,
            IReadOnlyDictionary<string, ThreadedComment> updatedThreads,
            XDocument types,
            Dictionary<string, byte[]> updates,
            List<string> removed,
            string workbookRelationshipsPath,
            ref bool typesChanged)
        {
            var allThreads = new List<ThreadedComment>(updatedThreads.Values);
            foreach (string otherPath in sheetPaths)
            {
                if (string.Equals(otherPath, sheetPath, StringComparison.Ordinal))
                    continue;
                var otherThreaded = FindThreadedPart(getPart, otherPath);
                if (otherThreaded is not null)
                {
                    byte[] bytes = getPart(otherThreaded.Value.Part)
                        ?? throw new InvalidDataException("A threaded comments part is missing.");
                    allThreads.AddRange(
                        ReadThreadedComments(Encoding.UTF8.GetString(bytes), existingPeople).Values);
                }
            }
            Dictionary<string, ThreadedPerson> required = CollectPeople(allThreads);
            if (required.Count > 0)
            {
                string personPath;
                if (peoplePart is null)
                {
                    personPath = PersonsPartPath;
                    XDocument workbookRelationships = CommentPartEditing.LoadRelationships(
                        updates.TryGetValue(workbookRelationshipsPath, out byte[]? pending)
                            ? pending
                            : getPart(workbookRelationshipsPath));
                    AddRelationship(workbookRelationships, PersonRelationshipType, "persons/person.xml");
                    updates[workbookRelationshipsPath] =
                        UpdaterXmlUtils.SaveXDocument(workbookRelationships);
                }
                else
                {
                    personPath = peoplePart.Value.Part;
                }
                updates[personPath] = Encoding.UTF8.GetBytes(BuildPersonsXml(required));
                typesChanged |= CommentPartEditing.AddContentTypeOverride(
                    types, personPath, PersonsContentType);
                return;
            }
            if (peoplePart is null)
                return;
            string existingPersonPath = peoplePart.Value.Part;
            byte[]? relationshipsBytes = updates.TryGetValue(workbookRelationshipsPath, out byte[]? pendingBytes)
                ? pendingBytes
                : getPart(workbookRelationshipsPath);
            if (relationshipsBytes is not null)
            {
                XDocument workbookRelationships = CommentPartEditing.LoadRelationships(relationshipsBytes);
                XElement root = workbookRelationships.Root!;
                XNamespace ns = root.Name.Namespace;
                XElement? relationship = root.Elements(ns + "Relationship")
                    .FirstOrDefault(element => string.Equals(
                        element.Attribute("Id")?.Value, peoplePart.Value.RelationshipId, StringComparison.Ordinal));
                relationship?.Remove();
                if (root.HasElements)
                {
                    updates[workbookRelationshipsPath] = UpdaterXmlUtils.SaveXDocument(workbookRelationships);
                }
                else if (!removed.Contains(workbookRelationshipsPath))
                {
                    removed.Add(workbookRelationshipsPath);
                }
            }
            updates.Remove(existingPersonPath);
            if (!removed.Contains(existingPersonPath))
                removed.Add(existingPersonPath);
            typesChanged |= CommentPartEditing.RemoveContentTypeOverride(types, existingPersonPath);
            _ = names;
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
