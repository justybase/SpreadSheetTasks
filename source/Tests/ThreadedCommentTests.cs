using SpreadSheetTasks;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class ThreadedCommentTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-threaded-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static byte[] ReadEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    private static string ReadEntryText(string path, string name) => Encoding.UTF8.GetString(ReadEntry(path, name));

    private static bool HasEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        return archive.GetEntry(name) is not null;
    }

    private static XDocument LoadXmlEntry(string path, string name)
    {
        using var memory = new MemoryStream(ReadEntry(path, name));
        return XDocument.Load(memory);
    }

    private static Dictionary<string, byte[]> AllEntries(string path)
    {
        var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        using var archive = ZipFile.OpenRead(path);
        foreach (ZipArchiveEntry entry in archive.Entries)
        {
            using var stream = entry.Open();
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            result[entry.FullName] = memory.ToArray();
        }
        return result;
    }

    private static List<(int Id, int Offset, int Length)> ReadRecords(byte[] data)
    {
        var result = new List<(int, int, int)>();
        int i = 0;
        while (i < data.Length)
        {
            int id = ReadVarint(data, ref i);
            int length = ReadVarint(data, ref i);
            result.Add((id, i, length));
            i += length;
        }
        return result;
    }

    private static int ReadVarint(byte[] data, ref int i)
    {
        int value = 0;
        int shift = 0;
        while (true)
        {
            byte b = data[i++];
            value |= (b & 0x7F) << shift;
            if ((b & 0x80) == 0)
            {
                return value;
            }
            shift += 7;
        }
    }

    private static string ReadWideString(byte[] data, int payloadOffset, int payloadLength)
    {
        int chars = BitConverter.ToInt32(data, payloadOffset);
        Assert.True(chars * 2 <= payloadLength - 4);
        return Encoding.Unicode.GetString(data, payloadOffset + 4, chars * 2);
    }

    private static (string[] Authors, List<(int Author, int Row, int Column, string Text)> Comments) ParseXlsbComments(byte[] data)
    {
        var authors = new List<string>();
        var comments = new List<(int, int, int, string)>();
        int author = 0;
        int row = 0;
        int column = 0;
        string text = string.Empty;
        foreach (var record in ReadRecords(data))
        {
            if (record.Id == 0x278)
            {
                authors.Add(ReadWideString(data, record.Offset, record.Length));
            }
            else if (record.Id == 0x27B)
            {
                author = BitConverter.ToInt32(data, record.Offset);
                row = BitConverter.ToInt32(data, record.Offset + 4);
                column = BitConverter.ToInt32(data, record.Offset + 12);
            }
            else if (record.Id == 0x27D)
            {
                text = ReadWideString(data, record.Offset + 1, record.Length - 1);
            }
            else if (record.Id == 0x27C)
            {
                comments.Add((author, row, column, text));
            }
        }
        return (authors.ToArray(), comments);
    }

    private static byte[] PngHeader(int width, int height)
    {
        var data = new byte[24];
        new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }.CopyTo(data, 0);
        data[11] = 13;
        Encoding.ASCII.GetBytes("IHDR").CopyTo(data, 12);
        BinaryPrimitives.WriteUInt32BigEndian(data.AsSpan(16, 4), (uint)width);
        BinaryPrimitives.WriteUInt32BigEndian(data.AsSpan(20, 4), (uint)height);
        return data;
    }

    [Fact]
    public void ThreadedComment_ValidatesInputsAndReplyTree()
    {
        var thread = new ThreadedComment("Root", "Jan");
        Assert.Equal("Root", thread.Text);
        Assert.Equal("Jan", thread.Author);
        Assert.Null(thread.Created);
        Assert.False(thread.Resolved);
        Assert.Null(thread.Id);
        Assert.Null(thread.ParentId);
        Assert.Empty(thread.Replies);
        Assert.Equal(new[] { "Root" }, thread.Messages.Select(message => message.Text).ToArray());

        ThreadedComment reply = thread.Reply("  A reply\tline\n", "Ola", new DateTime(2026, 5, 2, 8, 0, 0));
        Assert.Same(reply, thread.Replies[0]);
        Assert.Equal(new[] { "Root", "  A reply\tline\n" }, thread.Messages.Select(message => message.Text).ToArray());
        Assert.Null(reply.ParentId);
        Assert.Equal(new DateTime(2026, 5, 2, 8, 0, 0), reply.Created);

        Assert.Equal(32767, new ThreadedComment(new string('a', 32767), "Jan").Text.Length);
        Assert.Throws<ArgumentException>(() => new ThreadedComment(new string('a', 32768), "Jan"));
        Assert.Throws<ArgumentException>(() => new ThreadedComment("bad\u0001", "Jan"));
        Assert.Throws<ArgumentException>(() => new ThreadedComment("ok", "bad\u0002"));
        Assert.Throws<ArgumentNullException>(() => new ThreadedComment(null!, "Jan"));
        Assert.Throws<ArgumentNullException>(() => new ThreadedComment("ok", null!));
        Assert.Throws<ArgumentException>(() => new ThreadedComment("ok", "Jan", id: "   "));
        Assert.Throws<ArgumentException>(() => new ThreadedComment("ok", "Jan", replies: [null!]));
        Assert.Throws<ArgumentNullException>(() => thread.Text = null!);
        Assert.Throws<ArgumentNullException>(() => thread.Author = null!);
        Assert.Throws<ArgumentException>(() => thread.Id = "");

        var nested = new ThreadedComment("reply", "Ola");
        nested.Reply("another", "Piotr");
        Assert.Throws<ArgumentException>(() => new ThreadedComment("root", "Jan", replies: [nested]));

        var resolvedReply = new ThreadedComment("reply", "Ola", resolved: true);
        Assert.Throws<ArgumentException>(() => new ThreadedComment("root", "Jan", replies: [resolvedReply]));

        var broken = new ThreadedComment("root", "Jan");
        broken.Replies.Add(new ThreadedComment("reply", "Ola", resolved: true));
        Assert.Throws<ArgumentException>(() => new ThreadedComment("other", "Jan", replies: broken.Replies));
        broken.Replies.Clear();
        broken.Replies.Add(null!);
        Assert.Throws<ArgumentException>(() => broken.ValidateTree());
    }

    [Fact]
    public void Writers_WriteThreadedCommentsPeopleCompanionsAndRelationships()
    {
        string dir = NewTempDir();
        try
        {
            const string otherText = "Second sheet \u017c\u00f3\u0142\u0107 _x0041_ <&>";
            const string otherReplyText = "  Reply \u017baneta\t\n";
            const string expectedXlsxRoot = "{AC9B1F3C-0E2C-5867-8079-DA8BE0B7777F}";
            const string expectedXlsxReply = "{5AFF3574-4E8E-5502-B267-944930E04DFB}";
            const string expectedXlsxSecond = "{379AE5B8-9B1B-534B-BEB4-CC5E6004CC31}";
            const string expectedXlsbRoot = "{970945C4-716E-5BDE-BE3C-A88283629355}";
            const string expectedXlsbReply = "{CB024801-DD6B-5C54-9509-802146B73435}";
            const string expectedXlsbSecond = "{982590F7-2ED7-5B10-882E-3AC90639D67F}";
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                var created = new DateTime(2026, 5, 1, 12, 30, 15, 250);
                var replyCreated = new DateTime(2026, 5, 2, 8, 0, 0);
                var first = new ThreadedComment("Confirm the amount", "Jan", created, resolved: true);
                ThreadedComment firstReply = first.Reply("Confirmed", "Ola", replyCreated);
                var second = new ThreadedComment("Merged check", "Ewa");
                var other = new ThreadedComment(otherText, "Jan");
                ThreadedComment otherReply = other.Reply(otherReplyText, "\u017baneta");

                string path = Path.Combine(dir, "threads." + extension);
                using (ExcelWriter writer = ExcelWriter.CreateWriter(path))
                {
                    writer.AddSheet("Data");
                    writer.WriteSheet(new object?[][] { ["Header"], [10] }, new SheetOptions
                    {
                        Comments = new Dictionary<string, Comment> { ["B1"] = new Comment("classic", "Ann") },
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A2"] = first, ["B2"] = second },
                    }, headers: false);
                    writer.AddSheet("Other");
                    writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = other },
                    });
                }

                string rootId = extension == "xlsx" ? expectedXlsxRoot : expectedXlsbRoot;
                string replyId = extension == "xlsx" ? expectedXlsxReply : expectedXlsbReply;
                string secondId = extension == "xlsx" ? expectedXlsxSecond : expectedXlsbSecond;
                Assert.Equal(rootId, first.Id);
                Assert.Equal(replyId, firstReply.Id);
                Assert.Equal(rootId, firstReply.ParentId);
                Assert.Equal(secondId, second.Id);
                Assert.Equal(other.Id, otherReply.ParentId);
                Assert.StartsWith("{", other.Id!, StringComparison.Ordinal);
                Assert.EndsWith("}", other.Id!, StringComparison.Ordinal);

                XDocument threadedData = LoadXmlEntry(path, "xl/threadedComments/threadedComment1.xml");
                XNamespace t = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
                XNamespace x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                List<XElement> dataMessages = threadedData.Root!.Elements(t + "threadedComment").ToList();
                Assert.Equal(3, dataMessages.Count);
                Assert.Equal(new[] { "A2", "A2", "B2" }, dataMessages.Select(node => node.Attribute("ref")!.Value).ToArray());
                Assert.Equal(rootId, dataMessages[0].Attribute("id")!.Value);
                Assert.Equal("2026-05-01T12:30:15.250", dataMessages[0].Attribute("dT")!.Value);
                Assert.Equal("1", dataMessages[0].Attribute("done")!.Value);
                Assert.Null(dataMessages[0].Attribute("parentId"));
                Assert.Equal("Confirm the amount", dataMessages[0].Element(t + "text")!.Value);
                Assert.Equal(replyId, dataMessages[1].Attribute("id")!.Value);
                Assert.Equal(rootId, dataMessages[1].Attribute("parentId")!.Value);
                Assert.Equal("2026-05-02T08:00:00.000", dataMessages[1].Attribute("dT")!.Value);
                Assert.Null(dataMessages[1].Attribute("done"));
                Assert.Equal("Confirmed", dataMessages[1].Element(t + "text")!.Value);
                Assert.Equal(secondId, dataMessages[2].Attribute("id")!.Value);
                Assert.Null(dataMessages[2].Attribute("dT"));
                Assert.Null(dataMessages[2].Attribute("done"));
                Assert.Equal("{6CFBE790-3634-503F-948F-331FD92A0118}", dataMessages[2].Attribute("personId")!.Value);

                XDocument threadedOther = LoadXmlEntry(path, "xl/threadedComments/threadedComment2.xml");
                List<XElement> otherMessages = threadedOther.Root!.Elements(t + "threadedComment").ToList();
                Assert.Equal(2, otherMessages.Count);
                Assert.Equal("A1", otherMessages[0].Attribute("ref")!.Value);
                Assert.Equal(other.Id, otherMessages[0].Attribute("id")!.Value);
                Assert.Null(otherMessages[0].Attribute("dT"));
                Assert.Null(otherMessages[0].Element(t + "text")!.Attribute(XNamespace.Xml + "space"));
                Assert.Equal("Second sheet \u017c\u00f3\u0142\u0107 _x005F_x0041_ <&>", otherMessages[0].Element(t + "text")!.Value);
                Assert.Equal("preserve", otherMessages[1].Element(t + "text")!.Attribute(XNamespace.Xml + "space")!.Value);
                Assert.Equal(otherReplyText, otherMessages[1].Element(t + "text")!.Value);

                XDocument persons = LoadXmlEntry(path, "xl/persons/person.xml");
                List<XElement> personNodes = persons.Root!.Elements(t + "person").ToList();
                Assert.Equal(new[] { "Ewa", "Jan", "Ola", "\u017baneta" }, personNodes.Select(node => node.Attribute("displayName")!.Value).ToArray());
                XElement jan = personNodes[1];
                Assert.Equal("{DE195E39-E40B-5ECF-843E-AC826221F4C9}", jan.Attribute("id")!.Value);
                Assert.Equal("db5374fe501356e5974d4a497c7a7f34", jan.Attribute("userId")!.Value);
                Assert.Equal("None", jan.Attribute("providerId")!.Value);

                string contentTypes = ReadEntryText(path, "[Content_Types].xml");
                Assert.Contains("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>", contentTypes);
                Assert.Contains("/xl/threadedComments/threadedComment1.xml\" ContentType=\"application/vnd.ms-excel.threadedcomments+xml\"", contentTypes);
                Assert.Contains("/xl/threadedComments/threadedComment2.xml\" ContentType=\"application/vnd.ms-excel.threadedcomments+xml\"", contentTypes);
                Assert.Contains("/xl/persons/person.xml\" ContentType=\"application/vnd.ms-excel.person+xml\"", contentTypes);

                if (extension == "xlsx")
                {
                    XDocument comments1 = LoadXmlEntry(path, "xl/comments/comment1.xml");
                    Assert.Equal(new[] { "Ann", "tc={" + rootId[1..], "tc={" + secondId[1..] },
                        comments1.Root!.Element(x + "authors")!.Elements(x + "author").Select(e => e.Value).ToArray());
                    List<XElement> notes = comments1.Root!.Element(x + "commentList")!.Elements(x + "comment").ToList();
                    Assert.Equal(new[] { "B1", "A2", "B2" }, notes.Select(e => e.Attribute("ref")!.Value).ToArray());
                    Assert.Equal(new[] { "0", "1", "2" }, notes.Select(e => e.Attribute("authorId")!.Value).ToArray());
                    string companion = notes[1].Element(x + "text")!.Element(x + "t")!.Value;
                    Assert.Contains("[Threaded comment]", companion);
                    Assert.Contains("Confirm the amount", companion);
                    Assert.Contains("\n\nOla:\n    Confirmed", companion);

                    XDocument comments2 = LoadXmlEntry(path, "xl/comments/comment2.xml");
                    XElement otherNote = comments2.Root!.Element(x + "commentList")!.Element(x + "comment")!;
                    Assert.Equal("A1", otherNote.Attribute("ref")!.Value);
                    Assert.Equal("tc=" + other.Id, comments2.Root!.Element(x + "authors")!.Element(x + "author")!.Value);
                    Assert.Contains("_x005F_x0041_ <&>", otherNote.Element(x + "text")!.Element(x + "t")!.Value);
                    Assert.Contains("\u017baneta:\n    " + otherReplyText, otherNote.Element(x + "text")!.Element(x + "t")!.Value);

                    XDocument sheet1 = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
                    XNamespace rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                    Assert.Equal("rId2", sheet1.Root!.Element(x + "legacyDrawing")!.Attribute(rel + "id")!.Value);
                    string rels1 = ReadEntryText(path, "xl/worksheets/_rels/sheet1.xml.rels");
                    Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.xml\"", rels1);
                    Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", rels1);
                    Assert.Contains("Id=\"rId3\" Type=\"http://schemas.microsoft.com/office/2017/10/relationships/threadedComment\" Target=\"../threadedComments/threadedComment1.xml\"", rels1);
                    string workbookRels = ReadEntryText(path, "xl/_rels/workbook.xml.rels");
                    Assert.Contains("Type=\"http://schemas.microsoft.com/office/2017/10/relationships/person\" Target=\"persons/person.xml\"", workbookRels);
                    Assert.True(workbookRels.IndexOf("sharedStrings", StringComparison.Ordinal) < workbookRels.IndexOf("relationships/person", StringComparison.Ordinal));
                }
                else
                {
                    byte[] commentsBin = ReadEntry(path, "xl/comments/comment1.bin");
                    var (authors, notes) = ParseXlsbComments(commentsBin);
                    Assert.Equal(new[] { "Ann", "tc=" + rootId, "tc=" + secondId }, authors);
                    Assert.Equal(3, notes.Count);
                    Assert.Equal((0, 0, 1), (notes[0].Author, notes[0].Row, notes[0].Column));
                    Assert.Equal("classic", notes[0].Text);
                    Assert.Equal((1, 1, 0), (notes[1].Author, notes[1].Row, notes[1].Column));
                    Assert.Contains("Confirm the amount", notes[1].Text);
                    Assert.Contains("\n\nOla:\n    Confirmed", notes[1].Text);
                    Assert.Equal((2, 1, 1), (notes[2].Author, notes[2].Row, notes[2].Column));
                    Assert.Contains("Merged check", notes[2].Text);

                    byte[] sheetBin = ReadEntry(path, "xl/worksheets/sheet1.bin");
                    var legacy = Assert.Single(ReadRecords(sheetBin), r => r.Id == 0x227);
                    Assert.Equal("rId3", ReadWideString(sheetBin, legacy.Offset, legacy.Length));
                    string rels1 = ReadEntryText(path, "xl/worksheets/_rels/sheet1.bin.rels");
                    Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", rels1);
                    Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.bin\"", rels1);
                    Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", rels1);
                    Assert.Contains("Id=\"rId4\" Type=\"http://schemas.microsoft.com/office/2017/10/relationships/threadedComment\" Target=\"../threadedComments/threadedComment1.xml\"", rels1);
                    string workbookRels = ReadEntryText(path, "xl/_rels/workbook.bin.rels");
                    Assert.Contains("Type=\"http://schemas.microsoft.com/office/2017/10/relationships/person\" Target=\"persons/person.xml\"", workbookRels);
                }
                Assert.Equal(3, ReadEntryText(path, "xl/drawings/commentsDrawing1.vml").Split("<v:shape ").Length - 1);
                Assert.Equal(1, ReadEntryText(path, "xl/drawings/commentsDrawing2.vml").Split("<v:shape ").Length - 1);
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ThreadedOnlySheetsCreateCompanionCommentsAndVmlParts()
    {
        string dir = NewTempDir();
        try
        {
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string path = Path.Combine(dir, "mixed." + extension);
                var thread = new ThreadedComment("  Padded\ttext\n", "Jan", id: "custom-id");
                ThreadedComment reply;
                using (ExcelWriter writer = ExcelWriter.CreateWriter(path))
                {
                    writer.AddSheet("Inbox");
                    reply = thread.Reply("reply", "Ola");
                    writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["C4"] = thread },
                    });
                    writer.AddSheet("Notes");
                    writer.WriteSheet(new object?[][] { ["y"] }, new SheetOptions
                    {
                        Comments = new Dictionary<string, Comment> { ["B1"] = new Comment("note", "Ann") },
                    });
                    writer.AddSheet("Plain");
                    writer.WriteSheet(new object?[][] { ["plain"] });
                }
                Assert.Equal("{custom-id}", thread.Id);
                Assert.Equal("{custom-id}", reply.ParentId);

                Assert.True(HasEntry(path, "xl/threadedComments/threadedComment1.xml"));
                Assert.False(HasEntry(path, "xl/threadedComments/threadedComment2.xml"));
                Assert.False(HasEntry(path, "xl/threadedComments/threadedComment3.xml"));
                Assert.True(HasEntry(path, extension == "xlsx" ? "xl/comments/comment1.xml" : "xl/comments/comment1.bin"));
                Assert.True(HasEntry(path, extension == "xlsx" ? "xl/comments/comment2.xml" : "xl/comments/comment2.bin"));
                Assert.False(HasEntry(path, extension == "xlsx" ? "xl/comments/comment3.xml" : "xl/comments/comment3.bin"));
                Assert.True(HasEntry(path, "xl/drawings/commentsDrawing1.vml"));
                Assert.True(HasEntry(path, "xl/drawings/commentsDrawing2.vml"));
                Assert.False(HasEntry(path, "xl/drawings/commentsDrawing3.vml"));
                Assert.True(HasEntry(path, "xl/persons/person.xml"));

                XDocument threaded = LoadXmlEntry(path, "xl/threadedComments/threadedComment1.xml");
                XNamespace t = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
                List<XElement> messages = threaded.Root!.Elements(t + "threadedComment").ToList();
                Assert.Equal(2, messages.Count);
                Assert.Equal("{custom-id}", messages[0].Attribute("id")!.Value);
                Assert.Equal("{custom-id}", messages[1].Attribute("parentId")!.Value);
                XElement rootText = messages[0].Element(t + "text")!;
                Assert.Equal("preserve", rootText.Attribute(XNamespace.Xml + "space")!.Value);
                Assert.Equal("  Padded\ttext\n", rootText.Value);

                XDocument persons = LoadXmlEntry(path, "xl/persons/person.xml");
                Assert.Equal(new[] { "Jan", "Ola" },
                    persons.Root!.Elements(t + "person").Select(e => e.Attribute("displayName")!.Value).ToArray());

                if (extension == "xlsx")
                {
                    XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                    XDocument comments1 = LoadXmlEntry(path, "xl/comments/comment1.xml");
                    List<XElement> notes1 = comments1.Root!.Element(main + "commentList")!.Elements(main + "comment").ToList();
                    Assert.Single(notes1);
                    Assert.Equal("C4", notes1[0].Attribute("ref")!.Value);
                    Assert.Equal("tc={custom-id}", comments1.Root!.Element(main + "authors")!.Element(main + "author")!.Value);
                    Assert.Contains("  Padded\ttext\n", notes1[0].Element(main + "text")!.Element(main + "t")!.Value);
                    string sheet1 = ReadEntryText(path, "xl/worksheets/sheet1.xml");
                    Assert.Contains("<legacyDrawing r:id=\"rId2\"/>", sheet1);
                    string sheet1Rels = ReadEntryText(path, "xl/worksheets/_rels/sheet1.xml.rels");
                    Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.xml\"", sheet1Rels);
                    Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", sheet1Rels);
                    Assert.Contains("Id=\"rId3\" Type=\"http://schemas.microsoft.com/office/2017/10/relationships/threadedComment\" Target=\"../threadedComments/threadedComment1.xml\"", sheet1Rels);
                    string sheet2Rels = ReadEntryText(path, "xl/worksheets/_rels/sheet2.xml.rels");
                    Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment2.xml\"", sheet2Rels);
                    Assert.DoesNotContain("threadedComment", sheet2Rels);
                    Assert.False(HasEntry(path, "xl/worksheets/_rels/sheet3.xml.rels"));
                }
                else
                {
                    XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                    byte[] sheet1Bin = ReadEntry(path, "xl/worksheets/sheet1.bin");
                    var legacy = Assert.Single(ReadRecords(sheet1Bin), r => r.Id == 0x227);
                    Assert.Equal("rId3", ReadWideString(sheet1Bin, legacy.Offset, legacy.Length));
                    string sheet1Rels = ReadEntryText(path, "xl/worksheets/_rels/sheet1.bin.rels");
                    Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.bin\"", sheet1Rels);
                    Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", sheet1Rels);
                    Assert.Contains("Id=\"rId4\" Type=\"http://schemas.microsoft.com/office/2017/10/relationships/threadedComment\" Target=\"../threadedComments/threadedComment1.xml\"", sheet1Rels);
                    string sheet2Rels = ReadEntryText(path, "xl/worksheets/_rels/sheet2.bin.rels");
                    Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment2.bin\"", sheet2Rels);
                    Assert.DoesNotContain("threadedComment", sheet2Rels);
                    byte[] sheet3Bin = ReadEntry(path, "xl/worksheets/sheet3.bin");
                    Assert.DoesNotContain(ReadRecords(sheet3Bin), r => r.Id == 0x227);
                    string sheet3Rels = ReadEntryText(path, "xl/worksheets/_rels/sheet3.bin.rels");
                    Assert.Contains("Id=\"rId1\"", sheet3Rels);
                    Assert.DoesNotContain("comments", sheet3Rels);
                    Assert.DoesNotContain("threadedComment", sheet3Rels);
                    var (authors, notes) = ParseXlsbComments(ReadEntry(path, "xl/comments/comment1.bin"));
                    Assert.Equal(new[] { "tc={custom-id}" }, authors);
                    Assert.Single(notes);
                    Assert.Equal((0, 3, 2), (notes[0].Author, notes[0].Row, notes[0].Column));
                    Assert.Contains("  Padded\ttext\n", notes[0].Text);
                    var (notes2Authors, notes2) = ParseXlsbComments(ReadEntry(path, "xl/comments/comment2.bin"));
                    Assert.Equal(new[] { "Ann" }, notes2Authors);
                    Assert.Single(notes2);
                    Assert.Equal("note", notes2[0].Text);
                    Assert.Equal(1, ReadEntryText(path, "xl/drawings/commentsDrawing2.vml").Split("<v:shape ").Length - 1);
                    Assert.Equal(1, ReadEntryText(path, "xl/drawings/commentsDrawing1.vml").Split("<v:shape ").Length - 1);
                }
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ThreadedCommentsFollowDrawingAndPrecedeTableParts()
    {
        string dir = NewTempDir();
        try
        {
            byte[] png = PngHeader(20, 10);
            string xlsx = Path.Combine(dir, "mixed.xlsx");
            using (var writer = new XlsxWriter(xlsx))
            {
                var thread = new ThreadedComment("thread", "Jan");
                thread.Reply("reply", "Ola");
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["name", "qty", "link"],
                    ["a", 1, new Hyperlink("https://example.com/a", text: "a")],
                    ["b", 2, new Hyperlink("https://example.com/b", text: "b")],
                }, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:C3")],
                    Images = [new Image(png, anchor: "E2")],
                    ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = thread },
                }, headers: false);
            }
            string sheetXml = ReadEntryText(xlsx, "xl/worksheets/sheet1.xml");
            string sheetRels = ReadEntryText(xlsx, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\"", sheetRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/a\"", sheetRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/b\"", sheetRels);
            Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", sheetRels);
            Assert.Contains("Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.xml\"", sheetRels);
            Assert.Contains("Id=\"rId6\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", sheetRels);
            Assert.Contains("Id=\"rId7\" Type=\"http://schemas.microsoft.com/office/2017/10/relationships/threadedComment\" Target=\"../threadedComments/threadedComment1.xml\"", sheetRels);
            Assert.Contains("<drawing r:id=\"rId4\"/>", sheetXml);
            Assert.Contains("<legacyDrawing r:id=\"rId6\"/>", sheetXml);
            Assert.True(sheetXml.IndexOf("<drawing ", StringComparison.Ordinal) < sheetXml.IndexOf("<legacyDrawing ", StringComparison.Ordinal));
            Assert.True(sheetXml.IndexOf("<legacyDrawing ", StringComparison.Ordinal) < sheetXml.IndexOf("<tableParts ", StringComparison.Ordinal));
            string workbookRels = ReadEntryText(xlsx, "xl/_rels/workbook.xml.rels");
            Assert.Contains("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"", workbookRels);
            Assert.Contains("Type=\"http://schemas.microsoft.com/office/2017/10/relationships/person\" Target=\"persons/person.xml\"", workbookRels);
            Assert.True(workbookRels.IndexOf("theme/theme1.xml", StringComparison.Ordinal) < workbookRels.IndexOf("persons/person.xml", StringComparison.Ordinal));

            string xlsb = Path.Combine(dir, "mixed.xlsb");
            using (var writer = new XlsbWriter(xlsb))
            {
                var thread = new ThreadedComment("thread", "Jan");
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["name", "qty"],
                    ["a", 1],
                    ["b", 2],
                }, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                    Images = [new Image(png, anchor: "E2")],
                    ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = thread },
                }, headers: false);
            }
            string xlsbRels = ReadEntryText(xlsb, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", xlsbRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\"", xlsbRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", xlsbRels);
            Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.bin\"", xlsbRels);
            Assert.Contains("Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", xlsbRels);
            Assert.Contains("Id=\"rId6\" Type=\"http://schemas.microsoft.com/office/2017/10/relationships/threadedComment\" Target=\"../threadedComments/threadedComment1.xml\"", xlsbRels);
            byte[] sheetBin = ReadEntry(xlsb, "xl/worksheets/sheet1.bin");
            List<(int Id, int Offset, int Length)> records = ReadRecords(sheetBin);
            var drawing = Assert.Single(records, r => r.Id == 0x226);
            Assert.Equal("rId3", ReadWideString(sheetBin, drawing.Offset, drawing.Length));
            var legacy = Assert.Single(records, r => r.Id == 0x227);
            Assert.Equal("rId5", ReadWideString(sheetBin, legacy.Offset, legacy.Length));
            int listParts = records.First(r => r.Id == 0x294).Offset;
            Assert.True(drawing.Offset < legacy.Offset);
            Assert.True(legacy.Offset < listParts);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ValidateThreadedOptionsBeforeRows()
    {
        string dir = NewTempDir();
        try
        {
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string path = Path.Combine(dir, "validation." + extension);
                using (ExcelWriter writer = ExcelWriter.CreateWriter(path))
                {
                    writer.AddSheet("Data");
                    var conflict = new SheetOptions
                    {
                        Comments = new Dictionary<string, Comment> { ["A1"] = new Comment("note", "Ann") },
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = new ThreadedComment("thread", "Jan") },
                    };
                    ArgumentException both = Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, conflict));
                    Assert.Contains("cell A1 cannot hold both a note and a threaded comment", both.Message);

                    var duplicateRef = new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment>
                        {
                            ["a1"] = new ThreadedComment("one", "Jan"),
                            ["$A$1"] = new ThreadedComment("two", "Ola"),
                        },
                    };
                    ArgumentException dup = Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, duplicateRef));
                    Assert.Contains("duplicate threaded comment reference: A1", dup.Message);

                    var duplicateIdThread = new ThreadedComment("two", "Ola");
                    duplicateIdThread.Reply("reply", "Ewa", id: "same-id");
                    var duplicateId = new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment>
                        {
                            ["A1"] = new ThreadedComment("one", "Jan", id: "same-id"),
                            ["B1"] = duplicateIdThread,
                        },
                    };
                    Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, duplicateId));

                    foreach (string invalid in new[] { "A0", "A1:B2", "XFE1", "A1048577", "Data!A1" })
                    {
                        var options = new SheetOptions
                        {
                            ThreadedComments = new Dictionary<string, ThreadedComment> { [invalid] = new ThreadedComment("text", "Jan") },
                        };
                        Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, options));
                    }
                    Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = null! },
                    }));

                    var broken = new ThreadedComment("root", "Jan");
                    broken.Replies.Add(new ThreadedComment("reply", "Ola", resolved: true));
                    Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = broken },
                    }));

                    var nestedReply = new ThreadedComment("reply", "Ola");
                    nestedReply.Reply("nested", "Ewa");
                    var parent = new ThreadedComment("root", "Jan");
                    parent.Replies.Add(nestedReply);
                    Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = parent },
                    }));

                    if (extension == "xlsx")
                    {
                        var merged = new SheetOptions
                        {
                            Merges = ["A1:B2"],
                            ThreadedComments = new Dictionary<string, ThreadedComment> { ["B2"] = new ThreadedComment("text", "Jan") },
                        };
                        ArgumentException mergeError = Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { [1] }, merged));
                        Assert.Contains("threaded comments on merged cells must use the top-left cell", mergeError.Message);
                    }

                    var validOptions = new SheetOptions
                    {
                        Comments = new Dictionary<string, Comment> { ["B1"] = new Comment("note", "Ann") },
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = new ThreadedComment("ok", "Jan") },
                    };
                    writer.WriteSheet(new object?[][] { [1] }, validOptions, headers: false);
                }

                Assert.True(HasEntry(path, "xl/threadedComments/threadedComment1.xml"));
                Assert.True(HasEntry(path, extension == "xlsx" ? "xl/comments/comment1.xml" : "xl/comments/comment1.bin"));
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ThreadedSaveFailureIsAtomic()
    {
        string dir = NewTempDir();
        try
        {
            string tooLong = new string('a', 32767);
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string path = Path.Combine(dir, "atomic." + extension);
                File.WriteAllText(path, "SENTINEL", new UTF8Encoding(false));
                Assert.Throws<ArgumentException>(() =>
                {
                    using ExcelWriter writer = ExcelWriter.CreateWriter(path);
                    writer.AddSheet("Data");
                    writer.WriteSheet(new object?[][] { [1] }, new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment>
                        {
                            ["A1"] = new ThreadedComment(tooLong, "Jan"),
                        },
                    }, headers: false);
                });
                Assert.Equal("SENTINEL", File.ReadAllText(path, Encoding.UTF8));
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ThreadedCommentsWorkInNonMemoryModeAndStreams()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "nonmemory.xlsx");
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                var thread = new ThreadedComment("Root", "Jan");
                thread.Reply("Reply", "Ola");
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = thread },
                });
            }
            Assert.True(HasEntry(path, "xl/threadedComments/threadedComment1.xml"));
            Assert.True(HasEntry(path, "xl/persons/person.xml"));
            Assert.True(HasEntry(path, "xl/comments/comment1.xml"));
            Assert.Contains("<legacyDrawing r:id=\"rId2\"/>", ReadEntryText(path, "xl/worksheets/sheet1.xml"));

            var stream = new MemoryStream();
            using (var writer = new XlsxWriter(stream, leaveExcelArchiveOpen: true))
            {
                var thread = new ThreadedComment("Stream root", "Jan", id: "fixed");
                thread.Reply("Stream reply", "Ola");
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = thread },
                });
            }
            using var archive = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read);
            Assert.NotNull(archive.GetEntry("xl/threadedComments/threadedComment1.xml"));
            Assert.NotNull(archive.GetEntry("xl/persons/person.xml"));
            using var threadedStream = archive.GetEntry("xl/threadedComments/threadedComment1.xml")!.Open();
            using var reader = new StreamReader(threadedStream, Encoding.UTF8);
            string xml = reader.ReadToEnd();
            Assert.Contains("id=\"{fixed}\"", xml);
            Assert.Contains("parentId=\"{fixed}\"", xml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ThreadedCommentsAndPeopleAreDeterministic()
    {
        string dir = NewTempDir();
        try
        {
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string firstPath = Path.Combine(dir, "first." + extension);
                string secondPath = Path.Combine(dir, "second." + extension);
                foreach (string path in new[] { firstPath, secondPath })
                {
                    using ExcelWriter writer = ExcelWriter.CreateWriter(path);
                    var thread = new ThreadedComment("Root", "Jan", new DateTime(2026, 5, 1, 12, 30, 15, 250), resolved: true);
                    thread.Reply("Reply", "Ola");
                    writer.AddSheet("Data");
                    writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                    {
                        ThreadedComments = new Dictionary<string, ThreadedComment> { ["A1"] = thread },
                    });
                }
                Dictionary<string, byte[]> first = AllEntries(firstPath);
                Dictionary<string, byte[]> second = AllEntries(secondPath);
                Assert.Equal(first.Keys.OrderBy(name => name, StringComparer.Ordinal), second.Keys.OrderBy(name => name, StringComparer.Ordinal));
                foreach (var pair in first)
                {
                    Assert.Equal(pair.Value, second[pair.Key]);
                }
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
