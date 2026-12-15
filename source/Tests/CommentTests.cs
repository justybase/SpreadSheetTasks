using SpreadSheetTasks;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class CommentTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-comments-" + Guid.NewGuid().ToString("N"));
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

    private static List<string> ZipNames(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        return archive.Entries.Select(entry => entry.FullName).ToList();
    }

    private static XDocument LoadXmlEntry(string path, string name)
    {
        using var memory = new MemoryStream(ReadEntry(path, name));
        return XDocument.Load(memory);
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
    public void Comment_ValidatesInputs()
    {
        var plain = new Comment("hello", "Jan");
        Assert.Equal("hello", plain.Text);
        Assert.Equal("Jan", plain.Author);
        Assert.Equal(144, plain.Width);
        Assert.Equal(79, plain.Height);
        var sized = new Comment("note", "Ola", 300, 120);
        Assert.Equal(300, sized.Width);
        Assert.Equal(120, sized.Height);

        Assert.Equal(32767, new Comment(new string('a', 32767), "Jan").Text.Length);
        Assert.Throws<ArgumentException>(() => new Comment(new string('a', 32768), "Jan"));
        Assert.Throws<ArgumentException>(() => new Comment("x", "Jan", 0));
        Assert.Throws<ArgumentException>(() => new Comment("x", "Jan", -1));
        Assert.Throws<ArgumentException>(() => new Comment("x", "Jan", double.NaN));
        Assert.Throws<ArgumentException>(() => new Comment("x", "Jan", double.PositiveInfinity));
        Assert.Throws<ArgumentException>(() => new Comment("x", "Jan", height: 0));
        Assert.Throws<ArgumentException>(() => new Comment("x", "Jan", height: double.NaN));
        Assert.Throws<ArgumentException>(() => new Comment("bad\u0001", "Jan"));
        Assert.Throws<ArgumentException>(() => new Comment("ok", "bad\u0002"));
        Assert.Throws<ArgumentNullException>(() => new Comment(null!, "Jan"));
        Assert.Throws<ArgumentNullException>(() => new Comment("ok", null!));
    }

    [Fact]
    public void Writers_WriteClassicCommentsVmlAndRelationships()
    {
        string dir = NewTempDir();
        try
        {
            const string firstText = "Za\u017c\u00f3\u0142\u0107 <&>\n next _x0041_";
            var comments = new Dictionary<string, Comment>
            {
                ["A1"] = new Comment(firstText, "Jan & Ola", 300, 120),
                ["C8"] = new Comment("empty cell", "Jan & Ola"),
                ["B2"] = new Comment("second", "\u017baneta"),
            };
            string xlsx = Path.Combine(dir, "notes.xlsx");
            string xlsb = Path.Combine(dir, "notes.xlsb");
            foreach (string path in new[] { xlsx, xlsb })
            {
                using ExcelWriter writer = ExcelWriter.CreateWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["Header"], [10] }, new SheetOptions { Comments = comments });
                writer.AddSheet("Other");
                writer.WriteSheet(new object?[][] { ["unchanged"] });
            }

            foreach (string path in new[] { xlsx, xlsb })
            {
                List<string> names = ZipNames(path);
                Assert.Contains("xl/drawings/commentsDrawing1.vml", names);
                Assert.DoesNotContain("xl/drawings/commentsDrawing2.vml", names);
                string contentTypes = ReadEntryText(path, "[Content_Types].xml");
                Assert.Contains("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>", contentTypes);
                Assert.Contains("xl/comments/comment1.", contentTypes);
                Assert.DoesNotContain("comment2.", contentTypes);

                XDocument vml = LoadXmlEntry(path, "xl/drawings/commentsDrawing1.vml");
                XNamespace v = "urn:schemas-microsoft-com:vml";
                XNamespace x = "urn:schemas-microsoft-com:office:excel";
                List<XElement> shapes = vml.Root!.Elements(v + "shape").ToList();
                Assert.Equal(3, shapes.Count);
                Assert.Equal(new[] { "_x0000_s1025", "_x0000_s1026", "_x0000_s1027" },
                    shapes.Select(shape => shape.Attribute("id")!.Value).ToArray());
                Assert.All(shapes, shape => Assert.Equal("#_xlspy_t202", shape.Attribute("type")!.Value));
                Assert.Contains("width:225pt;height:90pt", shapes[0].Attribute("style")!.Value);
                Assert.Contains("width:108pt;height:59.25pt", shapes[1].Attribute("style")!.Value);
                Assert.Equal("0", shapes[0].Element(x + "ClientData")!.Element(x + "Row")!.Value);
                Assert.Equal("0", shapes[0].Element(x + "ClientData")!.Element(x + "Column")!.Value);
                Assert.Equal("7", shapes[1].Element(x + "ClientData")!.Element(x + "Row")!.Value);
                Assert.Equal("2", shapes[1].Element(x + "ClientData")!.Element(x + "Column")!.Value);
                Assert.Equal("1", shapes[2].Element(x + "ClientData")!.Element(x + "Row")!.Value);
                Assert.Equal("1", shapes[2].Element(x + "ClientData")!.Element(x + "Column")!.Value);
            }
            Assert.Equal(
                ReadEntryText(xlsx, "xl/drawings/commentsDrawing1.vml"),
                ReadEntryText(xlsb, "xl/drawings/commentsDrawing1.vml"));

            XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            XDocument commentsXml = LoadXmlEntry(xlsx, "xl/comments/comment1.xml");
            Assert.Equal(new[] { "Jan & Ola", "\u017baneta" },
                commentsXml.Root!.Element(main + "authors")!.Elements(main + "author").Select(e => e.Value).ToArray());
            List<XElement> commentNodes = commentsXml.Root!.Element(main + "commentList")!.Elements(main + "comment").ToList();
            Assert.Equal(3, commentNodes.Count);
            Assert.Equal(new[] { "A1", "C8", "B2" }, commentNodes.Select(e => e.Attribute("ref")!.Value).ToArray());
            Assert.Equal(new[] { "0", "0", "1" }, commentNodes.Select(e => e.Attribute("authorId")!.Value).ToArray());
            Assert.Equal(
                "Za\u017c\u00f3\u0142\u0107 <&>\n next _x005F_x0041_",
                commentNodes[0].Element(main + "text")!.Element(main + "t")!.Value);
            Assert.Equal("empty cell", commentNodes[1].Element(main + "text")!.Element(main + "t")!.Value);

            XDocument sheet1 = LoadXmlEntry(xlsx, "xl/worksheets/sheet1.xml");
            XElement legacy = sheet1.Root!.Element(main + "legacyDrawing")!;
            Assert.Equal("rId2", legacy.Attribute(rel + "id")!.Value);
            string xlsxRels = ReadEntryText(xlsx, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.xml\"", xlsxRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", xlsxRels);
            Assert.False(HasEntry(xlsx, "xl/worksheets/_rels/sheet2.xml.rels"));

            byte[] commentsBin = ReadEntry(xlsb, "xl/comments/comment1.bin");
            List<(int Id, int Offset, int Length)> binRecords = ReadRecords(commentsBin);
            Assert.Equal(
                new[] { 0x274, 0x276, 0x278, 0x278, 0x277, 0x279, 0x27B, 0x27D, 0x27C, 0x27B, 0x27D, 0x27C, 0x27B, 0x27D, 0x27C, 0x27A, 0x275 },
                binRecords.Select(r => r.Id).ToArray());
            var authorRecords = binRecords.Where(r => r.Id == 0x278).ToList();
            Assert.Equal("Jan & Ola", ReadWideString(commentsBin, authorRecords[0].Offset, authorRecords[0].Length));
            Assert.Equal("\u017baneta", ReadWideString(commentsBin, authorRecords[1].Offset, authorRecords[1].Length));
            var beginComments = binRecords.Where(r => r.Id == 0x27B).ToList();
            var textRecords = binRecords.Where(r => r.Id == 0x27D).ToList();
            Assert.Equal(3, beginComments.Count);
            Assert.Equal(36, beginComments[0].Length);
            Assert.Equal(0, BitConverter.ToInt32(commentsBin, beginComments[0].Offset));
            Assert.Equal(0, BitConverter.ToInt32(commentsBin, beginComments[0].Offset + 4));
            Assert.Equal(0, BitConverter.ToInt32(commentsBin, beginComments[0].Offset + 12));
            Assert.Equal(7, BitConverter.ToInt32(commentsBin, beginComments[1].Offset + 4));
            Assert.Equal(2, BitConverter.ToInt32(commentsBin, beginComments[1].Offset + 12));
            Assert.Equal(1, BitConverter.ToInt32(commentsBin, beginComments[2].Offset));
            Assert.Equal(1, BitConverter.ToInt32(commentsBin, beginComments[2].Offset + 4));
            Assert.Equal(1, BitConverter.ToInt32(commentsBin, beginComments[2].Offset + 12));
            Assert.NotEqual(new byte[16], commentsBin.AsSpan(beginComments[0].Offset + 20, 16).ToArray());
            Assert.Equal(0, commentsBin[textRecords[0].Offset]);
            Assert.Equal(firstText, ReadWideString(commentsBin, textRecords[0].Offset + 1, textRecords[0].Length - 1));
            Assert.Equal("empty cell", ReadWideString(commentsBin, textRecords[1].Offset + 1, textRecords[1].Length - 1));
            Assert.Equal("second", ReadWideString(commentsBin, textRecords[2].Offset + 1, textRecords[2].Length - 1));

            byte[] sheetBin = ReadEntry(xlsb, "xl/worksheets/sheet1.bin");
            var drawingRecord = Assert.Single(ReadRecords(sheetBin), r => r.Id == 0x227);
            Assert.Equal("rId3", ReadWideString(sheetBin, drawingRecord.Offset, drawingRecord.Length));
            string xlsbRels = ReadEntryText(xlsb, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", xlsbRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.bin\"", xlsbRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", xlsbRels);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_CommentsFollowDrawingAndPrecedeTableParts()
    {
        string dir = NewTempDir();
        try
        {
            byte[] png = PngHeader(20, 10);
            var comment = new Comment("note", "Jan");
            string xlsx = Path.Combine(dir, "mixed.xlsx");
            using (var writer = new XlsxWriter(xlsx))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["name", "qty", "link"],
                    ["a", 1, new Hyperlink("https://example.com/a", text: "a")],
                    ["b", 2, new Hyperlink("https://example.com/b", text: "b")],
                }, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                    Images = [new Image(png, anchor: "E2")],
                    Comments = new Dictionary<string, Comment> { ["A1"] = comment },
                    PrintSettings = new PrintSettings(printArea: "A1:B3"),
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
            Assert.Contains("<drawing r:id=\"rId4\"/>", sheetXml);
            Assert.Contains("<legacyDrawing r:id=\"rId6\"/>", sheetXml);
            Assert.True(sheetXml.IndexOf("</pageSetup>", StringComparison.Ordinal)
                < sheetXml.IndexOf("<drawing ", StringComparison.Ordinal));
            Assert.True(sheetXml.IndexOf("<drawing ", StringComparison.Ordinal)
                < sheetXml.IndexOf("<legacyDrawing ", StringComparison.Ordinal));
            Assert.True(sheetXml.IndexOf("<legacyDrawing ", StringComparison.Ordinal)
                < sheetXml.IndexOf("<tableParts ", StringComparison.Ordinal));

            string xlsb = Path.Combine(dir, "mixed.xlsb");
            using (var writer = new XlsbWriter(xlsb))
            {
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
                    Comments = new Dictionary<string, Comment> { ["A1"] = comment },
                    PrintSettings = new PrintSettings(printArea: "A1:B3"),
                }, headers: false);
            }
            string xlsbRels = ReadEntryText(xlsb, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", xlsbRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\"", xlsbRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", xlsbRels);
            Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments/comment1.bin\"", xlsbRels);
            Assert.Contains("Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/commentsDrawing1.vml\"", xlsbRels);
            byte[] sheetBin = ReadEntry(xlsb, "xl/worksheets/sheet1.bin");
            List<(int Id, int Offset, int Length)> records = ReadRecords(sheetBin);
            var drawingRecord = Assert.Single(records, r => r.Id == 0x226);
            Assert.Equal("rId3", ReadWideString(sheetBin, drawingRecord.Offset, drawingRecord.Length));
            var legacyRecord = Assert.Single(records, r => r.Id == 0x227);
            Assert.Equal("rId5", ReadWideString(sheetBin, legacyRecord.Offset, legacyRecord.Length));
            int listParts = records.First(r => r.Id == 0x294).Offset;
            Assert.True(drawingRecord.Offset < legacyRecord.Offset);
            Assert.True(legacyRecord.Offset < listParts);
            Assert.Equal(
                ReadEntryText(xlsx, "xl/drawings/commentsDrawing1.vml"),
                ReadEntryText(xlsb, "xl/drawings/commentsDrawing1.vml"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ValidateCommentAnchorMergesAndRefsBeforeRows()
    {
        string dir = NewTempDir();
        try
        {
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string path = Path.Combine(dir, "validation." + extension);
                using ExcelWriter writer = ExcelWriter.CreateWriter(path);
                writer.AddSheet("Data");
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                    new object?[][] { [1] },
                    new SheetOptions
                    {
                        Merges = ["A1:B2"],
                        Comments = new Dictionary<string, Comment> { ["B2"] = new Comment("text", "author") },
                    }));
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                    new object?[][] { [1] },
                    new SheetOptions
                    {
                        Comments = new Dictionary<string, Comment>
                        {
                            ["a1"] = new Comment("a", "a"),
                            ["$A$1"] = new Comment("b", "b"),
                        },
                    }));
                foreach (string invalid in new[] { "A0", "A1:B2", "XFE1", "A1048577", "Data!A1" })
                {
                    Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                        new object?[][] { [1] },
                        new SheetOptions
                        {
                            Comments = new Dictionary<string, Comment> { [invalid] = new Comment("text", "author") },
                        }));
                }
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                    new object?[][] { [1] },
                    new SheetOptions
                    {
                        Comments = new Dictionary<string, Comment> { ["A1"] = null! },
                    }));
                var validOptions = new SheetOptions
                {
                    Comments = new Dictionary<string, Comment> { ["A1"] = new Comment("ok", "author") },
                };
                if (extension == "xlsx")
                {
                    validOptions = new SheetOptions
                    {
                        Merges = ["A1:B2"],
                        Comments = new Dictionary<string, Comment> { ["A1"] = new Comment("ok", "author") },
                    };
                }
                writer.WriteSheet(new object?[][] { [1] }, validOptions, headers: false);
            }
            Assert.True(HasEntry(Path.Combine(dir, "validation.xlsx"), "xl/comments/comment1.xml"));
            Assert.True(HasEntry(Path.Combine(dir, "validation.xlsb"), "xl/comments/comment1.bin"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
