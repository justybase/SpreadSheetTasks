using SpreadSheetTasks;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class HyperlinkTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-link-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static string? ReadEntry(string path, string entryName)
    {
        using var archive = ZipFile.OpenRead(path);
        var entry = archive.GetEntry(entryName);
        if (entry is null) return null;
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static byte[] ReadEntryBytes(string path, string entryName)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(entryName)!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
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

    private static string ReadWide(byte[] data, int offset, out int nextOffset)
    {
        uint length = BitConverter.ToUInt32(data, offset);
        string value = System.Text.Encoding.Unicode.GetString(data, offset + 4, (int)length * 2);
        nextOffset = offset + 4 + (int)length * 2;
        return value;
    }

    private static List<(int Row, int Column, string Rid, string Location, string Tooltip, string Display)> ReadHLinks(byte[] sheet)
    {
        var result = new List<(int, int, string, string, string, string)>();
        foreach (var record in ReadRecords(sheet).Where(r => r.Id == 0x1EE))
        {
            byte[] payload = sheet[record.Offset..(record.Offset + record.Length)];
            int row = BitConverter.ToInt32(payload, 0);
            int column = BitConverter.ToInt32(payload, 8);
            string rid = ReadWide(payload, 16, out int offset);
            string location = ReadWide(payload, offset, out offset);
            string tooltip = ReadWide(payload, offset, out offset);
            string display = ReadWide(payload, offset, out _);
            result.Add((row, column, rid, location, tooltip, display));
        }
        return result;
    }

    [Theory]
    [InlineData("javascript:alert(1)")]
    [InlineData("file:///etc/passwd")]
    [InlineData("relative/path.xlsx")]
    [InlineData("#")]
    public void Hyperlink_BadTarget_Throws(string target)
    {
        Assert.Throws<ArgumentException>(() => new Hyperlink(target));
    }

    [Fact]
    public void Hyperlink_InternalTarget_ParsesLocation()
    {
        var link = new Hyperlink("#'Sales Data'!B2");
        Assert.True(link.IsInternal);
        Assert.Equal("'Sales Data'!B2", link.Location);
        Assert.Equal("https://example.com", new Hyperlink("https://example.com").Text);
    }

    [Fact]
    public void XlsxWriter_Hyperlinks_WritesCellsRelsAndElements()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "links.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Report", new Hyperlink("https://example.com/report", text: "Open report", tooltip: "Q3")],
                    ["Sales", new Hyperlink("#'Sales Data'!B2", text: "Go to sales")],
                    ["Mail", new Hyperlink("mailto:team@example.com")],
                }, headers: false);
                writer.AddSheet("Sales Data");
                writer.WriteSheet(new object?[][] { ["x", 1] }, headers: false);
            }

            string sheetXml = ReadEntry(path, "xl/worksheets/sheet1.xml")!;
            Assert.Contains("<hyperlink ref=\"B1\" r:id=\"rId1\" tooltip=\"Q3\"/>", sheetXml);
            Assert.Contains("<hyperlink ref=\"B2\" location=\"'Sales Data'!B2\"/>", sheetXml);
            Assert.Contains("<hyperlink ref=\"B3\" r:id=\"rId2\"/>", sheetXml);

            string rels = ReadEntry(path, "xl/worksheets/_rels/sheet1.xml.rels")!;
            Assert.Contains("Target=\"https://example.com/report\"", rels);
            Assert.Contains("Target=\"mailto:team@example.com\"", rels);
            Assert.Contains("TargetMode=\"External\"", rels);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("Open report", rows[0][1]);
            Assert.Equal("Go to sales", rows[1][1]);
            Assert.Equal("mailto:team@example.com", rows[2][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_InternalHyperlinkToMissingSheet_ThrowsAtSave()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "broken.xlsx");
            File.WriteAllText(path, "SENTINEL");
            Assert.Throws<InvalidOperationException>(() =>
            {
                using var writer = new XlsxWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Hyperlink("#Nope!A1")] }, headers: false);
            });
            // Atomic publish: the failed save left the old file intact.
            Assert.Equal("SENTINEL", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_Hyperlinks_WritesCellsRecordsAndRels()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "links.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Report", new Hyperlink("https://example.com/report", text: "Open report", tooltip: "Q3")],
                    ["Sales", new Hyperlink("#'Sales Data'!B2", text: "Go to sales")],
                    ["Mail", new Hyperlink("mailto:team@example.com")],
                    ["Again", new Hyperlink("https://example.com/report", text: "Same target")],
                }, headers: false);
                writer.AddSheet("Sales Data");
                writer.WriteSheet(new object?[][] { ["x", 1] }, headers: false);
            }

            // BrtHLink payloads match xlspy byte-for-byte (verified against
            // xlspy-generated output); repeated targets share one relationship.
            var links = ReadHLinks(ReadEntryBytes(path, "xl/worksheets/sheet1.bin"));
            Assert.Equal(
            [
                (0, 1, "rId2", "", "Q3", "https://example.com/report"),
                (1, 1, "", "'Sales Data'!B2", "", "'Sales Data'!B2"),
                (2, 1, "rId3", "", "", "mailto:team@example.com"),
                (3, 1, "rId2", "", "", "https://example.com/report"),
            ], links);

            string rels = ReadEntry(path, "xl/worksheets/_rels/sheet1.bin.rels")!;
            Assert.Equal(2, rels.Split("relationships/hyperlink").Length - 1);
            Assert.Contains("Id=\"rId2\"", rels);
            Assert.Contains("Target=\"https://example.com/report\"", rels);
            Assert.Contains("Target=\"mailto:team@example.com\"", rels);
            Assert.Contains("TargetMode=\"External\"", rels);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("Open report", rows[0][1]);
            Assert.Equal("Go to sales", rows[1][1]);
            Assert.Equal("mailto:team@example.com", rows[2][1]);
            Assert.Equal("Same target", rows[3][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_InternalHyperlinkToMissingSheet_ThrowsAtSave()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "broken.xlsb");
            File.WriteAllText(path, "SENTINEL");
            Assert.Throws<InvalidOperationException>(() =>
            {
                using var writer = new XlsbWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Hyperlink("#Nope!A1")] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_FormattedHyperlink_Throws()
    {
        using var stream = new MemoryStream();
        using var writer = new XlsbWriter(stream);
        writer.AddSheet("Data");
        var ex = Assert.Throws<ArgumentException>(() =>
            writer.WriteSheet(new object?[][]
            {
                [new FormattedCell(new Hyperlink("https://example.com"), F.THOUSANDS_SEP)],
            }, headers: false));
        Assert.Contains("cannot carry a number format", ex.Message);
    }

    [Fact]
    public void XlsbWriter_StringsToUrls_WritesHyperlink()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "urls.xlsb");
            using (var writer = new XlsbWriter(path) { StringsToUrls = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["https://example.com/x", "not a url"] }, headers: false);
            }

            var links = ReadHLinks(ReadEntryBytes(path, "xl/worksheets/sheet1.bin"));
            var link = Assert.Single(links);
            Assert.Equal((0, 0, "rId2", "", "", "https://example.com/x"), link);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("https://example.com/x", rows[0][0]);
            Assert.Equal("not a url", rows[0][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
