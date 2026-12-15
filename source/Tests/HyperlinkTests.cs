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
    public void XlsbWriter_Hyperlink_ThrowsUnsupportedFeature()
    {
        using var stream = new MemoryStream();
        using var writer = new XlsbWriter(stream);
        writer.AddSheet("Data");
        Assert.Throws<UnsupportedFeatureException>(() =>
            writer.WriteSheet(new object?[][] { [new Hyperlink("https://example.com")] }, headers: false));
    }
}
