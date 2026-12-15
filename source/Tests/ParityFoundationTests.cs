using SpreadSheetTasks;
using System.Data;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class ParityFoundationTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-parity-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static string ReadSheetXml(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        var entry = archive.GetEntry("xl/worksheets/sheet1.xml")
            ?? throw new InvalidOperationException("sheet1.xml missing");
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static DataTable SampleTable()
    {
        var dt = new DataTable();
        dt.Columns.Add("Name", typeof(string));
        dt.Columns.Add("Value", typeof(int));
        dt.Rows.Add("Alice", 30);
        dt.Rows.Add("Bob", 25);
        return dt;
    }

    [Fact]
    public void ExceptionHierarchy_IsTyped()
    {
        Assert.IsAssignableFrom<SpreadSheetTasksException>(new InvalidFileException("bad file"));
        Assert.IsAssignableFrom<SpreadSheetTasksException>(new UnsupportedFeatureException("nope"));
    }

    [Fact]
    public void NormalizeMergeRanges_StripsAbsoluteMarkers()
    {
        string[] result = A1Reference.NormalizeMergeRanges(["$A$1:$C$1", "E2:F2"]);
        Assert.Equal(["A1:C1", "E2:F2"], result);
    }

    [Theory]
    [InlineData("A1:B2|A2:C3")] // overlapping
    [InlineData("B2")] // single cell
    public void SheetOptions_InvalidMerges_ThrowBeforeWriting(string merges)
    {
        using var stream = new MemoryStream();
        using var writer = new XlsxWriter(stream);
        writer.AddSheet("Data");
        var options = new SheetOptions { Merges = merges.Split('|') };
        Assert.Throws<ArgumentException>(() =>
            writer.WriteSheet((object?[][])[["a", "b"]], options));
    }

    [Theory]
    [InlineData("A1:B2")] // freeze must be a single cell
    [InlineData("not-a-cell")]
    public void SheetOptions_InvalidFreezePanes_Throw(string freeze)
    {
        using var stream = new MemoryStream();
        using var writer = new XlsxWriter(stream);
        writer.AddSheet("Data");
        var options = new SheetOptions { FreezePanes = freeze };
        Assert.Throws<ArgumentException>(() =>
            writer.WriteSheet((object?[][])[["a"]], options));
    }

    [Fact]
    public void SheetOptions_InvalidZoomAndTabColor_Throw()
    {
        using var stream = new MemoryStream();
        using var writer = new XlsxWriter(stream);
        writer.AddSheet("Data");
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            writer.WriteSheet((object?[][])[["a"]], new SheetOptions { Zoom = 5 }));
        Assert.Throws<ArgumentException>(() =>
            writer.WriteSheet((object?[][])[["a"]], new SheetOptions { TabColor = "red" }));
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            writer.WriteSheet((object?[][])[["a"]],
                new SheetOptions { ColumnWidths = new Dictionary<string, double> { ["A"] = 300 } }));
    }

    [Fact]
    public void XlsxWriter_SheetOptions_WritesSheetXml()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "options.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleTable(), new SheetOptions
                {
                    AutoFilter = true,
                    Merges = ["A1:B1"],
                    FreezePanes = "B2",
                    TabColor = "C00000",
                    Zoom = 85,
                    ShowGridLines = false,
                    ColumnWidths = new Dictionary<string, double> { ["B"] = 30 },
                });
            }

            string xml = ReadSheetXml(path);
            Assert.Contains("<mergeCells count=\"1\"><mergeCell ref=\"A1:B1\"/>", xml);
            Assert.Contains("xSplit=\"1\"", xml);
            Assert.Contains("ySplit=\"1\"", xml);
            Assert.Contains("topLeftCell=\"B2\"", xml);
            Assert.Contains("<tabColor rgb=\"FFC00000\"/>", xml);
            Assert.Contains("zoomScale=\"85\"", xml);
            Assert.Contains("showGridLines=\"0\"", xml);
            Assert.Contains("<col min=\"2\" max=\"2\" width=\"30\"", xml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_HeaderRowsTwo_AutoFilterStartsAtSecondRow()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "headers.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleTable(), new SheetOptions { AutoFilter = true, HeaderRows = 2 });
            }

            string xml = ReadSheetXml(path);
            Assert.Contains("<autoFilter ref=\"A2:B3\"/>", xml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_FreezePanes_Writes()
    {
        // Freeze panes are emitted by the XLSB writer (BrtPane/BrtSel);
        // see XlsbSheetViewTests for the record-level checks.
        // Stream writers spool to a temp file and publish on save/dispose.
        using var stream = new MemoryStream();
        using (var writer = new XlsbWriter(stream))
        {
            writer.AddSheet("Data");
            var options = new SheetOptions { FreezePanes = "B2" };
            writer.WriteSheet((object?[][])[["a", 1]], options);
        }
        Assert.True(stream.Length > 0);
    }

    [Fact]
    public void XlsbWriter_ColumnWidths_WritesAndReadsBack()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "widths.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleTable(), new SheetOptions
                {
                    ColumnWidths = new Dictionary<string, double> { ["B"] = 42 },
                });
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(3, rows.Count);
            Assert.Equal("Alice", rows[1][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void PathWriter_StagesUntilSave_ThenPublishesAtomically(string extension)
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "atomic" + extension);
            byte[] sentinel = "SENTINEL"u8.ToArray();
            File.WriteAllBytes(path, sentinel);

            using (var writer = ExcelWriter.CreateWriter(path))
            {
                // Nothing has been published yet: the old file is untouched.
                Assert.Equal(sentinel, File.ReadAllBytes(path));
                writer.AddSheet("Data");
                writer.WriteSheet(SampleTable().CreateDataReader());
                Assert.Equal(sentinel, File.ReadAllBytes(path));
            }

            byte[] published = File.ReadAllBytes(path);
            Assert.Equal((byte)'P', published[0]);
            Assert.Equal((byte)'K', published[1]);
            Assert.Empty(Directory.GetFiles(dir, ".*.tmp"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
