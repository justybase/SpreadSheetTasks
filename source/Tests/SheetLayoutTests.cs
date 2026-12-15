using SpreadSheetTasks;
using System.Data;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class SheetLayoutTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-layout-" + Guid.NewGuid().ToString("N"));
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

    private static Dictionary<int, (int Level, bool Hidden, bool Collapsed, int? HeightTwips)> ReadXlsbRows(byte[] data)
    {
        var result = new Dictionary<int, (int, bool, bool, int?)>();
        foreach (var record in ReadRecords(data))
        {
            if (record.Id != 0x0000) continue;
            int offset = record.Offset;
            int row = BitConverter.ToInt32(data, offset);
            int height = BitConverter.ToUInt16(data, offset + 8);
            byte flags = data[offset + 11];
            result[row] = (flags & 0x07, (flags & 0x10) != 0, (flags & 0x08) != 0, height);
        }
        return result;
    }

    private static Dictionary<int, (int Min, int Max, int Width, int Flags)> ReadXlsbColumns(byte[] data)
    {
        var result = new Dictionary<int, (int, int, int, int)>();
        foreach (var record in ReadRecords(data))
        {
            if (record.Id != 0x003C) continue;
            int offset = record.Offset;
            int min = BitConverter.ToInt32(data, offset);
            int max = BitConverter.ToInt32(data, offset + 4);
            int width = BitConverter.ToInt32(data, offset + 8);
            int flags = BitConverter.ToUInt16(data, offset + 16);
            result[min] = (min, max, width, flags);
        }
        return result;
    }

    private static object?[][] LayoutRows() =>
    [
        new object?[] { "r0c0", "r0c1", "r0c2" },
        new object?[] { "r1c0", "r1c1", "r1c2" },
        new object?[] { "r2c0", "r2c1", "r2c2" },
        new object?[] { "r3c0", "r3c1", "r3c2" },
    ];

    private static object?[][] OutlineRows() =>
        Enumerable.Range(0, 12).Select(i => Enumerable.Range(0, 10).Select(j => (object?)$"r{i}c{j}").ToArray()).ToArray();

    private static object?[][] FourRows() => [["h"], [1], [2], [3]];

    [Fact]
    public void OutlineBuilder_NestedGroupsProduceLevelsAndSummaries()
    {
        var outline = OutlineBuilder.Build([new Group(2, 7), new Group(2, 3), new Group(5, 6, collapsed: true)], isColumn: false)!;
        Assert.Equal(2, outline.MaxLevel);
        var states = Enumerable.Range(0, 9).Select(i => outline.StateAt(i)).ToArray();
        Assert.Equal(
        [
            (0, false), (0, false), (2, false), (2, false), (1, false),
            (2, true), (2, true), (1, false), (0, false),
        ], states);
        Assert.True(outline.CollapsedAt(7));
        Assert.False(outline.CollapsedAt(6));
        Assert.Equal([2, 3, 4, 5, 6, 7], outline.Indices().ToArray());
        Assert.Equal([5, 6], outline.HiddenIndices().OrderBy(x => x).ToArray());
    }

    [Fact]
    public void OutlineBuilder_CollapsedOuterGroupHidesEverythingInside()
    {
        var outline = OutlineBuilder.Build([new Group(0, 4, collapsed: true), new Group(1, 2)], isColumn: false)!;
        Assert.Equal([0, 1, 2, 3, 4], outline.HiddenIndices().OrderBy(x => x).ToArray());
        Assert.True(outline.CollapsedAt(5));
    }

    [Fact]
    public void OutlineBuilder_AcceptsColumnLettersAndAdjacentGroups()
    {
        var columns = OutlineBuilder.Build([new Group("D", "F"), new Group("AA", "AB")], isColumn: true)!;
        Assert.Equal((1, false), columns.StateAt(3));
        Assert.Equal((1, false), columns.StateAt(26));
        Assert.Equal(1, columns.MaxLevel);
        Assert.Equal([3, 4, 5, 26, 27], columns.Indices().ToArray());

        var adjacent = OutlineBuilder.Build([new Group(0, 1), new Group(2, 3)], isColumn: false)!;
        Assert.Equal(1, adjacent.MaxLevel);
        Assert.Equal([0, 1, 2, 3], adjacent.Indices().ToArray());
    }

    [Fact]
    public void OutlineBuilder_IndicesFromMergesGroupedAndSummaryIndexes()
    {
        var outline = OutlineBuilder.Build([new Group(1, 3, collapsed: true), new Group(6, 8), new Group(7, 7, collapsed: true)], isColumn: false)!;
        Assert.Equal([1, 2, 3, 4, 6, 7, 8], outline.IndicesFrom(0).ToArray());
        Assert.Equal([4, 6, 7, 8], outline.IndicesFrom(4).ToArray());
        Assert.Empty(outline.IndicesFrom(9).ToArray());

        var edge = OutlineBuilder.Build([new Group(1048570, 1048575, collapsed: true)], isColumn: false)!;
        Assert.False(edge.CollapsedAt(1048576));
        Assert.Equal([1048574, 1048575], edge.IndicesFrom(1048574).ToArray());

        var edgeColumns = OutlineBuilder.Build([new Group("XFA", "XFD", collapsed: true)], isColumn: true)!;
        Assert.DoesNotContain(16384, edgeColumns.Indices());
    }

    [Fact]
    public void OutlineBuilder_RejectsInvalidGroups()
    {
        Assert.Throws<ArgumentException>(() => OutlineBuilder.Build([new Group(1, 0)], false));
        Assert.Throws<ArgumentException>(() => OutlineBuilder.Build([new Group(0, 5), new Group(3, 8)], false));
        Assert.Throws<ArgumentException>(() => OutlineBuilder.Build([new Group(0, 3), new Group(0, 3)], false));
        Assert.Throws<ArgumentException>(() => OutlineBuilder.Build([new Group("A", "C")], false));
        Assert.Throws<ArgumentOutOfRangeException>(() => OutlineBuilder.Build([new Group(0, 1048576)], false));
        Assert.Throws<ArgumentOutOfRangeException>(() => OutlineBuilder.Build([new Group(0, 16384)], true));
        Assert.Throws<ArgumentException>(() => new Group("XFE", "XFE"));
        Assert.Throws<ArgumentException>(() => new Group("A1", "B"));
        var tooDeep = Enumerable.Range(0, 8).Select(i => new Group(i, 20 - i)).ToArray();
        Assert.Throws<ArgumentException>(() => OutlineBuilder.Build(tooDeep, false));
    }

    [Fact]
    public void SheetOptions_InvalidRowAndColumnLayoutOptionsThrowBeforeWriting()
    {
        using var stream = new MemoryStream();
        using var writer = new XlsxWriter(stream);
        writer.AddSheet("Data");
        Assert.Throws<ArgumentException>(() => writer.WriteSheet(LayoutRows(),
            new SheetOptions { HiddenColumns = ["XFE"] }));
        Assert.Throws<ArgumentOutOfRangeException>(() => writer.WriteSheet(LayoutRows(),
            new SheetOptions { HiddenRows = [-1] }));
        Assert.Throws<ArgumentOutOfRangeException>(() => writer.WriteSheet(LayoutRows(),
            new SheetOptions { RowHeights = new Dictionary<int, double> { [0] = 0 } }));
        Assert.Throws<ArgumentOutOfRangeException>(() => writer.WriteSheet(LayoutRows(),
            new SheetOptions { RowHeights = new Dictionary<int, double> { [0] = 500 } }));
        Assert.Throws<ArgumentOutOfRangeException>(() => writer.WriteSheet(LayoutRows(),
            new SheetOptions { RowHeights = new Dictionary<int, double> { [-1] = 20 } }));

        // A rejected call leaves the sheet usable.
        writer.WriteSheet(LayoutRows(), new SheetOptions { HiddenRows = [1] }, headers: false);
    }

    [Fact]
    public void XlsxWriter_WritesHiddenRowsColumnsAndRowHeights()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "layout.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(LayoutRows(), new SheetOptions
                {
                    HiddenRows = [1],
                    HiddenColumns = ["B"],
                    RowHeights = new Dictionary<int, double> { [2] = 30 },
                }, headers: false);
            }

            XDocument doc = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XElement col = doc.Root!.Element(ns + "cols")!.Elements(ns + "col")
                .Single(c => c.Attribute("min")!.Value == "2");
            Assert.Equal("1", col.Attribute("hidden")!.Value);

            var rows = doc.Root!.Element(ns + "sheetData")!.Elements(ns + "row").ToList();
            XElement row2 = rows.Single(r => r.Attribute("r")?.Value == "2");
            Assert.Equal("1", row2.Attribute("hidden")!.Value);
            XElement row3 = rows.Single(r => r.Attribute("r")?.Value == "3");
            Assert.Equal("30", row3.Attribute("ht")!.Value);
            Assert.Equal("1", row3.Attribute("customHeight")!.Value);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var values = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("r1c1", values[1][1]);
            Assert.Equal("r2c0", values[2][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_WritesOutlineAttributes()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "grouped.xlsx");
            var rowGroups = new[] { new Group(2, 7), new Group(2, 3), new Group(5, 6, collapsed: true) };
            var columnGroups = new[] { new Group("D", "F"), new Group("H", "J") };
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("S");
                writer.WriteSheet(OutlineRows(), new SheetOptions
                {
                    RowGroups = rowGroups,
                    ColumnGroups = columnGroups,
                }, headers: false);
            }

            XDocument doc = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XElement format = doc.Root!.Element(ns + "sheetFormatPr")!;
            Assert.Equal("2", format.Attribute("outlineLevelRow")!.Value);
            Assert.Equal("1", format.Attribute("outlineLevelCol")!.Value);

            var rows = new Dictionary<int, XElement>();
            int current = 0;
            foreach (XElement row in doc.Root!.Element(ns + "sheetData")!.Elements(ns + "row"))
            {
                current = row.Attribute("r") is { } r ? int.Parse(r.Value) : current + 1;
                rows[current] = row;
            }
            Assert.Equal("2", rows[3].Attribute("outlineLevel")!.Value);
            Assert.Equal("2", rows[4].Attribute("outlineLevel")!.Value);
            Assert.Equal("1", rows[5].Attribute("outlineLevel")!.Value);
            Assert.Null(rows[5].Attribute("collapsed"));
            Assert.Equal("2", rows[6].Attribute("outlineLevel")!.Value);
            Assert.Equal("1", rows[6].Attribute("hidden")!.Value);
            Assert.Equal("2", rows[7].Attribute("outlineLevel")!.Value);
            Assert.Equal("1", rows[7].Attribute("hidden")!.Value);
            Assert.Equal("1", rows[8].Attribute("outlineLevel")!.Value);
            Assert.Equal("1", rows[8].Attribute("collapsed")!.Value);

            var cols = doc.Root!.Element(ns + "cols")!.Elements(ns + "col")
                .ToDictionary(c => int.Parse(c.Attribute("min")!.Value));
            foreach (int index in new[] { 4, 5, 6, 8, 9, 10 })
            {
                Assert.Equal("1", cols[index].Attribute("outlineLevel")!.Value);
            }
            Assert.Null(cols[3].Attribute("outlineLevel"));

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var values = reader.GetRowsOfSheet("S").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("r2c3", values[2][3]);
            Assert.Equal("r11c9", values[11][9]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_CollapsedGroupPastDataWritesSummaryAndTailRows()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "summary.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("S");
                writer.WriteSheet(FourRows(), new SheetOptions { RowGroups = [new Group(1, 3, collapsed: true)] }, headers: false);
            }

            XDocument doc = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal("A1:A4", doc.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value);
            var rows = doc.Root!.Element(ns + "sheetData")!.Elements(ns + "row").ToList();
            Assert.Equal(5, rows.Count);
            foreach (int rowIndex in new[] { 1, 2, 3 })
            {
                Assert.Equal("1", rows[rowIndex].Attribute("outlineLevel")!.Value);
                Assert.Equal("1", rows[rowIndex].Attribute("hidden")!.Value);
            }
            Assert.Equal("1", rows[4].Attribute("collapsed")!.Value);
            Assert.Null(rows[4].Attribute("outlineLevel"));

            // Group reaching past the data keeps its level and height on tail rows.
            string path2 = Path.Combine(dir, "past.xlsx");
            using (var writer = new XlsxWriter(path2))
            {
                writer.AddSheet("S");
                writer.WriteSheet(FourRows(), new SheetOptions
                {
                    RowGroups = [new Group(2, 8), new Group(5, 6, collapsed: true)],
                    RowHeights = new Dictionary<int, double> { [6] = 30 },
                }, headers: false);
            }
            XDocument doc2 = LoadXmlEntry(path2, "xl/worksheets/sheet1.xml");
            Assert.Equal("A1:A4", doc2.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value);
            var rows2 = doc2.Root!.Element(ns + "sheetData")!.Elements(ns + "row").ToList();
            Assert.Equal(9, rows2.Count);
            Assert.Equal("1", rows2[4].Attribute("outlineLevel")!.Value);
            Assert.Equal("2", rows2[5].Attribute("outlineLevel")!.Value);
            Assert.Equal("1", rows2[5].Attribute("hidden")!.Value);
            Assert.Equal("30", rows2[6].Attribute("ht")!.Value);
            Assert.Equal("2", rows2[6].Attribute("outlineLevel")!.Value);
            Assert.Equal("1", rows2[6].Attribute("hidden")!.Value);
            Assert.Equal("1", rows2[7].Attribute("collapsed")!.Value);
            Assert.Equal("1", rows2[7].Attribute("outlineLevel")!.Value);
            Assert.Equal("1", rows2[8].Attribute("outlineLevel")!.Value);
            Assert.Null(rows2[8].Attribute("collapsed"));

            // Outline-only sheet without data.
            string path3 = Path.Combine(dir, "empty.xlsx");
            using (var writer = new XlsxWriter(path3))
            {
                writer.AddSheet("S");
                writer.WriteSheet((object?[][])[], new SheetOptions { RowGroups = [new Group(0, 1, collapsed: true)] }, headers: false);
            }
            XDocument doc3 = LoadXmlEntry(path3, "xl/worksheets/sheet1.xml");
            var rows3 = doc3.Root!.Element(ns + "sheetData")!.Elements(ns + "row").ToList();
            Assert.Equal(3, rows3.Count);
            Assert.Equal("1", rows3[2].Attribute("collapsed")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_LargeGroupPastDataIsStreamed()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "big.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("S");
                writer.WriteSheet(FourRows(), new SheetOptions { RowGroups = [new Group(1, 20000, collapsed: true)] }, headers: false);
            }

            XDocument doc = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var rows = doc.Root!.Element(ns + "sheetData")!.Elements(ns + "row").ToList();
            Assert.Equal(20002, rows.Count);
            Assert.Equal("1", rows[^1].Attribute("collapsed")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_NonInMemoryMode_WritesLayoutOptions()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "nonmemory.xlsx");
            var rowGroups = new[] { new Group(1, 3, collapsed: true) };
            var columnGroups = new[] { new Group("E", "F") };
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                writer.AddSheet("S");
                writer.WriteSheet(LayoutRows(), new SheetOptions
                {
                    HiddenColumns = ["B"],
                    RowGroups = rowGroups,
                    ColumnGroups = columnGroups,
                    RowHeights = new Dictionary<int, double> { [2] = 28 },
                }, headers: false);
            }

            XDocument doc = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.NotNull(doc.Root!.Element(ns + "sheetFormatPr")!.Attribute("outlineLevelRow"));
            var cols = doc.Root!.Element(ns + "cols")!.Elements(ns + "col").ToList();
            Assert.Contains(cols, c => c.Attribute("min")!.Value == "2" && c.Attribute("hidden")!.Value == "1");
            Assert.Contains(cols, c => c.Attribute("min")!.Value == "5" && c.Attribute("outlineLevel")!.Value == "1");
            Assert.Contains(cols, c => c.Attribute("min")!.Value == "6" && c.Attribute("outlineLevel")!.Value == "1");
            Assert.Equal(5, doc.Root!.Element(ns + "sheetData")!.Elements(ns + "row").Count());
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_WritesHiddenRowsColumnsRowHeightsAndWidths()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "layout.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(LayoutRows(), new SheetOptions
                {
                    HiddenRows = [1],
                    HiddenColumns = ["B", "E"],
                    RowHeights = new Dictionary<int, double> { [2] = 33 },
                    ColumnWidths = new Dictionary<string, double> { ["B"] = 30 },
                }, headers: false);
            }

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var rows = ReadXlsbRows(sheet);
            Assert.Equal(4, rows.Count);
            Assert.Equal(300, rows[0].HeightTwips);
            Assert.False(rows[0].Hidden);
            Assert.True(rows[1].Hidden);
            Assert.Equal(300, rows[1].HeightTwips);
            Assert.False(rows[2].Hidden);
            Assert.Equal(660, rows[2].HeightTwips);

            var cols = ReadXlsbColumns(sheet);
            Assert.True((cols[1].Flags & 0x01) != 0); // B hidden
            Assert.Equal(30 * 256, cols[1].Width);
            Assert.True((cols[4].Flags & 0x01) != 0); // E hidden past data
            Assert.Equal(8 * 256, cols[4].Width);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var values = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("r1c1", values[1][1]);
            Assert.Equal("r2c0", values[2][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_WritesOutlineLevelsHiddenAndCollapsedBits()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "grouped.xlsb");
            var rowGroups = new[] { new Group(2, 7), new Group(2, 3), new Group(5, 6, collapsed: true) };
            var columnGroups = new[] { new Group("D", "F"), new Group("H", "J") };
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("S");
                writer.WriteSheet(OutlineRows(), new SheetOptions
                {
                    RowGroups = rowGroups,
                    ColumnGroups = columnGroups,
                }, headers: false);
            }

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var rows = ReadXlsbRows(sheet);
            Assert.Equal(2, rows[2].Level);
            Assert.Equal(2, rows[3].Level);
            Assert.Equal(1, rows[4].Level);
            Assert.False(rows[4].Collapsed);
            Assert.Equal(2, rows[5].Level);
            Assert.True(rows[5].Hidden);
            Assert.Equal(2, rows[6].Level);
            Assert.True(rows[6].Hidden);
            Assert.Equal(1, rows[7].Level);
            Assert.True(rows[7].Collapsed);
            Assert.Equal(0, rows[0].Level);
            Assert.Equal(0, rows[1].Level);
            Assert.Equal(0, rows[8].Level);

            var cols = ReadXlsbColumns(sheet);
            Assert.Equal(0x0002, cols[2].Flags);
            Assert.Equal(0x0102, cols[3].Flags);
            Assert.Equal(0x0102, cols[5].Flags);
            Assert.Equal(0x0102, cols[7].Flags);
            Assert.Equal(0x0102, cols[9].Flags);

            var records = ReadRecords(sheet);
            var format = records.Single(r => r.Id == 0x01E5);
            Assert.Equal(12, format.Length);
            Assert.Equal(2, sheet[format.Offset + 10]);
            Assert.Equal(1, sheet[format.Offset + 11]);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var values = reader.GetRowsOfSheet("S").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("r2c3", values[2][3]);
            Assert.Equal("r11c9", values[11][9]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_CollapsedGroupSummaryAndTailRows()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "summary.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("S");
                writer.WriteSheet(FourRows(), new SheetOptions { RowGroups = [new Group(1, 3, collapsed: true)] }, headers: false);
            }

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var rows = ReadXlsbRows(sheet);
            Assert.Equal([0, 1, 2, 3, 4], rows.Keys.OrderBy(x => x).ToArray());
            foreach (int row in new[] { 1, 2, 3 })
            {
                Assert.Equal(1, rows[row].Level);
                Assert.True(rows[row].Hidden);
            }
            Assert.True(rows[4].Collapsed);
            Assert.Equal(0, rows[4].Level);
            Assert.False(rows[4].Hidden);

            string path2 = Path.Combine(dir, "past.xlsb");
            using (var writer = new XlsbWriter(path2))
            {
                writer.AddSheet("S");
                writer.WriteSheet(FourRows(), new SheetOptions
                {
                    RowGroups = [new Group(2, 8), new Group(5, 6, collapsed: true)],
                    RowHeights = new Dictionary<int, double> { [6] = 30 },
                }, headers: false);
            }

            byte[] sheet2 = ReadEntry(path2, "xl/worksheets/sheet1.bin");
            var rows2 = ReadXlsbRows(sheet2);
            Assert.Equal(Enumerable.Range(0, 9).ToArray(), rows2.Keys.OrderBy(x => x).ToArray());
            Assert.Equal(1, rows2[4].Level);
            Assert.Equal(2, rows2[5].Level);
            Assert.True(rows2[5].Hidden);
            Assert.Equal(2, rows2[6].Level);
            Assert.True(rows2[6].Hidden);
            Assert.Equal(600, rows2[6].HeightTwips);
            Assert.True(rows2[7].Collapsed);
            Assert.Equal(1, rows2[7].Level);
            Assert.Equal(1, rows2[8].Level);
            Assert.False(rows2[8].Collapsed);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path2);
            var values = reader.GetRowsOfSheet("S").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("h", values[0][0]);
            Assert.Equal(3L, Convert.ToInt64(values[3][0]));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_ColumnGroupsPastDataGetColumnInfos()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "columns.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("S");
                writer.WriteSheet((object?[][])[["a", "b"]], new SheetOptions
                {
                    ColumnGroups = [new Group("E", "F")],
                }, headers: false);
            }

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var cols = ReadXlsbColumns(sheet);
            Assert.Equal(0x0102, cols[4].Flags);
            Assert.Equal(0x0102, cols[5].Flags);
            Assert.Equal(8 * 256, cols[4].Width);
            Assert.Equal(8 * 256, cols[5].Width);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_LargeGroupPastDataIsStreamed()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "big.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("S");
                writer.WriteSheet(FourRows(), new SheetOptions { RowGroups = [new Group(1, 20000, collapsed: true)] }, headers: false);
            }

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var rows = ReadXlsbRows(sheet);
            Assert.Equal(20002, rows.Count);
            Assert.True(rows[20001].Collapsed);
            Assert.Equal(0, rows[20001].Level);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void SheetLayoutOptions_WorkThroughDataTableOverload(string extension)
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "table" + extension);
            var table = new DataTable();
            table.Columns.Add("A", typeof(string));
            table.Columns.Add("B", typeof(string));
            table.Rows.Add("a1", "b1");
            table.Rows.Add("a2", "b2");
            table.Rows.Add("a3", "b3");

            using (ExcelWriter writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(table, new SheetOptions
                {
                    HiddenRows = [1],
                    HiddenColumns = ["B"],
                    RowHeights = new Dictionary<int, double> { [2] = 25 },
                    RowGroups = [new Group(0, 2, collapsed: false)],
                }, headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("b2", rows[1][1]);
            Assert.Equal("a3", rows[2][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
