using SpreadSheetTasks;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class ExcelTableTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-tables-" + Guid.NewGuid().ToString("N"));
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

    private static string ReadNullableWide(byte[] data, int offset, out int nextOffset)
    {
        uint length = BitConverter.ToUInt32(data, offset);
        if (length == 0xFFFFFFFF)
        {
            nextOffset = offset + 4;
            return null!;
        }
        string value = System.Text.Encoding.Unicode.GetString(data, offset + 4, (int)length * 2);
        nextOffset = offset + 4 + (int)length * 2;
        return value;
    }

    private static object?[][] SalesRows() =>
    [
        new object?[] { "Product", "Units", "Unit price" },
        new object?[] { "Tea", 3, 1.5 },
        new object?[] { "Cocoa", 1, 2.0 },
    ];

    [Theory]
    [InlineData("T1")]
    [InlineData("t1")]
    [InlineData("AB12")]
    [InlineData("XFD1048576")]
    [InlineData("R1C1")]
    [InlineData("RC")]
    [InlineData("R")]
    [InlineData("c")]
    [InlineData("R12")]
    [InlineData("C3")]
    public void ExcelTable_RejectsNamesThatReadAsCellReferences(string name)
    {
        var ex = Assert.Throws<ArgumentException>(() => new ExcelTable(name, "A1:B2"));
        Assert.Contains("reads as a cell reference", ex.Message);
    }

    [Theory]
    [InlineData("Tbl")]
    [InlineData("Sales")]
    [InlineData("T1A")]
    [InlineData("XFE1")]
    [InlineData("A1048577")]
    [InlineData("Rows1")]
    [InlineData("Col_2")]
    [InlineData("_T1")]
    public void ExcelTable_AcceptsOrdinaryNames(string name)
    {
        Assert.Equal(name, new ExcelTable(name, "A1:B2").DisplayName);
    }

    [Theory]
    [InlineData("")]
    [InlineData("has space")]
    [InlineData("1leading")]
    [InlineData("dash-name")]
    public void ExcelTable_RejectsInvalidDisplayNames(string name)
    {
        Assert.Throws<ArgumentException>(() => new ExcelTable(name, "A1:B2"));
    }

    [Fact]
    public void ExcelTable_ValidatesColumnsAndTotals()
    {
        Assert.Throws<ArgumentException>(() => new ExcelTable("Bad", "A1:B2", columns: ["OnlyOne"]));
        Assert.Throws<ArgumentException>(() => new ExcelTable("Bad", "A1:B2", totalsRow: true));
        Assert.Throws<ArgumentException>(() =>
            new ExcelTable("Bad", "A1:B4", totalsRow: false, totalsRowFunctions: ["sum", "sum"]));
        Assert.Throws<ArgumentException>(() =>
            new ExcelTable("Bad", "A1:B4", totalsRow: true, totalsRowFunctions: ["sum"]));
        Assert.Throws<ArgumentException>(() =>
            new ExcelTable("Bad", "A1:B4", totalsRow: true, totalsRowFunctions: ["sum", "nope"]));
        Assert.Throws<ArgumentException>(() => new ExcelTable("Bad", "A1:B0"));
        Assert.Throws<ArgumentException>(() => new ExcelTable("Bad", "B2:A1"));
        var ok = new ExcelTable("Good", "A1:B4", totalsRow: true, totalsRowFunctions: ["label", "average"]);
        Assert.Equal(2, ok.TotalsRowFunctions!.Count);
        Assert.True(ok.TotalsRow);
    }

    [Fact]
    public void XlsxWriter_WritesTablePartAndRelationships()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "table.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [new ExcelTable("Sales", "A1:C3")],
                }, headers: false);
            }

            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XElement root = table.Root!;
            Assert.Equal("1", root.Attribute("id")!.Value);
            Assert.Equal("Sales", root.Attribute("name")!.Value);
            Assert.Equal("Sales", root.Attribute("displayName")!.Value);
            Assert.Equal("A1:C3", root.Attribute("ref")!.Value);
            Assert.Equal("1", root.Attribute("headerRowCount")!.Value);
            Assert.Null(root.Attribute("totalsRowCount"));
            Assert.Equal("A1:C3", root.Element(ns + "autoFilter")!.Attribute("ref")!.Value);
            var columns = root.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").ToList();
            Assert.Equal(["Product", "Units", "Unit price"], columns.Select(c => c.Attribute("name")!.Value));
            Assert.Equal(["1", "2", "3"], columns.Select(c => c.Attribute("id")!.Value));
            XElement style = root.Element(ns + "tableStyleInfo")!;
            Assert.Equal("TableStyleMedium9", style.Attribute("name")!.Value);
            Assert.Equal("0", style.Attribute("showFirstColumn")!.Value);
            Assert.Equal("0", style.Attribute("showLastColumn")!.Value);
            Assert.Equal("1", style.Attribute("showRowStripes")!.Value);
            Assert.Equal("0", style.Attribute("showColumnStripes")!.Value);

            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Equal("1", sheet.Root!.Element(ns + "tableParts")!.Attribute("count")!.Value);
            XElement part = sheet.Root!.Element(ns + "tableParts")!.Elements(ns + "tablePart").Single();
            Assert.Equal("rId1", part.Attribute(XNamespace.Get("http://schemas.openxmlformats.org/officeDocument/2006/relationships") + "id")!.Value);
            string rels = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/_rels/sheet1.xml.rels"));
            Assert.Contains("../tables/table1.xml", rels);
            string contentTypes = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "[Content_Types].xml"));
            Assert.Contains("/xl/tables/table1.xml", contentTypes);
            Assert.Contains("spreadsheetml.table+xml", contentTypes);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_TableBelowPrefetchUsesHeaderCells()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "late.xlsx");
            var rows = Enumerable.Range(0, 150)
                .Select(i => new object?[] { $"filler {i}", i })
                .Concat([new object?[] { "Name", "Qty" }, new object?[] { "a", 1 }, new object?[] { "b", 2 }])
                .ToArray();
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(rows, new SheetOptions
                {
                    Tables = [new ExcelTable("Late", "A151:B153")],
                }, headers: false);
            }
            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal(["Name", "Qty"], table.Root!.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").Select(c => c.Attribute("name")!.Value));
            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            Assert.Equal("Name", reader.GetRowsOfSheet("Data").ElementAt(150)[0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_TableStyleOptionsAndExplicitColumnCase()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "style.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet([["name", "QTY"], ["a", 1]], new SheetOptions
                {
                    Tables =
                    [
                        new ExcelTable("Sales", "A1:B2", columns: ["Name", "Qty"],
                            styleName: "TableStyleLight9", showFirstColumn: true, showLastColumn: true,
                            showRowStripes: false, showColumnStripes: true),
                    ],
                }, headers: false);
            }
            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal(["Name", "Qty"], table.Root!.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").Select(c => c.Attribute("name")!.Value));
            XElement style = table.Root!.Element(ns + "tableStyleInfo")!;
            Assert.Equal("TableStyleLight9", style.Attribute("name")!.Value);
            Assert.Equal("1", style.Attribute("showFirstColumn")!.Value);
            Assert.Equal("1", style.Attribute("showLastColumn")!.Value);
            Assert.Equal("0", style.Attribute("showRowStripes")!.Value);
            Assert.Equal("1", style.Attribute("showColumnStripes")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_HeaderlessTableUsesDefaultColumnNames()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "plain.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet([[1, 2], [3, 4]], new SheetOptions
                {
                    Tables = [new ExcelTable("Plain", "A1:B2", headerRow: false)],
                }, headers: false);
            }
            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal("0", table.Root!.Attribute("headerRowCount")!.Value);
            Assert.Null(table.Root!.Element(ns + "autoFilter"));
            Assert.Equal(["Column1", "Column2"], table.Root!.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").Select(c => c.Attribute("name")!.Value));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_TableColumnNameEscaping()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "esc.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet([["lit _x0041_", "two\nlines", "quote \"q\""], [1, 2, 3]], new SheetOptions
                {
                    Tables = [new ExcelTable("Esc", "A1:C2")],
                }, headers: false);
            }
            string table = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/tables/table1.xml"));
            Assert.Contains("name=\"lit _x005F_x0041_\"", table);
            Assert.Contains("name=\"two&#10;lines\"", table);
            Assert.Contains("name=\"quote &quot;q&quot;\"", table);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_TotalsRowAttributesFollowCells()
    {
        string dir = NewTempDir();
        try
        {
            foreach (var (value, function, label, formula) in new (object?, string?, string?, string?)[]
            {
                (5, "sum", null, null),
                ("5", null, "5", null),
                (null, null, null, null),
                (new Formula("SUM(B2:B3)", value: 5), "custom", null, "SUM(B2:B3)"),
            })
            {
                string path = Path.Combine(dir, $"totals-{Guid.NewGuid():N}.xlsx");
                using (var writer = new XlsxWriter(path))
                {
                    writer.AddSheet("Data");
                    writer.WriteSheet(
                    [
                        ["name", "qty"],
                        ["a", 2],
                        ["b", 3],
                        ["Total", value],
                    ], new SheetOptions
                    {
                        Tables = [new ExcelTable("Tbl", "A1:B4", totalsRow: true)],
                    }, headers: false);
                }

                XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                XElement root = table.Root!;
                Assert.Equal("1", root.Attribute("totalsRowCount")!.Value);
                Assert.Equal("1", root.Attribute("totalsRowShown")!.Value);
                Assert.Equal("A1:B3", root.Element(ns + "autoFilter")!.Attribute("ref")!.Value);
                var columns = root.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").ToList();
                Assert.Equal("Total", columns[0].Attribute("totalsRowLabel")!.Value);
                Assert.Equal(function, columns[1].Attribute("totalsRowFunction")?.Value);
                Assert.Equal(label, columns[1].Attribute("totalsRowLabel")?.Value);
                XElement? formulaNode = columns[1].Element(ns + "totalsRowFormula");
                Assert.Equal(formula, formulaNode?.Value);
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_ExplicitTotalsFunctionsAndRichHyperlinkLabels()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "explicit.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["name", "qty", "link"],
                    ["a", 2, new Hyperlink("https://example.com", text: "x")],
                    ["b", 3, new Hyperlink("https://example.com", text: "y")],
                    ["Total", 5, new Hyperlink("https://example.com", text: "Link")],
                ], new SheetOptions
                {
                    Tables =
                    [
                        new ExcelTable("Tbl", "A1:C4", totalsRow: true,
                            totalsRowFunctions: ["label", "average", "label"]),
                    ],
                }, headers: false);
            }
            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var columns = table.Root!.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").ToList();
            Assert.Equal("Total", columns[0].Attribute("totalsRowLabel")!.Value);
            Assert.Equal("average", columns[1].Attribute("totalsRowFunction")!.Value);
            Assert.Equal("Link", columns[2].Attribute("totalsRowLabel")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_TableOverWholeDataSuppressesSheetAutoFilter()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "full.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    AutoFilter = true,
                    Tables = [new ExcelTable("Full", "A1:C3")],
                }, headers: false);
            }
            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Null(sheet.Root!.Element(ns + "autoFilter"));
            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            Assert.NotNull(table.Root!.Element(ns + "autoFilter"));
            string workbook = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/workbook.xml"));
            Assert.DoesNotContain("_FilterDatabase", workbook);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_TableAndHyperlinkRelationshipsDoNotCollide()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "both.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["k", "v"],
                    ["a", new Hyperlink("https://example.com/a")],
                    ["b", new Hyperlink("https://example.com/b")],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                }, headers: false);
            }
            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            Assert.Equal("rId1", sheet.Root!.Element(ns + "tableParts")!.Element(ns + "tablePart")!.Attribute(r + "id")!.Value);
            var hyperlinks = sheet.Root!.Element(ns + "hyperlinks")!.Elements(ns + "hyperlink").ToList();
            Assert.Equal(["rId2", "rId3"], hyperlinks.Select(h => h.Attribute(r + "id")!.Value));
            string rels = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/_rels/sheet1.xml.rels"));
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table1.xml\"", rels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/a\"", rels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/b\"", rels);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_BadTableHeaderFailsAndPublishesNothing()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "bad.xlsx");
            File.WriteAllText(path, "SENTINEL");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                [
                    ["Name", null],
                    ["a", 1],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Sales", "A1:B2")],
                }, headers: false));
                Assert.Contains("header cell B1 must hold text", ex.Message);
            }
            Assert.Equal("SENTINEL", File.ReadAllText(path));

            string other = Path.Combine(dir, "other.xlsx");
            using (var writer = new XlsxWriter(other))
            {
                writer.AddSheet("Data");
                var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                [
                    ["Name", "Qty"],
                    ["a", 1],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Sales", "A1:B2", columns: ["Name", "Amount"])],
                }, headers: false));
                Assert.Contains("does not match header cell B1", ex.Message);
            }
            Assert.False(File.Exists(other));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_BadTableHeaders_ShortRowDuplicateAndFormula()
    {
        string dir = NewTempDir();
        try
        {
            foreach (var (rows, message) in new (object?[][], string)[]
            {
                ([new object?[] { "Name" }, new object?[] { 1, 2 }], "header cell B1 must hold text"),
                ([new object?[] { "Name", "name" }, new object?[] { 1, 2 }], "duplicate column name"),
                ([new object?[] { new Formula("\"A\""), "B" }, new object?[] { 1, 2 }], "header cell A1 must hold text"),
            })
            {
                string path = Path.Combine(dir, $"bad-{Guid.NewGuid():N}.xlsx");
                using var writer = new XlsxWriter(path);
                writer.AddSheet("Data");
                var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(rows, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B2")],
                }, headers: false));
                Assert.Contains(message, ex.Message);
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_HyperlinkHeaderNamesTheTableColumn()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "linkhdr.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    [new Hyperlink("https://example.com", text: "Site"), "Visits"],
                    ["a", 1],
                    ["b", 2],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Traffic", "A1:B3")],
                }, headers: false);
            }
            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal(["Site", "Visits"], table.Root!.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").Select(c => c.Attribute("name")!.Value));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void TableNamesAreUniqueAcrossSheetsIgnoringCase()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "dups.xlsx");
            using var writer = new XlsxWriter(path);
            writer.AddSheet("One");
            writer.WriteSheet(SalesRows(), new SheetOptions
            {
                Tables = [new ExcelTable("Sales", "A1:C3")],
            }, headers: false);
            writer.AddSheet("Two");
            var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(SalesRows(), new SheetOptions
            {
                Tables = [new ExcelTable("sales", "A1:C3")],
            }, headers: false));
            Assert.Contains("Excel ignores case", ex.Message);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_MultipleTablesOnMultipleSheetsGetSequentialIds()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "multi.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("One");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables =
                    [
                        new ExcelTable("First", "A1:B3"),
                        new ExcelTable("Second", "C1:C3"),
                    ],
                }, headers: false);
                writer.AddSheet("Two");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [new ExcelTable("Third", "A1:C3")],
                }, headers: false);
            }
            XDocument sheet1 = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal("2", sheet1.Root!.Element(ns + "tableParts")!.Attribute("count")!.Value);
            XDocument sheet2 = LoadXmlEntry(path, "xl/worksheets/sheet2.xml");
            Assert.Equal("1", sheet2.Root!.Element(ns + "tableParts")!.Attribute("count")!.Value);
            Assert.Equal("3", LoadXmlEntry(path, "xl/tables/table3.xml").Root!.Attribute("id")!.Value);
            string rels1 = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/_rels/sheet1.xml.rels"));
            Assert.Contains("Id=\"rId1\"", rels1);
            Assert.Contains("../tables/table1.xml", rels1);
            Assert.Contains("Id=\"rId2\"", rels1);
            Assert.Contains("../tables/table2.xml", rels1);
            string rels2 = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/_rels/sheet2.xml.rels"));
            Assert.Contains("../tables/table3.xml", rels2);
            string contentTypes = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "[Content_Types].xml"));
            Assert.Contains("/xl/tables/table1.xml", contentTypes);
            Assert.Contains("/xl/tables/table2.xml", contentTypes);
            Assert.Contains("/xl/tables/table3.xml", contentTypes);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_WritesTablePartRecordsAndRelationships()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "table.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [new ExcelTable("Sales", "A1:C3", styleName: "TableStyleLight9",
                        showFirstColumn: true, showLastColumn: true, showRowStripes: false, showColumnStripes: true)],
                }, headers: false);
            }

            byte[] table = ReadEntry(path, "xl/tables/table1.bin");
            var records = ReadRecords(table);
            byte[] begin = table[records.Single(r => r.Id == 0x157).Offset..];
            int beginOffset = records.Single(r => r.Id == 0x157).Offset;
            Assert.Equal(0, BitConverter.ToInt32(table, beginOffset));
            Assert.Equal(2, BitConverter.ToInt32(table, beginOffset + 4));
            Assert.Equal(0, BitConverter.ToInt32(table, beginOffset + 8));
            Assert.Equal(2, BitConverter.ToInt32(table, beginOffset + 12));
            Assert.Equal(1, BitConverter.ToInt32(table, beginOffset + 24));
            Assert.Equal(0, BitConverter.ToInt32(table, beginOffset + 28));
            Assert.Equal(0, BitConverter.ToInt32(table, beginOffset + 32));
            string name = ReadNullableWide(table, beginOffset + 64, out int next);
            Assert.Equal("Sales", name);
            string display = ReadNullableWide(table, next, out _);
            Assert.Equal("Sales", display);

            var filter = records.Single(r => r.Id == 0xA1);
            Assert.Equal(0, BitConverter.ToInt32(table, filter.Offset));
            Assert.Equal(2, BitConverter.ToInt32(table, filter.Offset + 4));
            Assert.Equal(0, BitConverter.ToInt32(table, filter.Offset + 8));
            Assert.Equal(2, BitConverter.ToInt32(table, filter.Offset + 12));

            var columns = records.Where(r => r.Id == 0x15B).Select(r =>
            {
                string caption = ReadNullableWide(table, r.Offset + 24, out int afterName);
                caption = ReadNullableWide(table, afterName, out _);
                return caption;
            }).ToList();
            Assert.Equal(["Product", "Units", "Unit price"], columns);
            var style = records.Single(r => r.Id == 0x201);
            ushort flags = BitConverter.ToUInt16(table, style.Offset);
            Assert.Equal((ushort)0x0B, flags);
            string styleName = ReadNullableWide(table, style.Offset + 2, out _);
            Assert.Equal("TableStyleLight9", styleName);
            Assert.Contains(records, r => r.Id == 0x158);

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var sheetRecords = ReadRecords(sheet);
            int beginParts = sheetRecords.Single(r => r.Id == 0x294).Offset;
            Assert.Equal(1, BitConverter.ToInt32(sheet, beginParts));
            var listPart = sheetRecords.Single(r => r.Id == 0x295);
            string relId = ReadNullableWide(sheet, listPart.Offset, out _);
            Assert.Equal("rId2", relId);
            Assert.Contains(sheetRecords, r => r.Id == 0x296);

            string rels = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/_rels/sheet1.bin.rels"));
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", rels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table1.bin\"", rels);
            string contentTypes = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "[Content_Types].xml"));
            Assert.Contains("/xl/tables/table1.bin", contentTypes);
            Assert.Contains("application/vnd.ms-excel.table", contentTypes);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_TableTotalsMetadataAndHeaderlessFilter()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "totals.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", 2],
                    ["b", 3],
                    ["Total", 5],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B4", totalsRow: true)],
                }, headers: false);
            }
            byte[] table = ReadEntry(path, "xl/tables/table1.bin");
            var records = ReadRecords(table);
            int begin = records.Single(r => r.Id == 0x157).Offset;
            Assert.Equal(1, BitConverter.ToInt32(table, begin + 28));
            Assert.Equal(1, BitConverter.ToInt32(table, begin + 32));
            var filter = records.Single(r => r.Id == 0xA1);
            Assert.Equal(0, BitConverter.ToInt32(table, filter.Offset));
            Assert.Equal(2, BitConverter.ToInt32(table, filter.Offset + 4));
            var columns = records.Where(r => r.Id == 0x15B).Select(r => r.Offset).ToList();
            Assert.Equal(0, BitConverter.ToInt32(table, columns[0] + 4));
            // Column 0 label "Total", column 1 ilta sum (6).
            int offset = columns[0] + 24;
            _ = ReadNullableWide(table, offset, out offset);
            _ = ReadNullableWide(table, offset, out offset);
            Assert.Equal("Total", ReadNullableWide(table, offset, out _));
            Assert.Equal(6, BitConverter.ToInt32(table, columns[1] + 4));
            Assert.DoesNotContain(records, r => r.Id == 0x160);

            string headerless = Path.Combine(dir, "headerless.xlsb");
            using (var writer = new XlsbWriter(headerless))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["a", 2],
                    ["b", 3],
                    ["Total", 5],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Plain", "A1:B3", headerRow: false, totalsRow: true)],
                }, headers: false);
            }
            byte[] plain = ReadEntry(headerless, "xl/tables/table1.bin");
            var plainRecords = ReadRecords(plain);
            Assert.DoesNotContain(plainRecords, r => r.Id is 0xA1 or 0xA2);
            int plainBegin = plainRecords.Single(r => r.Id == 0x157).Offset;
            Assert.Equal(1, BitConverter.ToInt32(plain, plainBegin + 28));
            Assert.Equal(1, BitConverter.ToInt32(plain, plainBegin + 32));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_ExplicitTotalsFunctionsAndCustomFormula()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "explicit.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", 2],
                    ["b", 3],
                    ["Total", 5],
                ], new SheetOptions
                {
                    Tables =
                    [
                        new ExcelTable("Tbl", "A1:B4", totalsRow: true, totalsRowFunctions: ["label", "average"]),
                    ],
                }, headers: false);
            }
            byte[] table = ReadEntry(path, "xl/tables/table1.bin");
            var records = ReadRecords(table);
            var columns = records.Where(r => r.Id == 0x15B).Select(r => r.Offset).ToList();
            Assert.Equal(0, BitConverter.ToInt32(table, columns[0] + 4));
            Assert.Equal(1, BitConverter.ToInt32(table, columns[1] + 4));

            string custom = Path.Combine(dir, "custom.xlsb");
            using (var writer = new XlsbWriter(custom))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", 2],
                    ["b", 3],
                    ["Total", "=SUM(B2:B3)"],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B4", totalsRow: true)],
                }, headers: false);
            }
            byte[] customTable = ReadEntry(custom, "xl/tables/table1.bin");
            var customRecords = ReadRecords(customTable);
            var customColumns = customRecords.Where(r => r.Id == 0x15B).Select(r => r.Offset).ToList();
            Assert.Equal(0, BitConverter.ToInt32(customTable, customColumns[0] + 4));
            Assert.Equal(9, BitConverter.ToInt32(customTable, customColumns[1] + 4)); // ILTA_CUSTOM
            var totalsFormula = Assert.Single(customRecords, r => r.Id == 0x160);
            Assert.Equal((byte)0, customTable[totalsFormula.Offset]);
            Assert.Equal(
                "25010000000200000001c001c042010400",
                Convert.ToHexString(customTable.AsSpan(totalsFormula.Offset + 5, 17)).ToLowerInvariant());

            string badPath = Path.Combine(dir, "badlabel.xlsb");
            using (var writer = new XlsbWriter(badPath))
            {
                writer.AddSheet("Data");
                var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", 2],
                    ["b", 3],
                    ["Total", 5],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B4", totalsRow: true, totalsRowFunctions: ["label", "label"])],
                }, headers: false));
                Assert.Contains("label totals cell", ex.Message);
            }
            Assert.False(File.Exists(badPath));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_StreamedSheetModeWritesTable()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "streamed.xlsx");
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [new ExcelTable("Sales", "A1:C3")],
                }, headers: false);
            }
            XDocument table = LoadXmlEntry(path, "xl/tables/table1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal(["Product", "Units", "Unit price"],
                table.Root!.Element(ns + "tableColumns")!.Elements(ns + "tableColumn").Select(c => c.Attribute("name")!.Value));
            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Equal("1", sheet.Root!.Element(ns + "tableParts")!.Attribute("count")!.Value);
            Assert.Equal("A1:C3", sheet.Root!.Element(ns + "dimension")!.Attribute("ref")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_TableOverWholeDataSuppressesSheetAutoFilter()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "full.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    AutoFilter = true,
                    Tables = [new ExcelTable("Full", "A1:C3")],
                }, headers: false);
            }
            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var records = ReadRecords(sheet);
            Assert.DoesNotContain(records, r => r.Id == 0xA1);
            byte[] table = ReadEntry(path, "xl/tables/table1.bin");
            Assert.Contains(ReadRecords(table), r => r.Id == 0xA1);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_MultipleSheetsAndBadHeaderFailure()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "multi.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("One");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables =
                    [
                        new ExcelTable("First", "A1:B3"),
                        new ExcelTable("Second", "C1:C3"),
                    ],
                }, headers: false);
                writer.AddSheet("Two");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [new ExcelTable("Third", "A1:C3")],
                }, headers: false);
            }
            string rels1 = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/_rels/sheet1.bin.rels"));
            Assert.Contains("../tables/table1.bin", rels1);
            Assert.Contains("../tables/table2.bin", rels1);
            string rels2 = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/_rels/sheet2.bin.rels"));
            Assert.Contains("../tables/table3.bin", rels2);
            Assert.NotNull(ReadEntry(path, "xl/tables/table3.bin"));

            string bad = Path.Combine(dir, "bad.xlsb");
            File.WriteAllText(bad, "SENTINEL");
            using (var writer = new XlsbWriter(bad))
            {
                writer.AddSheet("Data");
                var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                [
                    ["Name", "Qty"],
                    ["a", 1],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Sales", "A1:B2", columns: ["Name", "Amount"])],
                }, headers: false));
                Assert.Contains("does not match header cell B1", ex.Message);
            }
            Assert.Equal("SENTINEL", File.ReadAllText(bad));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
