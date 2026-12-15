using SpreadSheetTasks;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class PivotTests
{
    private static string ReadEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static byte[] ReadEntryBytes(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    private static object?[][] SalesRows() =>
    [
        ["Region", "Quarter", "Sales"],
        ["North", "Q1", 1300],
        ["South", "Q1", 1600],
        ["North", "Q2", 1400],
    ];

    private static ExcelTable SalesTable() => new("SalesTable", "A1:C4");

    [Fact]
    public void PivotModels_ValidateArguments()
    {
        Assert.Throws<ArgumentException>(() => new PivotValue("Sales", "median"));
        Assert.Throws<ArgumentException>(() => new PivotValue(""));
        Assert.Throws<ArgumentException>(() => new PivotTable(
            SalesTable(), new[] { "Region", "Quarter" }, new[] { new PivotValue("Sales") }));
        Assert.Throws<ArgumentException>(() => new PivotTable(
            SalesTable(), "Region", new[] { new PivotValue("Sales") }, columns: "Region"));
        Assert.Throws<ArgumentException>(() => new PivotTable(
            SalesTable(), "Region", new[] { new PivotValue("Sales") }, name: "1Bad"));
        Assert.Throws<ArgumentException>(() => new PivotTable(
            SalesTable(), "Region", new[] { new PivotValue("Sales") }, location: "A1:B2"));
    }

    [Fact]
    public void XlsxWriter_Pivot_SameSheetBelowTable()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [SalesTable()],
                    Pivots =
                    [
                        new PivotTable(
                            SalesTable(),
                            rows: "Region",
                            values: [new PivotValue("Sales", numberFormat: "#,##0")],
                            columns: "Quarter",
                            location: "A6"),
                    ],
                }, headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("Sum of Sales", rows[5][0]);
            Assert.Equal("Column Labels", rows[5][1]);
            Assert.Equal("Row Labels", rows[6][0]);
            Assert.Equal("Q1", rows[6][1]);
            Assert.Equal("Q2", rows[6][2]);
            Assert.Equal("Grand Total", rows[6][3]);
            Assert.Equal("North", rows[7][0]);
            Assert.Equal(1300L, rows[7][1]);
            Assert.Equal(1400L, rows[7][2]);
            Assert.Equal(2700L, rows[7][3]);
            Assert.Equal("South", rows[8][0]);
            Assert.Equal(1600L, rows[8][1]);
            Assert.Equal(1600L, rows[8][3]);
            Assert.Equal("Grand Total", rows[9][0]);
            Assert.Equal(2900L, rows[9][1]);
            Assert.Equal(4300L, rows[9][3]);

            string cache = ReadEntry(path, "xl/pivotCache/pivotCacheDefinition1.xml");
            Assert.Contains("recordCount=\"3\"", cache);
            Assert.Contains("<cacheField name=\"Region\"", cache);
            Assert.Contains("<cacheField name=\"Sales\"", cache);
            Assert.Contains("containsNumber=\"1\"", cache);
            Assert.Contains("<s v=\"North\"/>", cache);

            string table = ReadEntry(path, "xl/pivotTables/pivotTable1.xml");
            Assert.Contains("<location ref=\"A6:D10\"", table);
            Assert.Contains("<pivotField axis=\"axisRow\" showAll=\"0\">", table);
            Assert.Contains("<pivotField axis=\"axisCol\" showAll=\"0\">", table);
            Assert.Contains("<dataField name=\"Sum of Sales\" fld=\"2\" baseField=\"0\" baseItem=\"0\" numFmtId=\"", table);
            Assert.Contains("<pivotTableStyleInfo name=\"PivotStyleLight16\"", table);

            string workbook = ReadEntry(path, "xl/workbook.xml");
            Assert.Contains("<pivotCaches><pivotCache cacheId=\"1\"", workbook);
            string rels = ReadEntry(path, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("/pivotTable\" Target=\"../pivotTables/pivotTable1.xml\"", rels);
            string tableRels = ReadEntry(path, "xl/pivotTables/_rels/pivotTable1.xml.rels");
            Assert.Contains("pivotCacheDefinition1.xml", tableRels);
            string contentTypes = ReadEntry(path, "[Content_Types].xml");
            Assert.Contains("pivotCacheDefinition+xml", contentTypes);
            Assert.Contains("pivotTable+xml", contentTypes);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Pivot_CrossSheet()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [SalesTable()],
                    Pivots =
                    [
                        new PivotTable(
                            SalesTable(),
                            rows: "Region",
                            values: [new PivotValue("Sales", "average", name: "Avg Sales")],
                            location: "Summary!B3",
                            name: "SummaryPivot"),
                    ],
                }, headers: false);
                writer.AddSheet("Summary");
                writer.WriteSheet(new object?[][] { }, headers: false);
            }

            // The Summary sheet holds only pivot output starting at B3; assert
            // on its XML (the streaming reader offsets sparse first rows).
            string summaryXml = ReadEntry(path, "xl/worksheets/sheet2.xml");
            Assert.Contains("<c r=\"B3\" t=\"s\">", summaryXml);
            Assert.Contains("<c r=\"B4\" t=\"s\">", summaryXml);
            Assert.Contains("<v>1350</v>", summaryXml);
            string sharedStrings = ReadEntry(path, "xl/sharedStrings.xml");
            Assert.Contains("<t>Row Labels</t>", sharedStrings);
            Assert.Contains("<t>Avg Sales</t>", sharedStrings);
            Assert.Contains("<t>Grand Total</t>", sharedStrings);

            string table = ReadEntry(path, "xl/pivotTables/pivotTable1.xml");
            Assert.Contains("name=\"SummaryPivot\"", table);
            Assert.Contains("subtotal=\"average\"", table);
            string summaryRels = ReadEntry(path, "xl/worksheets/_rels/sheet2.xml.rels");
            Assert.Contains("pivotTables/pivotTable1.xml", summaryRels);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Pivot_InsideDataThrows()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using var writer = new XlsxWriter(path);
            writer.AddSheet("Data");
            Assert.Throws<ArgumentException>(() => writer.WriteSheet(SalesRows(), new SheetOptions
            {
                Tables = [SalesTable()],
                Pivots =
                [
                    new PivotTable(
                        SalesTable(), rows: "Region",
                        values: [new PivotValue("Sales")], location: "A2"),
                ],
            }, headers: false));
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Pivot_UnknownFieldThrows()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using var writer = new XlsxWriter(path);
            writer.AddSheet("Data");
            var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(SalesRows(), new SheetOptions
            {
                Tables = [SalesTable()],
                Pivots =
                [
                    new PivotTable(
                        SalesTable(), rows: "Nope",
                        values: [new PivotValue("Sales")], location: "A6"),
                ],
            }, headers: false));
            Assert.Contains("not a column of", ex.Message);
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_Pivots_RefusedForNow()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using var writer = new XlsbWriter(path);
            writer.AddSheet("Data");
            Assert.Throws<UnsupportedFeatureException>(() => writer.WriteSheet(SalesRows(), new SheetOptions
            {
                Tables = [SalesTable()],
                Pivots =
                [
                    new PivotTable(
                        SalesTable(), rows: "Region",
                        values: [new PivotValue("Sales")], location: "A6"),
                ],
            }, headers: false));
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }
}
