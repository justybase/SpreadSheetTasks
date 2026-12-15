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
    public void XlsxWriter_PivotSlicerAndTimeline_WriteParts()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                var table = new ExcelTable("SalesTable", "A1:C4");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "When", "Sales"],
                    ["North", new DateTime(2024, 1, 15), 1300],
                    ["South", new DateTime(2024, 6, 20), 1600],
                    ["North", new DateTime(2024, 11, 5), 1400],
                }, new SheetOptions
                {
                    Tables = [table],
                    Pivots =
                    [
                        new PivotTable(
                            table, rows: "Region",
                            values: [new PivotValue("Sales")],
                            location: "A6", name: "ByRegion"),
                    ],
                    PivotSlicers =
                    [
                        new PivotSlicer("ByRegion", "Region", anchor: "E2"),
                    ],
                    Timelines =
                    [
                        new Timeline("ByRegion", "When", anchor: "E5"),
                    ],
                }, headers: false);
            }

            string slicerPart = ReadEntry(path, "xl/slicers/slicer1.xml");
            Assert.Contains("<slicer name=\"Region\" cache=\"Slicer_Region\" caption=\"Region\" rowHeight=\"241300\"/>", slicerPart);

            string slicerCache = ReadEntry(path, "xl/slicerCaches/slicerCache1.xml");
            Assert.Contains("name=\"Slicer_Region\" sourceName=\"Region\"", slicerCache);
            Assert.Contains("<pivotTable tabId=\"1\" name=\"ByRegion\"/>", slicerCache);
            Assert.Contains("<items count=\"2\"><i x=\"0\" s=\"1\"/><i x=\"1\" s=\"1\"/></items>", slicerCache);

            string timelinePart = ReadEntry(path, "xl/timelines/timeline1.xml");
            Assert.Contains("<timeline name=\"When\" cache=\"Timeline_When\" caption=\"When\"", timelinePart);
            Assert.Contains("scrollPosition=\"2024-01-01T00:00:00\"", timelinePart);

            string timelineCache = ReadEntry(path, "xl/timelineCaches/timelineCache1.xml");
            Assert.Contains("name=\"Timeline_When\" sourceName=\"When\"", timelineCache);
            Assert.Contains("startDate=\"2024-01-01T00:00:00\" endDate=\"2025-01-01T00:00:00\"", timelineCache);

            string cacheDef = ReadEntry(path, "xl/pivotCache/pivotCacheDefinition1.xml");
            Assert.Contains("<x14:pivotCacheDefinition pivotCacheId=\"", cacheDef);

            string drawing = ReadEntry(path, "xl/drawings/drawing1.xml");
            Assert.Contains("<sle:slicer", drawing);
            Assert.Contains("<tsle:timeslicer", drawing);

            string sheet = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<x14:slicerList>", sheet);
            Assert.Contains("<x15:timelineRefs>", sheet);

            string workbook = ReadEntry(path, "xl/workbook.xml");
            Assert.Contains("<definedName name=\"Slicer_Region\">#N/A</definedName>", workbook);
            Assert.Contains("<definedName name=\"Timeline_When\">#N/A</definedName>", workbook);
            Assert.Contains("<x15:slicerCaches>", workbook);
            Assert.Contains("<x15:timelineCacheRefs>", workbook);

            string contentTypes = ReadEntry(path, "[Content_Types].xml");
            Assert.Contains("timelines/timeline1.xml", contentTypes);
            Assert.Contains("timelineCaches/timelineCache1.xml", contentTypes);

            string sheetRels = ReadEntry(path, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("relationships/timeline\" Target=\"../timelines/timeline1.xml\"", sheetRels);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_PivotSlicerAndTimeline_WriteParts()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                var table = new ExcelTable("SalesTable", "A1:C4");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "When", "Sales"],
                    ["North", new DateTime(2024, 1, 15), 1300],
                    ["South", new DateTime(2024, 6, 20), 1600],
                    ["North", new DateTime(2024, 11, 5), 1400],
                }, new SheetOptions
                {
                    Tables = [table],
                    Pivots =
                    [
                        new PivotTable(
                            table, rows: "Region",
                            values: [new PivotValue("Sales")],
                            location: "A6", name: "ByRegion"),
                    ],
                    PivotSlicers =
                    [
                        new PivotSlicer("ByRegion", "Region", anchor: "E2"),
                    ],
                    Timelines =
                    [
                        new Timeline("ByRegion", "When", anchor: "E5"),
                    ],
                }, headers: false);
            }

            byte[] slicerPart = ReadEntryBytes(path, "xl/slicers/slicer1.bin");
            Assert.Contains(ReadBiffRecords(slicerPart), record => record.Id == 0x43B);

            byte[] pivotCachePart = ReadEntryBytes(path, "xl/slicerCaches/slicerCache1.bin");
            var pivotCacheRecords = ReadBiffRecords(pivotCachePart);
            Assert.Contains(pivotCacheRecords, record => record.Id == 0x44C);
            Assert.Contains(pivotCacheRecords, record => record.Id == 0x44E);

            string timelinePart = ReadEntry(path, "xl/timelines/timeline1.xml");
            Assert.Contains("<timeline name=\"When\" cache=\"Timeline_When\"", timelinePart);
            string timelineCache = ReadEntry(path, "xl/timelineCaches/timelineCache1.xml");
            Assert.Contains("startDate=\"2024-01-01T00:00:00\" endDate=\"2025-01-01T00:00:00\"", timelineCache);

            string drawing = ReadEntry(path, "xl/drawings/drawing1.xml");
            Assert.Contains("<sle:slicer", drawing);
            Assert.Contains("<tsle:timeslicer", drawing);

            byte[] workbook = ReadEntryBytes(path, "xl/workbook.bin");
            var workbookRecords = ReadBiffRecords(workbook);
            Assert.Contains(workbookRecords, record => record.Id == 0x81B);
            Assert.Contains(workbookRecords, record => record.Id == 0x823);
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
    public void XlsbWriter_Pivot_SameSheetBelowTable()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                var table = SalesTable();
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [table],
                    Pivots =
                    [
                        new PivotTable(
                            table, rows: "Region",
                            values: [new PivotValue("Sales", numberFormat: "#,##0")],
                            columns: "Quarter", location: "A6"),
                    ],
                }, headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("Sum of Sales", rows[5][0]);
            Assert.Equal("Column Labels", rows[5][1]);
            Assert.Equal("Q1", rows[6][1]);
            Assert.Equal("Grand Total", rows[6][3]);
            Assert.Equal("North", rows[7][0]);
            Assert.Equal(1300L, rows[7][1]);
            Assert.Equal(2700L, rows[7][3]);
            Assert.Equal("Grand Total", rows[9][0]);
            Assert.Equal(4300L, rows[9][3]);

            byte[] cache = ReadEntryBytes(path, "xl/pivotCache/pivotCacheDefinition1.bin");
            var cacheRecords = ReadBiffRecords(cache);
            Assert.Contains(cacheRecords, record => record.Id == 0xB3);
            Assert.Contains(cacheRecords, record => record.Id == 0xBB);
            Assert.Equal(3, cacheRecords.Count(record => record.Id == 0xB7));
            Assert.Contains(cacheRecords, record => record.Id == 0x18);

            byte[] tableBin = ReadEntryBytes(path, "xl/pivotTables/pivotTable1.bin");
            var tableRecords = ReadBiffRecords(tableBin);
            Assert.Contains(tableRecords, record => record.Id == 0x118);
            Assert.Contains(tableRecords, record => record.Id == 0x13A);
            Assert.Contains(tableRecords, record => record.Id == 0x125);

            byte[] workbook = ReadEntryBytes(path, "xl/workbook.bin");
            Assert.Contains(ReadBiffRecords(workbook), record => record.Id == 0x180);
            string sheetRels = ReadEntry(path, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("pivotTables/pivotTable1.bin", sheetRels);
            string contentTypes = ReadEntry(path, "[Content_Types].xml");
            Assert.Contains("pivotCacheDefinition", contentTypes);
            Assert.Contains("pivotTable", contentTypes);
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static List<(int Id, byte[] Payload)> ReadBiffRecords(byte[] data)
    {
        var result = new List<(int, byte[])>();
        int i = 0;
        while (i < data.Length)
        {
            int id = ReadVarint(data, ref i);
            int length = ReadVarint(data, ref i);
            result.Add((id, data[i..(i + length)]));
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
                return value;
            shift += 7;
        }
    }
}
