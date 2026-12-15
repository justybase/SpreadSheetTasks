using SpreadSheetTasks;
using System.Buffers.Binary;
using System.Data;
using System.IO.Compression;
using System.Reflection;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class UpdaterTests
{
    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void ReplaceSheetData_RoundTripsThroughExistingReader(string extension)
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Old", 1],
                    ["Old2", 2]
                }, ["Name", "Amount"]);
                writer.AddSheet("Other");
                writer.WriteSheet(new object?[][] { ["Keep"] }, headers: false);
            }

            var rows = new object?[][]
            {
                ["Alice", 10, "2025-02-03", true],
                [],
                ["Bob & <x>", null, "2025-03-04", false],
                [null, null, null, null]
            };

            {
                if (extension == ".xlsx")
                {
                    using var xlsx = new XlsxUpdater(source);
                    Assert.Equal(["Data", "Other"], xlsx.GetSheetNames());
                    xlsx.ReplaceSheetData("Data", rows, new ReplaceSheetDataOptions
                    {
                        Headers = ["Name", "Amount", "When", "Active"]
                    });
                    xlsx.Save(output);
                }
                else
                {
                    using var xlsb = new XlsbUpdater(source);
                    Assert.Equal(["Data", "Other"], xlsb.GetSheetNames());
                    xlsb.ReplaceSheetData("Data", rows, new ReplaceSheetDataOptions
                    {
                        Headers = ["Name", "Amount", "When", "Active"]
                    });
                    xlsb.Save(output);
                }
            }

            using (var reader = new XlsxOrXlsbReadOrEdit())
            {
                reader.Open(output);
                reader.ActualSheetName = "Data";
                Assert.True(reader.Read());
                Assert.Equal("Name", reader.GetValue(0));
                Assert.Equal("Active", reader.GetValue(3));
                Assert.True(reader.Read());
                Assert.Equal("Alice", reader.GetValue(0));
                Assert.Equal(10L, reader.GetValue(1));
                Assert.Equal("2025-02-03", reader.GetValue(2));
                Assert.Equal(true, reader.GetValue(3));
                Assert.True(reader.Read());
                Assert.All(Enumerable.Range(0, 4), column => Assert.Equal(DBNull.Value, reader.GetValue(column)));
                Assert.True(reader.Read());
                Assert.Equal("Bob & <x>", reader.GetValue(0));
                Assert.Equal(DBNull.Value, reader.GetValue(1));
                Assert.Equal(false, reader.GetValue(3));
                Assert.False(reader.Read());
            }

            using var otherReader = new XlsxOrXlsbReadOrEdit();
            otherReader.Open(output);
            otherReader.ActualSheetName = "Other";
            Assert.True(otherReader.Read());
            Assert.Equal("Keep", otherReader.GetValue(0));
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void ReplaceSheetData_StreamsEnumerableRows(string extension)
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["Old", 1] }, headers: false);
            }

            int pulled = 0;
            IEnumerable<object?[]> Rows()
            {
                object?[][] data =
                [
                    ["Alice", 10],
                    ["Bob"],
                    ["Carol", 30, "extra-truncated"],
                ];
                foreach (object?[] row in data)
                {
                    pulled++;
                    yield return row;
                }
            }

            if (extension == ".xlsx")
            {
                using var updater = new XlsxUpdater(source);
                updater.ReplaceSheetData("Data", Rows(), new ReplaceSheetDataOptions { Headers = ["Name", "Amount"] });
                updater.Save(output);
            }
            else
            {
                using var updater = new XlsbUpdater(source);
                updater.ReplaceSheetData("Data", Rows(), new ReplaceSheetDataOptions { Headers = ["Name", "Amount"] });
                updater.Save(output);
            }
            Assert.Equal(3, pulled);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(4, rows.Count);
            Assert.Equal("Alice", rows[1][0]);
            Assert.Equal(10L, rows[1][1]);
            Assert.Equal("Bob", rows[2][0]);
            Assert.True(rows[2][1] is null or DBNull);
            Assert.Equal("Carol", rows[3][0]);
        }
        finally
        {
            File.Delete(source);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void ReplaceSheetData_ToArrayAndGeneralFallback_DoNotChangeSource(string extension)
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["Original", 1] }, ["Text", "Number"]);
                writer.AddSheet("Other");
                writer.WriteSheet(new object?[][] { ["Keep"] }, headers: false);
            }

            byte[] originalSheet = ReadPart(source, extension == ".xlsx" ? "xl/worksheets/sheet1.xml" : "xl/worksheets/sheet1.bin");
            byte[] originalOtherSheet = ReadPart(source, extension == ".xlsx" ? "xl/worksheets/sheet2.xml" : "xl/worksheets/sheet2.bin");
            byte[] originalWorkbook = ReadPart(source, extension == ".xlsx" ? "xl/workbook.xml" : "xl/workbook.bin");
            byte[] packageBytes;
            if (extension == ".xlsx")
            {
                using var updater = new XlsxUpdater(source);
                updater.ReplaceSheetData("Data", new object?[][] { ["Changed", 2.5] },
                    new ReplaceSheetDataOptions { Headers = ["Text", "Number"], StyleFallback = ReplaceSheetDataStyleFallback.General });
                packageBytes = updater.ToArray();
            }
            else
            {
                using var updater = new XlsbUpdater(source);
                updater.ReplaceSheetData("Data", new object?[][] { ["Changed", 2.5] },
                    new ReplaceSheetDataOptions { Headers = ["Text", "Number"], StyleFallback = ReplaceSheetDataStyleFallback.General });
                packageBytes = updater.ToArray();
            }

            File.WriteAllBytes(output, packageBytes);
            Assert.Equal(originalSheet, ReadPart(source, extension == ".xlsx" ? "xl/worksheets/sheet1.xml" : "xl/worksheets/sheet1.bin"));
            Assert.NotEqual(originalSheet, ReadPart(output, extension == ".xlsx" ? "xl/worksheets/sheet1.xml" : "xl/worksheets/sheet1.bin"));
            Assert.Equal(originalOtherSheet, ReadPart(output, extension == ".xlsx" ? "xl/worksheets/sheet2.xml" : "xl/worksheets/sheet2.bin"));
            Assert.Equal(originalWorkbook, ReadPart(output, extension == ".xlsx" ? "xl/workbook.xml" : "xl/workbook.bin"));
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void ReplaceSheetData_AcceptsDataTable(string extension)
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["old", 0] }, headers: ["Text", "Value"]);
            }

            var table = new DataTable();
            table.Columns.Add("Text", typeof(string));
            table.Columns.Add("Value", typeof(int));
            table.Rows.Add("new", 42);

            if (extension == ".xlsx")
            {
                using var updater = new XlsxUpdater(source);
                updater.ReplaceSheetData("Data", table, new ReplaceSheetDataOptions { Headers = ["Text", "Value"] });
                updater.Save(output);
            }
            else
            {
                using var updater = new XlsbUpdater(source);
                updater.ReplaceSheetData("Data", table, new ReplaceSheetDataOptions { Headers = ["Text", "Value"] });
                updater.Save(output);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            reader.ActualSheetName = "Data";
            Assert.True(reader.Read());
            Assert.Equal("Text", reader.GetValue(0));
            Assert.True(reader.Read());
            Assert.Equal("new", reader.GetValue(0));
            Assert.Equal(42L, reader.GetValue(1));
            Assert.False(reader.Read());
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void ReplaceSheetData_ReaderFailureCanBeRetried(string extension)
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string arrayOutput = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["old"] }, ["Value"]);
            }

            var failedTable = new DataTable();
            failedTable.Columns.Add("Value", typeof(string));
            int rowsBeforeFailure = extension == ".xlsb" ? 16_385 : 4_097;
            for (int i = 0; i <= rowsBeforeFailure; i++)
                failedTable.Rows.Add("discarded before failure");

            var retryTable = new DataTable();
            retryTable.Columns.Add("Value", typeof(string));
            retryTable.Rows.Add("retry succeeded");

            var secondReplacementTable = new DataTable();
            secondReplacementTable.Columns.Add("Value", typeof(string));
            secondReplacementTable.Rows.Add("second replacement wins");

            if (extension == ".xlsx")
            {
                using var updater = new XlsxUpdater(source);
                using (IDataReader inner = failedTable.CreateDataReader())
                using (IDataReader failing = ThrowAfterReads(inner, readsBeforeThrow: rowsBeforeFailure))
                {
                    Assert.Throws<InvalidOperationException>(() => updater.ReplaceSheetData("Data", failing,
                        new ReplaceSheetDataOptions { Headers = ["Value"] }));
                }
                using (IDataReader reader = failedTable.CreateDataReader())
                    updater.ReplaceSheetData("Data", reader, new ReplaceSheetDataOptions { Headers = ["Value"] });
                updater.Save(output);
                File.WriteAllBytes(arrayOutput, updater.ToArray());
                AssertStreamedRows(arrayOutput, failedTable.Rows.Count);

                using (IDataReader reader = retryTable.CreateDataReader())
                    updater.ReplaceSheetData("Data", reader, new ReplaceSheetDataOptions { Headers = ["Value"] });
                using (IDataReader reader = secondReplacementTable.CreateDataReader())
                    updater.ReplaceSheetData("Data", reader, new ReplaceSheetDataOptions { Headers = ["Value"] });
                updater.Save(output);
            }
            else
            {
                using var updater = new XlsbUpdater(source);
                using (IDataReader inner = failedTable.CreateDataReader())
                using (IDataReader failing = ThrowAfterReads(inner, readsBeforeThrow: rowsBeforeFailure))
                {
                    Assert.Throws<InvalidOperationException>(() => updater.ReplaceSheetData("Data", failing,
                        new ReplaceSheetDataOptions { Headers = ["Value"] }));
                }
                using (IDataReader reader = failedTable.CreateDataReader())
                    updater.ReplaceSheetData("Data", reader, new ReplaceSheetDataOptions { Headers = ["Value"] });
                updater.Save(output);
                File.WriteAllBytes(arrayOutput, updater.ToArray());
                AssertStreamedRows(arrayOutput, failedTable.Rows.Count);

                using (IDataReader reader = retryTable.CreateDataReader())
                    updater.ReplaceSheetData("Data", reader, new ReplaceSheetDataOptions { Headers = ["Value"] });
                using (IDataReader reader = secondReplacementTable.CreateDataReader())
                    updater.ReplaceSheetData("Data", reader, new ReplaceSheetDataOptions { Headers = ["Value"] });
                updater.Save(output);
            }

            using var result = new XlsxOrXlsbReadOrEdit();
            result.Open(output);
            result.ActualSheetName = "Data";
            Assert.True(result.Read());
            Assert.Equal("Value", result.GetValue(0));
            Assert.True(result.Read());
            Assert.Equal("second replacement wins", result.GetValue(0));
            Assert.False(result.Read());
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
            DeleteIfExists(arrayOutput);
        }
    }

    [Fact]
    public void ReplaceSheetData_HandlesPrefixedSelfClosingXlsxSheetData()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["old", 1] }, ["Text", "Value"]);
            }

            string worksheetPath = "xl/worksheets/sheet1.xml";
            string xml = System.Text.Encoding.UTF8.GetString(ReadPart(source, worksheetPath));
            int start = xml.IndexOf("<sheetData", StringComparison.Ordinal);
            int openEnd = start < 0 ? -1 : xml.IndexOf('>', start);
            int closeStart = openEnd < 0 ? -1 : xml.IndexOf("</sheetData>", openEnd + 1, StringComparison.Ordinal);
            Assert.True(start >= 0 && openEnd >= 0 && closeStart >= 0, "The test workbook should contain sheetData.");
            xml = string.Concat(
                xml.AsSpan(0, start),
                "<x:sheetData xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>",
                xml.AsSpan(xml.IndexOf("</sheetData>", closeStart, StringComparison.Ordinal) + "</sheetData>".Length));
            WritePart(source, worksheetPath, System.Text.Encoding.UTF8.GetBytes(xml));

            var table = new DataTable();
            table.Columns.Add("Text", typeof(string));
            table.Columns.Add("Value", typeof(int));
            table.Rows.Add("updated", 42);

            using (var updater = new XlsxUpdater(source))
            using (IDataReader reader = table.CreateDataReader())
            {
                updater.ReplaceSheetData("Data", reader, new ReplaceSheetDataOptions { Headers = ["Text", "Value"] });
                updater.Save(output);
            }

            using var worksheetXml = new MemoryStream(ReadPart(output, worksheetPath));
            var document = XDocument.Load(worksheetXml);
            XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var sheetData = document.Descendants(spreadsheet + "sheetData").Single();
            var rows = sheetData.Elements(spreadsheet + "row").ToArray();
            Assert.Equal(2, rows.Length);
            Assert.Equal("A1", (string?)rows[0].Elements(spreadsheet + "c").First().Attribute("r"));
            Assert.Equal("A2", (string?)rows[1].Elements(spreadsheet + "c").First().Attribute("r"));
            var numericCell = rows[1].Elements(spreadsheet + "c")
                .Single(cell => (string?)cell.Attribute("r") == "B2");
            Assert.Equal("42", numericCell.Element(spreadsheet + "v")?.Value);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Fact]
    public void UpdatersRejectUnsupportedFileExtensions()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string renamed = Path.Combine(Path.GetDirectoryName(source)!, Guid.NewGuid().ToString("N") + ".csv");
        try
        {
            using (var writer = new XlsxWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["value"] }, headers: false);
            }
            File.Copy(source, renamed);

            Assert.Throws<NotSupportedException>(() => new XlsxUpdater(renamed));
            Assert.Throws<NotSupportedException>(() => new XlsbUpdater(renamed));
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(renamed);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void ReplaceSheetData_UsesWorkbook1904DateSystem(string extension)
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        DateTime date = new(2025, 2, 3, 12, 30, 0);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new DateTime(2024, 1, 1)] }, ["Date"]);
            }
            SetWorkbook1904DateSystem(source, extension);

            if (extension == ".xlsx")
            {
                using var updater = new XlsxUpdater(source);
                updater.ReplaceSheetData("Data", [[date]]);
                updater.Save(output);
            }
            else
            {
                using var updater = new XlsbUpdater(source);
                updater.ReplaceSheetData("Data", [[date]]);
                updater.Save(output);
            }

            Assert.Equal(date.ToOADate() - 1462d, ReadFirstDateSerial(output, extension), 10);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    private static string CreateXlsbBaseWithRate()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        using (var writer = new XlsbWriter(source))
        {
            writer.AddSheet("Data");
            writer.SetDefinedName(new DefinedName("Rate", "Data!$A$1"));
            writer.WriteSheet(new object?[][] { [10, 20], [5, null] }, headers: false);
            writer.AddSheet("Lists");
            writer.WriteSheet(new object?[][] { ["one"], ["two"] }, headers: false);
            writer.AddSheet("Arr");
            writer.WriteSheet(new object?[][] { [0] }, headers: false);
        }
        return source;
    }

    private static int CountBiffRecords(string path, string partName, uint soughtId)
    {
        byte[] data = ReadPart(path, partName);
        int count = 0;
        int position = 0;
        while (position < data.Length)
        {
            uint id = ReadBiffVlq(data, ref position);
            uint length = ReadBiffVlq(data, ref position);
            if (id == soughtId)
                count++;
            position += checked((int)length);
        }
        return count;
    }

    [Fact]
    public void XlsbUpdater_ReplaceSheetData_WithFormulasAndArray()
    {
        string source = CreateXlsbBaseWithRate();
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var updater = new XlsbUpdater(source))
            {
                var seeded = Assert.Single(updater.GetDefinedNames());
                Assert.Equal("Rate", seeded.Name);
                Assert.Equal("'Data'!$A$1", seeded.Formula);
                Assert.Null(seeded.Scope);

                updater.ReplaceSheetData("Data", new object?[][]
                {
                    [10, 20],
                    [new Formula("A1+B1", value: 30), new Formula("Rate*2", value: 20)],
                    [new Formula("SUM(A1:A2)", value: 35), new Formula("SUM(Lists!A1:A2)", value: 0)],
                });
                updater.ReplaceSheetData("Arr", new object?[][]
                {
                    [2],
                    [3],
                    [new ArrayFormula("A3:B4", "A1:A2*10", value: 20), 20],
                    [30, 30],
                });
                updater.Save(output);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var dataRows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(30L, dataRows[1][0]);
            Assert.Equal(20L, dataRows[1][1]);
            Assert.Equal(35L, dataRows[2][0]);
            Assert.Equal(0L, dataRows[2][1]);

            var arrRows = reader.GetRowsOfSheet("Arr").ToList();
            Assert.Equal(20L, arrRows[2][0]);
            Assert.Equal(20L, arrRows[2][1]);
            Assert.Equal(30L, arrRows[3][0]);
            Assert.Equal(30L, arrRows[3][1]);

            // The workbook asks Excel to recalculate (BrtCalcProp patched).
            byte[] workbook = ReadPart(output, "xl/workbook.bin");
            int calcOffset = FindBiffRecordDataOffset(workbook, 0x009D);
            Assert.Equal(0u, BitConverter.ToUInt32(workbook, calcOffset));
            Assert.Equal(1u, BitConverter.ToUInt32(workbook, calcOffset + 4));
            Assert.Equal((ushort)0x7B, BitConverter.ToUInt16(workbook, calcOffset + 24));
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Fact]
    public void XlsbUpdater_DefinedNameCrud_RoundTripsThroughSave()
    {
        string source = CreateXlsbBaseWithRate();
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var updater = new XlsbUpdater(source))
            {
                Assert.Throws<KeyNotFoundException>(() => updater.RemoveDefinedName("Rate", "Nope"));
                Assert.Throws<ArgumentException>(() => updater.RemoveDefinedName("A1"));

                updater.SetDefinedName(new DefinedName("Total", "SUM(Data!A1:A2)"));
                updater.SetDefinedName(new DefinedName("LocalRate", "Data!$B$1", scope: "Data", hidden: true, comment: "local rate"));
                updater.SetDefinedName(new DefinedName("Rate", "42"));

                var names = updater.GetDefinedNames();
                Assert.Equal(["Rate", "Total", "LocalRate"], names.Select(name => name.Name).ToArray());
                Assert.Equal("42", names[0].Formula);
                Assert.Null(names[0].Scope);
                Assert.Equal("SUM('Data'!A1:A2)", names[1].Formula);
                Assert.Equal("Data", names[2].Scope);
                Assert.Equal(0, names[2].LocalSheetId);
                Assert.Equal(true, names[2].Hidden);
                Assert.Equal("local rate", names[2].Comment);

                updater.RemoveDefinedName("Rate");
                updater.RemoveDefinedName("Missing");
                Assert.Equal(["Total", "LocalRate"], updater.GetDefinedNames().Select(name => name.Name).ToArray());

                updater.Save(output);
            }

            // Seeded slot (Rate), Total and LocalRate: three BrtName records,
            // the first a tombstone keeping name indexes stable.
            Assert.Equal(3, CountBiffRecords(output, "xl/workbook.bin", 0x27));

            using var reopened = new XlsbUpdater(output);
            var persisted = reopened.GetDefinedNames();
            Assert.Equal(["Total", "LocalRate"], persisted.Select(name => name.Name).ToArray());
            Assert.Equal("SUM('Data'!A1:A2)", persisted[0].Formula);
            Assert.Equal("Data", persisted[1].Scope);
            Assert.Equal(0, persisted[1].LocalSheetId);
            Assert.Equal("local rate", persisted[1].Comment);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Fact]
    public void XlsbUpdater_UpdateCells_PointEditsGuardsAndAtomicity()
    {
        string source = CreateXlsbBaseWithRate();
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            byte[] originalSheet = ReadPart(source, "xl/worksheets/sheet1.bin");
            byte[] originalWorkbook = ReadPart(source, "xl/workbook.bin");
            using (var updater = new XlsbUpdater(source))
            {
                var duplicate = Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?> { ["a1"] = 1, ["A1"] = 2 }));
                Assert.Contains("duplicate cell address A1", duplicate.Message);
                Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?> { ["A1:B2"] = 1 }));
                Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?>(), new Dictionary<string, int> { ["A1"] = -1 }));
                Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?>(), new Dictionary<string, int> { ["A1"] = 0xFFFFFF }));
                Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?> { ["B2"] = new Formula("Nope*2") }));
                updater.Save(output);
            }
            Assert.Equal(originalSheet, ReadPart(output, "xl/worksheets/sheet1.bin"));
            Assert.Equal(originalWorkbook, ReadPart(output, "xl/workbook.bin"));

            using (var updater = new XlsbUpdater(source))
            {
                updater.UpdateCells("Data", new Dictionary<string, object?>
                {
                    ["B2"] = new Formula("A1+B1", value: 30),
                    ["A2"] = 99,
                    ["D4"] = "text",
                    ["B1"] = null,
                }, new Dictionary<string, int> { ["A1"] = 2 });
                updater.UpdateCells("Arr", new Dictionary<string, object?>
                {
                    ["A3"] = new ArrayFormula("A3:B3", "A1:A2*10"),
                });
                updater.Save(output);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            // A1 kept its value; xf 2 is the date style, so it reads back as a date.
            Assert.True(rows[0][0].Equals(10L) || rows[0][0].Equals(new DateTime(1900, 1, 9)));
            Assert.True(rows[0][1] is null or DBNull);
            Assert.Equal(99L, rows[1][0]);
            Assert.Equal(30L, rows[1][1]);
            Assert.Equal("text", rows[3][3]);
            Assert.Equal(1, CountBiffRecords(output, "xl/worksheets/sheet3.bin", 0x1AA));

            // Editing into the array group just written is refused.
            using var guard = new XlsbUpdater(output);
            var groupEx = Assert.Throws<ArgumentException>(() => guard.UpdateCells("Arr",
                new Dictionary<string, object?> { ["B3"] = 5 }));
            Assert.Contains("editing members", groupEx.Message);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Fact]
    public void XlsxUpdater_UpdateCells_PointEditsGuardsAndAtomicity()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["hello", 20],
                    [5, null],
                }, new SheetOptions { Merges = ["A4:B4"] }, headers: false);
                writer.AddSheet("Arr");
                writer.WriteSheet(new object?[][]
                {
                    new object?[] { 2 },
                    new object?[] { 3 },
                    new object?[] { new ArrayFormula("A3:B3", "A1:A2*10"), 20 },
                }, headers: false);
            }

            byte[] originalSheet = ReadPart(source, "xl/worksheets/sheet1.xml");
            using (var updater = new XlsxUpdater(source))
            {
                // B4 is inside merge A4:B4 but not its top-left cell.
                var mergeEx = Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?> { ["B4"] = 5 }));
                Assert.Contains("top-left", mergeEx.Message);
                // Editing a member of the existing array formula is refused.
                var groupEx = Assert.Throws<ArgumentException>(() => updater.UpdateCells("Arr",
                    new Dictionary<string, object?> { ["B3"] = 5 }));
                Assert.Contains("editing members", groupEx.Message);
                // Plain Formula with an array ref is not a scalar edit.
                var scalarEx = Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?> { ["A1"] = new Formula("B1*2", arrayRef: "A1:A2") }));
                Assert.Contains("scalar", scalarEx.Message);
                Assert.Throws<ArgumentException>(() => updater.UpdateCells("Data",
                    new Dictionary<string, object?> { ["a1"] = 1, ["A1"] = 2 }));

                updater.Save(output);
            }
            Assert.Equal(originalSheet, ReadPart(output, "xl/worksheets/sheet1.xml"));

            using (var updater = new XlsxUpdater(source))
            {
                updater.UpdateCells("Data", new Dictionary<string, object?>
                {
                    ["B2"] = new Formula("A1+B1", value: 30),
                    ["A2"] = 99,
                    ["D4"] = "text",
                    ["B1"] = null,
                    ["A4"] = 7,
                }, new Dictionary<string, int> { ["A1"] = 2 });
                updater.Save(output);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.True(rows[0][1] is null or DBNull);
            Assert.Equal(99L, rows[1][0]);
            Assert.Equal(30L, rows[1][1]);
            Assert.Equal("text", rows[3][3]);
            Assert.Equal(7L, rows[3][0]);

            Assert.Equal("hello", rows[0][0]);

            // A1 was a style-only edit, so its shared string reference remains.
            string sst = System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/sharedStrings.xml"));
            var countMatch = System.Text.RegularExpressions.Regex.Match(sst, "count=\"(\\d+)\"");
            Assert.True(countMatch.Success);
            Assert.Equal("1", countMatch.Groups[1].Value);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Fact]
    public void XlsxUpdater_Setters_CreateReplaceRemoveAcrossFeatures()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output2 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [10, 20], [5, null] }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { ["one"], ["two"] }, headers: false);
            }

            using (var updater = new XlsxUpdater(source))
            {
                Assert.Throws<KeyNotFoundException>(() => updater.SetMergedCells("Nope", ["A1:B1"]));
                updater.SetMergedCells("Data", ["A3:B3"]);
                Assert.Throws<ArgumentException>(() => updater.SetMergedCells("Data", ["A3:B3", "B3:C3"]));
                Assert.Throws<ArgumentException>(() => updater.SetComments("Data",
                    new Dictionary<string, Comment?> { ["B3"] = new Comment("inside merge", "Jan") }));
                updater.SetDataValidations("Data", [new DataValidation("whole", "A1:A2", 1, 10)]);
                updater.SetHyperlinks("Data", new Dictionary<string, Hyperlink?>
                {
                    ["B1"] = new Hyperlink("https://example.com/report", tooltip: "tip"),
                    ["A2"] = new Hyperlink("#Lists!A1"),
                });
                updater.SetComments("Data", new Dictionary<string, Comment?>
                {
                    ["A1"] = new Comment("first", "Jan"),
                    ["B2"] = new Comment("second", "Bob", 200, 100),
                });
                updater.SetSheetProtection("Data", new SheetProtection(password: "secret"));
                updater.SetWorkbookProtection(new WorkbookProtection(lockStructure: true, password: "secret"));
                updater.SetDefinedName(new DefinedName("Rate", "Data!$A$1"));
                updater.SetDefinedNames([
                    new DefinedName("Alpha", "Data!$A$1"),
                    new DefinedName("LocalRate", "Data!$B$1", scope: "Data"),
                ]);
                updater.Save(output);
            }

            string sheetXml = System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/worksheets/sheet1.xml"));
            Assert.Contains("<mergeCell ref=\"A3:B3\"/>", sheetXml);
            Assert.Contains("<dataValidation", sheetXml);
            Assert.Contains("<sheetProtection", sheetXml);
            Assert.Contains("<legacyDrawing", sheetXml);
            Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(sheetXml, "<hyperlink[ >]").Count);
            string workbookXml = System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/workbook.xml"));
            Assert.Contains("<workbookProtection", workbookXml);
            Assert.Contains("name=\"Rate\"", workbookXml);
            Assert.Contains("name=\"Alpha\"", workbookXml);
            Assert.Contains("fullCalcOnLoad=\"1\"", workbookXml);
            string sheetRels = System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/worksheets/_rels/sheet1.xml.rels"));
            Assert.Contains("https://example.com/report", sheetRels);
            string vml = System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/drawings/commentsDrawing1.vml"));
            Assert.Contains("width:150pt", vml);

            using (var updater = new XlsxUpdater(output))
            {
                var comments = updater.GetComments("Data");
                Assert.Equal(2, comments.Count);
                Assert.Equal("first", comments["A1"].Text);
                Assert.Equal("Jan", comments["A1"].Author);
                Assert.Equal("second", comments["B2"].Text);
                Assert.Equal(3, updater.GetDefinedNames().Count);

                updater.SetComments("Data", new Dictionary<string, Comment?>
                {
                    ["B2"] = null,
                    ["A1"] = new Comment("changed", "Jan"),
                });
                updater.SetHyperlinks("Data", new Dictionary<string, Hyperlink?> { ["B1"] = null });
                updater.SetMergedCells("Data", []);
                updater.SetDataValidations("Data", []);
                updater.SetSheetProtection("Data", new SheetProtection(enabled: false));
                updater.SetWorkbookProtection(new WorkbookProtection(lockStructure: false));
                updater.RemoveDefinedName("Rate");
                updater.RemoveDefinedNames([("Alpha", null)]);
                updater.Save(output2);
            }

            using (var updater = new XlsxUpdater(output2))
            {
                var comments = updater.GetComments("Data");
                Assert.Single(comments);
                Assert.Equal("changed", comments["A1"].Text);
                var names = updater.GetDefinedNames();
                Assert.Single(names);
                Assert.Equal("LocalRate", names[0].Name);
                Assert.Equal("Data", names[0].Scope);
            }

            string sheetXml2 = System.Text.Encoding.UTF8.GetString(ReadPart(output2, "xl/worksheets/sheet1.xml"));
            Assert.DoesNotContain("<mergeCell", sheetXml2);
            Assert.DoesNotContain("<dataValidation", sheetXml2);
            Assert.DoesNotContain("<sheetProtection", sheetXml2);
            Assert.Single(System.Text.RegularExpressions.Regex.Matches(sheetXml2, "<hyperlink[ >]"));
            string workbookXml2 = System.Text.Encoding.UTF8.GetString(ReadPart(output2, "xl/workbook.xml"));
            Assert.DoesNotContain("<workbookProtection", workbookXml2);
            Assert.DoesNotContain("name=\"Rate\"", workbookXml2);
            string sheetRels2 = System.Text.Encoding.UTF8.GetString(ReadPart(output2, "xl/worksheets/_rels/sheet1.xml.rels"));
            Assert.DoesNotContain("example.com", sheetRels2);
            Assert.DoesNotContain("/hyperlink\"", sheetRels2);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
            DeleteIfExists(output2);
        }
    }

    [Fact]
    public void XlsbUpdater_Setters_CreateReplaceRemoveAcrossFeatures()
    {
        string source = CreateXlsbBaseWithRate();
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        string output2 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var updater = new XlsbUpdater(source))
            {
                Assert.Throws<KeyNotFoundException>(() => updater.SetMergedCells("Nope", ["A1:B1"]));
                updater.SetMergedCells("Data", ["A3:B3"]);
                Assert.Throws<ArgumentException>(() => updater.SetMergedCells("Data", ["A3:B3", "B3:C3"]));
                Assert.Throws<ArgumentException>(() => updater.SetComments("Data",
                    new Dictionary<string, Comment?> { ["B3"] = new Comment("inside merge", "Jan") }));
                updater.SetDataValidations("Data", [new DataValidation("whole", "A1:A2", 1, 10)]);
                updater.SetHyperlinks("Data", new Dictionary<string, Hyperlink?>
                {
                    ["B1"] = new Hyperlink("https://example.com/report", tooltip: "tip"),
                    ["A2"] = new Hyperlink("#Lists!A1"),
                });
                updater.SetComments("Data", new Dictionary<string, Comment?>
                {
                    ["A1"] = new Comment("first", "Jan"),
                    ["B2"] = new Comment("second", "Bob", 200, 100),
                });
                updater.SetSheetProtection("Data", new SheetProtection(password: "secret"));
                updater.SetWorkbookProtection(new WorkbookProtection(lockStructure: true, password: "secret"));
                updater.SetDefinedNames([
                    new DefinedName("Alpha", "Data!$A$1"),
                    new DefinedName("Beta", "Lists!$A$1", scope: "Lists"),
                ]);
                updater.Save(output);
            }

            Assert.Equal(1, CountBiffRecords(output, "xl/worksheets/sheet1.bin", 0xB1));
            Assert.Equal(1, CountBiffRecords(output, "xl/worksheets/sheet1.bin", 0xB0));
            Assert.Equal(1, CountBiffRecords(output, "xl/worksheets/sheet1.bin", 0x23D));
            Assert.Equal(1, CountBiffRecords(output, "xl/worksheets/sheet1.bin", 0x40));
            Assert.Equal(2, CountBiffRecords(output, "xl/worksheets/sheet1.bin", 0x1EE));
            Assert.Equal(1, CountBiffRecords(output, "xl/worksheets/sheet1.bin", 0x217));
            Assert.Equal(1, CountBiffRecords(output, "xl/worksheets/sheet1.bin", 0x227));
            Assert.Equal(1, CountBiffRecords(output, "xl/workbook.bin", 0x216));
            string vml = System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/drawings/commentsDrawing1.vml"));
            Assert.Contains("width:150pt", vml);
            _ = ReadPart(output, "xl/comments/comment1.bin");

            using (var updater = new XlsbUpdater(output))
            {
                var comments = updater.GetComments("Data");
                Assert.Equal(2, comments.Count);
                Assert.Equal("first", comments["A1"].Text);
                Assert.Equal("Jan", comments["A1"].Author);
                Assert.Equal("second", comments["B2"].Text);
                Assert.Equal(3, updater.GetDefinedNames().Count);

                updater.SetComments("Data", new Dictionary<string, Comment?>
                {
                    ["B2"] = null,
                    ["A1"] = new Comment("changed", "Jan"),
                });
                updater.SetHyperlinks("Data", new Dictionary<string, Hyperlink?> { ["B1"] = null });
                updater.SetMergedCells("Data", []);
                updater.SetDataValidations("Data", []);
                updater.SetSheetProtection("Data", new SheetProtection(enabled: false));
                updater.SetWorkbookProtection(new WorkbookProtection(lockStructure: false));
                updater.RemoveDefinedNames([("Alpha", null)]);
                updater.Save(output2);
            }

            Assert.Equal(0, CountBiffRecords(output2, "xl/worksheets/sheet1.bin", 0xB0));
            Assert.Equal(0, CountBiffRecords(output2, "xl/worksheets/sheet1.bin", 0xB1));
            Assert.Equal(0, CountBiffRecords(output2, "xl/worksheets/sheet1.bin", 0x40));
            Assert.Equal(1, CountBiffRecords(output2, "xl/worksheets/sheet1.bin", 0x1EE));
            Assert.Equal(0, CountBiffRecords(output2, "xl/worksheets/sheet1.bin", 0x217));
            Assert.Equal(0, CountBiffRecords(output2, "xl/workbook.bin", 0x216));

            using (var updater = new XlsbUpdater(output2))
            {
                var comments = updater.GetComments("Data");
                Assert.Single(comments);
                Assert.Equal("changed", comments["A1"].Text);
                var names = updater.GetDefinedNames();
                Assert.Equal(2, names.Count);
                Assert.DoesNotContain(names, name => name.Name == "Alpha");
                Assert.Contains(names, name => name.Name == "Beta" && name.Scope == "Lists");
            }
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
            DeleteIfExists(output2);
        }
    }

    [Fact]
    public void XlsxUpdater_ThreadedComments_CreateReplaceRemove()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output2 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output3 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [10, 20], [5, null] }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { ["one"], ["two"] }, headers: false);
            }

            var thread = new ThreadedComment(
                "hello thread", "Jan", created: new DateTime(2024, 1, 2, 3, 4, 5), resolved: true);
            thread.Reply("reply text", "Bob", created: new DateTime(2024, 1, 3, 4, 5, 6));
            using (var updater = new XlsxUpdater(source))
            {
                updater.SetThreadedComments("Data", new Dictionary<string, ThreadedComment?>
                {
                    ["A1"] = thread,
                    ["B2"] = new ThreadedComment("second thread", "Bob"),
                });
                var guard = Assert.Throws<ArgumentException>(() => updater.SetComments("Data",
                    new Dictionary<string, Comment?> { ["A1"] = new Comment("classic", "Jan") }));
                Assert.Contains("cannot replace a threaded comment", guard.Message);
                updater.Save(output);
            }

            using (var updater = new XlsxUpdater(output))
            {
                var threads = updater.GetThreadedComments("Data");
                Assert.Equal(2, threads.Count);
                ThreadedComment first = threads["A1"];
                Assert.Equal("hello thread", first.Text);
                Assert.Equal("Jan", first.Author);
                Assert.True(first.Resolved);
                Assert.False(string.IsNullOrWhiteSpace(first.Id));
                Assert.Single(first.Replies);
                Assert.Equal("reply text", first.Replies[0].Text);
                Assert.Equal("Bob", first.Replies[0].Author);
                Assert.Equal(first.Id, first.Replies[0].ParentId);
                Assert.Equal("second thread", threads["B2"].Text);
                Assert.Empty(updater.GetComments("Data"));

                updater.SetThreadedComments("Data", new Dictionary<string, ThreadedComment?>
                {
                    ["B2"] = null,
                    ["A1"] = new ThreadedComment("changed thread", "Jan"),
                });
                updater.Save(output2);
            }

            string persons = System.Text.Encoding.UTF8.GetString(ReadPart(output2, "xl/persons/person.xml"));
            Assert.Contains("Jan", persons);
            Assert.DoesNotContain("Bob", persons);

            using (var updater = new XlsxUpdater(output2))
            {
                var threads = updater.GetThreadedComments("Data");
                Assert.Single(threads);
                Assert.Equal("changed thread", threads["A1"].Text);
                Assert.Empty(updater.GetComments("Data"));

                updater.SetThreadedComments("Data",
                    new Dictionary<string, ThreadedComment?> { ["A1"] = null });
                updater.Save(output3);
            }

            using var archive = ZipFile.OpenRead(output3);
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains("threadedComments"));
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains("persons/"));
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains("comments/"));
            using (var updater = new XlsxUpdater(output3))
            {
                Assert.Empty(updater.GetThreadedComments("Data"));
                Assert.Empty(updater.GetComments("Data"));
            }
            string sheetXml = System.Text.Encoding.UTF8.GetString(ReadPart(output3, "xl/worksheets/sheet1.xml"));
            Assert.DoesNotContain("<legacyDrawing", sheetXml);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
            DeleteIfExists(output2);
            DeleteIfExists(output3);
        }
    }

    [Fact]
    public void XlsbUpdater_ThreadedComments_CreateReplaceRemove()
    {
        string source = CreateXlsbBaseWithRate();
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        string output2 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        string output3 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            var thread = new ThreadedComment(
                "hello thread", "Jan", created: new DateTime(2024, 1, 2, 3, 4, 5), resolved: true);
            thread.Reply("reply text", "Bob", created: new DateTime(2024, 1, 3, 4, 5, 6));
            using (var updater = new XlsbUpdater(source))
            {
                updater.SetThreadedComments("Data", new Dictionary<string, ThreadedComment?>
                {
                    ["A1"] = thread,
                    ["B2"] = new ThreadedComment("second thread", "Bob"),
                });
                var guard = Assert.Throws<ArgumentException>(() => updater.SetComments("Data",
                    new Dictionary<string, Comment?> { ["A1"] = new Comment("classic", "Jan") }));
                Assert.Contains("cannot replace a threaded comment", guard.Message);
                updater.Save(output);
            }

            _ = ReadPart(output, "xl/threadedComments/threadedComment1.xml");
            _ = ReadPart(output, "xl/persons/person.xml");
            _ = ReadPart(output, "xl/comments/comment1.bin");

            using (var updater = new XlsbUpdater(output))
            {
                var threads = updater.GetThreadedComments("Data");
                Assert.Equal(2, threads.Count);
                ThreadedComment first = threads["A1"];
                Assert.Equal("hello thread", first.Text);
                Assert.Equal("Jan", first.Author);
                Assert.True(first.Resolved);
                Assert.Equal(new DateTime(2024, 1, 2, 3, 4, 5), first.Created);
                Assert.Single(first.Replies);
                Assert.Equal("reply text", first.Replies[0].Text);
                Assert.Equal(first.Id, first.Replies[0].ParentId);
                Assert.Empty(updater.GetComments("Data"));

                updater.SetThreadedComments("Data", new Dictionary<string, ThreadedComment?>
                {
                    ["B2"] = null,
                    ["A1"] = new ThreadedComment("changed thread", "Jan"),
                });
                updater.Save(output2);
            }

            string persons = System.Text.Encoding.UTF8.GetString(ReadPart(output2, "xl/persons/person.xml"));
            Assert.Contains("Jan", persons);
            Assert.DoesNotContain("Bob", persons);

            using (var updater = new XlsbUpdater(output2))
            {
                var threads = updater.GetThreadedComments("Data");
                Assert.Single(threads);
                Assert.Equal("changed thread", threads["A1"].Text);

                updater.SetThreadedComments("Data",
                    new Dictionary<string, ThreadedComment?> { ["A1"] = null });
                updater.Save(output3);
            }

            using var archive = ZipFile.OpenRead(output3);
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains("threadedComments"));
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains("persons/"));
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains("comments/"));
            Assert.Equal(0, CountBiffRecords(output3, "xl/worksheets/sheet1.bin", 0x227));
            using (var updater = new XlsbUpdater(output3))
            {
                Assert.Empty(updater.GetThreadedComments("Data"));
                Assert.Empty(updater.GetComments("Data"));
            }
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
            DeleteIfExists(output2);
            DeleteIfExists(output3);
        }
    }

    [Fact]
    public void XlsxUpdater_SheetManagement_AddRenameReorderRemove()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output2 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(source))
            {
                writer.SetDefinedName(new DefinedName("Rate", "Data!$A$1"));
                writer.SetDefinedName(new DefinedName("LocalRate", "Data!$B$1", scope: "Data"));
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["x", new Formula("Lists!A1", value: "one"), new Hyperlink("#Lists!A1")],
                }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { ["one"] }, headers: false);
                writer.AddSheet("Extra");
                writer.WriteSheet(new object?[][] { ["z"] }, headers: false);
            }

            string addedPath;
            using (var updater = new XlsxUpdater(source))
            {
                Assert.Throws<ArgumentException>(() => updater.AddSheet("Data"));
                Assert.Throws<ArgumentException>(() => updater.AddSheet("Bad/Name"));
                Assert.Throws<ArgumentException>(() => updater.AddSheet("Lists", state: "ghost"));
                Assert.Throws<ArgumentOutOfRangeException>(() => updater.SetActiveSheet(3));
                Assert.Throws<KeyNotFoundException>(() => updater.SetSheetState("Nope", "hidden"));

                addedPath = updater.AddSheet("NewSheet", index: 1, state: "hidden");
                Assert.Equal("xl/worksheets/sheet4.xml", addedPath);
                Assert.Equal(["Data", "NewSheet", "Lists", "Extra"], updater.GetSheetNames());
                Assert.Equal("hidden", updater.GetSheetStates()["NewSheet"]);

                updater.SetSheetState("Lists", "veryHidden");
                updater.SetActiveSheet(3);
                Assert.Equal(3, updater.GetActiveSheet());

                updater.RenameSheet("Lists", "Refs");
                Assert.Throws<ArgumentException>(() => updater.RenameSheet("Refs", "Data"));
                Assert.Throws<KeyNotFoundException>(() => updater.RenameSheet("Nope", "X"));

                updater.ReorderSheets(["Extra", "Data", "NewSheet", "Refs"]);
                Assert.Throws<ArgumentException>(() => updater.ReorderSheets(["Extra", "Data"]));
                Assert.Equal(0, updater.GetActiveSheet());
                updater.Save(output);
            }

            string allSheetsText = string.Concat(
                System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/worksheets/sheet1.xml")),
                System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/worksheets/sheet2.xml")),
                System.Text.Encoding.UTF8.GetString(ReadPart(output, "xl/worksheets/sheet3.xml")));
            Assert.Contains("<f>Refs!A1</f>", allSheetsText);
            Assert.DoesNotContain("Lists!", allSheetsText);
            Assert.Contains("location=\"Refs!A1\"", allSheetsText);
            string addedXml = System.Text.Encoding.UTF8.GetString(ReadPart(output, addedPath));
            Assert.Contains("<sheetData/>", addedXml);

            using (var updater = new XlsxUpdater(output))
            {
                Assert.Equal(["Extra", "Data", "NewSheet", "Refs"], updater.GetSheetNames());
                var states = updater.GetSheetStates();
                Assert.Equal("hidden", states["NewSheet"]);
                Assert.Equal("veryHidden", states["Refs"]);
                Assert.Equal("visible", states["Data"]);
                var names = updater.GetDefinedNames();
                Assert.Contains(names, name => name.Name == "Rate" && name.Scope is null);
                Assert.Contains(names, name => name.Name == "LocalRate" && name.Scope == "Data");

                updater.RemoveSheet("NewSheet");
                updater.RemoveSheet("Extra");
                Assert.Equal(["Data", "Refs"], updater.GetSheetNames());
                var namesAfter = updater.GetDefinedNames();
                Assert.Contains(namesAfter, name => name.Name == "LocalRate" && name.Scope == "Data");
                updater.RemoveSheet("Refs");
                Assert.Single(updater.GetSheetNames());
                var lastSheet = Assert.Throws<ArgumentException>(() => updater.RemoveSheet("Data"));
                Assert.Contains("at least one sheet", lastSheet.Message);
                updater.Save(output2);
            }

            using (var archive = ZipFile.OpenRead(output2))
            {
                var worksheetParts = archive.Entries
                    .Where(entry => entry.FullName.StartsWith("xl/worksheets/", StringComparison.Ordinal)
                        && entry.FullName.EndsWith(".xml", StringComparison.Ordinal)
                        && !entry.FullName.Contains("/_rels/"))
                    .ToList();
                Assert.Single(worksheetParts);
            }
            string workbookXml = System.Text.Encoding.UTF8.GetString(ReadPart(output2, "xl/workbook.xml"));
            Assert.Single(System.Text.RegularExpressions.Regex.Matches(workbookXml, "<sheet[ >]"));
            Assert.Contains("name=\"LocalRate\" localSheetId=\"0\"", workbookXml);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output2);
            Assert.Equal("x", reader.GetRowsOfSheet("Data").First()[0]);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
            DeleteIfExists(output2);
        }
    }

    [Fact]
    public void XlsbUpdater_SheetManagement_AddRenameReorderRemove()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        string output2 = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(source))
            {
                writer.SetDefinedName(new DefinedName("Rate", "Data!$A$1"));
                writer.SetDefinedName(new DefinedName("LocalRate", "Data!$B$1", scope: "Data"));
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["x", new Formula("Lists!A1", value: "one"), new Hyperlink("#Lists!A1")],
                }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { ["one"] }, headers: false);
                writer.AddSheet("Extra");
                writer.WriteSheet(new object?[][] { ["z"] }, headers: false);
            }

            string addedPath;
            using (var updater = new XlsbUpdater(source))
            {
                Assert.Throws<ArgumentException>(() => updater.AddSheet("Data"));
                Assert.Throws<ArgumentException>(() => updater.AddSheet("Bad/Name"));
                Assert.Throws<ArgumentOutOfRangeException>(() => updater.SetActiveSheet(3));

                addedPath = updater.AddSheet("NewSheet", index: 1, state: "hidden");
                Assert.Equal("xl/worksheets/sheet4.bin", addedPath);
                Assert.Equal(["Data", "NewSheet", "Lists", "Extra"], updater.GetSheetNames());
                Assert.Equal("hidden", updater.GetSheetStates()["NewSheet"]);

                updater.SetSheetState("Lists", "veryHidden");
                updater.SetActiveSheet(3);
                Assert.Equal(3, updater.GetActiveSheet());

                updater.RenameSheet("Lists", "Refs");
                Assert.Throws<ArgumentException>(() => updater.RenameSheet("Refs", "Data"));

                updater.ReorderSheets(["Extra", "Data", "NewSheet", "Refs"]);
                Assert.Throws<ArgumentException>(() => updater.ReorderSheets(["Extra", "Data"]));
                Assert.Equal(0, updater.GetActiveSheet());
                updater.Save(output);
            }

            foreach (uint recordId in new uint[] { 0x81, 0x93, 0x94, 0x85, 0x89, 0x98, 0x8A, 0x86, 0x1E5, 0x91, 0x92, 0x1DD, 0x1DC, 0x82 })
                Assert.Equal(1, CountBiffRecords(output, addedPath, recordId));

            byte[] dataSheet = ReadPart(output, "xl/worksheets/sheet1.bin");
            Assert.Contains("Refs!A1", ReadHlinkLocations(dataSheet));
            Assert.DoesNotContain("Lists!A1", ReadHlinkLocations(dataSheet));

            using (var updater = new XlsbUpdater(output))
            {
                Assert.Equal(["Extra", "Data", "NewSheet", "Refs"], updater.GetSheetNames());
                var states = updater.GetSheetStates();
                Assert.Equal("hidden", states["NewSheet"]);
                Assert.Equal("veryHidden", states["Refs"]);
                var names = updater.GetDefinedNames();
                Assert.Contains(names, name => name.Name == "Rate" && name.Scope is null);
                Assert.Contains(names, name => name.Name == "LocalRate" && name.Scope == "Data");
                // Round-trip through the seeded formula context still resolves the renamed sheet index.
                Assert.Contains(
                    updater.GetDefinedNames(),
                    name => name.Formula.Contains("Data", StringComparison.Ordinal));

                updater.RemoveSheet("NewSheet");
                updater.RemoveSheet("Extra");
                Assert.Equal(["Data", "Refs"], updater.GetSheetNames());
                var namesAfter = updater.GetDefinedNames();
                Assert.Contains(namesAfter, name => name.Name == "LocalRate" && name.Scope == "Data");
                updater.RemoveSheet("Refs");
                Assert.Single(updater.GetSheetNames());
                var lastSheet = Assert.Throws<ArgumentException>(() => updater.RemoveSheet("Data"));
                Assert.Contains("at least one sheet", lastSheet.Message);
                updater.Save(output2);
            }

            using (var archive = ZipFile.OpenRead(output2))
            {
                var worksheetParts = archive.Entries
                    .Where(entry => System.Text.RegularExpressions.Regex.IsMatch(
                        entry.FullName, @"^xl/worksheets/sheet\d+\.bin$"))
                    .ToList();
                Assert.Single(worksheetParts);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output2);
            Assert.Equal("x", reader.GetRowsOfSheet("Data").First()[0]);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
            DeleteIfExists(output2);
        }
    }

    private static List<string> ReadHlinkLocations(byte[] sheetBin)
    {
        var locations = new List<string>();
        int position = 0;
        while (position < sheetBin.Length)
        {
            uint id = ReadBiffVlq(sheetBin, ref position);
            uint length = ReadBiffVlq(sheetBin, ref position);
            if (id == 0x1EE && length >= 20)
            {
                int cursor = position + 16;
                string relationship = ReadWideForTest(sheetBin, ref cursor);
                string location = ReadWideForTest(sheetBin, ref cursor);
                _ = relationship;
                locations.Add(location);
            }
            position += (int)length;
        }
        return locations;
    }

    private static string ReadWideForTest(byte[] data, ref int cursor)
    {
        uint count = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(cursor, 4));
        cursor += 4;
        if (count == 0xFFFFFFFF)
            return string.Empty;
        string value = System.Text.Encoding.Unicode.GetString(data, cursor, (int)count * 2);
        cursor += (int)count * 2;
        return value;
    }

    [Fact]
    public void XlsbUpdater_FormulaFailures_AreAtomicAndUpdaterStaysUsable()
    {
        string source = CreateXlsbBaseWithRate();
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            byte[] originalSheet = ReadPart(source, "xl/worksheets/sheet1.bin");
            byte[] originalWorkbook = ReadPart(source, "xl/workbook.bin");
            using (var updater = new XlsbUpdater(source))
            {
                Assert.Throws<ArgumentException>(() => updater.ReplaceSheetData("Data",
                    new object?[][] { [new Formula("Nope*2")] }));
                Assert.Throws<UnsupportedFeatureException>(() => updater.ReplaceSheetData("Data",
                    new object?[][] { [new Formula("NoSuchFunc(1)")] }));
                Assert.Throws<ArgumentException>(() => updater.ReplaceSheetData("Data",
                    new object?[][] { [1, new ArrayFormula("A2:B2", "A1*2")] }));
                Assert.Throws<UnsupportedFeatureException>(() => updater.ReplaceSheetData("Data",
                    new object?[][] { [new DataTableFormula("A1:B2")] }));

                updater.Save(output);
            }
            Assert.Equal(originalSheet, ReadPart(output, "xl/worksheets/sheet1.bin"));
            Assert.Equal(originalWorkbook, ReadPart(output, "xl/workbook.bin"));
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    [Fact]
    public void XlsbUpdater_StreamedReplace_WithLateFormula()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [0] }, headers: false);
            }

            var table = new DataTable();
            table.Columns.Add("Value", typeof(object));
            for (int i = 0; i < 16400; i++)
                table.Rows.Add(i == 16399 ? new Formula("A16400*2", value: 32798) : i);

            using (var updater = new XlsbUpdater(source))
            {
                updater.ReplaceSheetData("Data", table);
                updater.Save(output);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(16400, rows.Count);
            Assert.Equal(32798L, rows[16399][0]);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(output);
        }
    }

    private static string CreateXlsmBase(byte[]? vbaProjectBytes)
    {
        string xlsxPath = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string xlsmPath = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsm");
        try
        {
            using (var writer = new XlsxWriter(xlsxPath))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [10, 20], [3, 4] }, headers: false);
            }

            using (var archive = ZipFile.Open(xlsxPath, ZipArchiveMode.Update))
            {
                // [Content_Types].xml: macro-enabled main type (+ vbaProject default).
                var typesEntry = archive.GetEntry("[Content_Types].xml")!;
                string typesXml;
                using (var reader = new StreamReader(typesEntry.Open()))
                    typesXml = reader.ReadToEnd();
                typesXml = typesXml.Replace(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                    "application/vnd.ms-excel.sheet.macroEnabled.main+xml", StringComparison.Ordinal);
                if (vbaProjectBytes is not null)
                {
                    typesXml = typesXml.Replace(
                        "</Types>",
                        "<Default Extension=\"bin\" ContentType=\"application/vnd.ms-excel.vbaProject\"/></Types>",
                        StringComparison.Ordinal);
                }
                typesEntry.Delete();
                using (var stream = archive.CreateEntry("[Content_Types].xml").Open())
                using (var writer = new StreamWriter(stream))
                    writer.Write(typesXml);

                if (vbaProjectBytes is not null)
                {
                    // Workbook relationships: append the vbaProject relationship.
                    var relsEntry = archive.GetEntry("xl/_rels/workbook.xml.rels")!;
                    string relsXml;
                    using (var reader = new StreamReader(relsEntry.Open()))
                        relsXml = reader.ReadToEnd();
                    int nextRid = 1;
                    var ridMatches = System.Text.RegularExpressions.Regex.Matches(relsXml, "Id=\"rId(\\d+)\"");
                    foreach (System.Text.RegularExpressions.Match match in ridMatches)
                        nextRid = Math.Max(nextRid, int.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) + 1);
                    relsXml = relsXml.Replace(
                        "</Relationships>",
                        $"<Relationship Id=\"rId{nextRid}\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>",
                        StringComparison.Ordinal);
                    relsEntry.Delete();
                    using (var stream = archive.CreateEntry("xl/_rels/workbook.xml.rels").Open())
                    using (var writer = new StreamWriter(stream))
                        writer.Write(relsXml);

                    using var vbaStream = archive.CreateEntry("xl/vbaProject.bin").Open();
                    vbaStream.Write(vbaProjectBytes, 0, vbaProjectBytes.Length);
                }
            }

            File.Move(xlsxPath, xlsmPath, overwrite: true);
            return xlsmPath;
        }
        catch
        {
            DeleteIfExists(xlsxPath);
            DeleteIfExists(xlsmPath);
            throw;
        }
    }

    [Fact]
    public void XlsxUpdater_Xlsm_PreservesVbaProjectByteForByte()
    {
        byte[] vbaBytes = System.Text.Encoding.UTF8.GetBytes("FAKE-VBA-PROJECT-BYTES").Concat(new byte[] { 0, 1, 2, 3 }).ToArray();
        string source = CreateXlsmBase(vbaBytes);
        string xlsxOutput = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string xlsmOutput = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsm");
        try
        {
            // The reader opens .xlsm workbooks like .xlsx ones.
            using (var reader = new XlsxOrXlsbReadOrEdit())
            {
                reader.Open(source);
                var before = reader.GetRowsOfSheet("Data").ToList();
                Assert.Equal(10L, before[0][0]);
                Assert.Equal(4L, before[1][1]);
            }

            using (var updater = new XlsxUpdater(source))
            {
                updater.ReplaceSheetData("Data", new object?[][] { [10, 20], [30, 40] });
                // A VBA-bearing package must not be saved as .xlsx.
                Assert.Throws<NotSupportedException>(() => updater.Save(xlsxOutput));
                updater.Save(xlsmOutput);
            }

            Assert.Equal(vbaBytes, ReadPart(xlsmOutput, "xl/vbaProject.bin"));
            string types = System.Text.Encoding.UTF8.GetString(ReadPart(xlsmOutput, "[Content_Types].xml"));
            Assert.Contains("application/vnd.ms-excel.sheet.macroEnabled.main+xml", types);
            Assert.Contains("application/vnd.ms-excel.vbaProject", types);
            string rels = System.Text.Encoding.UTF8.GetString(ReadPart(xlsmOutput, "xl/_rels/workbook.xml.rels"));
            Assert.Contains("relationships/vbaProject", rels);
            Assert.Contains("Target=\"vbaProject.bin\"", rels);

            using var updatedReader = new XlsxOrXlsbReadOrEdit();
            updatedReader.Open(xlsmOutput);
            var rows = updatedReader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(30L, rows[1][0]);
            Assert.Equal(40L, rows[1][1]);
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(xlsxOutput);
            DeleteIfExists(xlsmOutput);
        }
    }

    [Fact]
    public void XlsxUpdater_XlsmWithoutVbaPart_SavesAsXlsmAndXlsx()
    {
        string source = CreateXlsmBase(null);
        string xlsmOutput = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsm");
        string xlsxOutput = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var updater = new XlsxUpdater(source))
            {
                Assert.Equal(["Data"], updater.GetSheetNames());
                updater.ReplaceSheetData("Data", new object?[][] { [1, 2] });
                updater.Save(xlsmOutput);
                updater.Save(xlsxOutput);
            }
            Assert.Contains("macroEnabled",
                System.Text.Encoding.UTF8.GetString(ReadPart(xlsmOutput, "[Content_Types].xml")));
        }
        finally
        {
            DeleteIfExists(source);
            DeleteIfExists(xlsmOutput);
            DeleteIfExists(xlsxOutput);
        }
    }

    private static byte[] ReadPart(string path, string partName)
    {
        using var archive = ZipFile.OpenRead(path);
        var entry = archive.GetEntry(partName);
        Assert.NotNull(entry);
        using var stream = entry!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    private static void WritePart(string path, string partName, byte[] data)
    {
        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        archive.GetEntry(partName)!.Delete();
        var entry = archive.CreateEntry(partName);
        using var output = entry.Open();
        output.Write(data, 0, data.Length);
    }

    private static void AssertStreamedRows(string path, int expectedDataRows)
    {
        using var result = new XlsxOrXlsbReadOrEdit();
        result.Open(path);
        result.ActualSheetName = "Data";
        Assert.True(result.Read());
        Assert.Equal("Value", result.GetValue(0));
        Assert.True(result.Read());
        Assert.Equal("discarded before failure", result.GetValue(0));

        int rows = 1;
        while (result.Read())
            rows++;
        Assert.Equal(expectedDataRows, rows);
    }

    private static void SetWorkbook1904DateSystem(string path, string extension)
    {
        string partName = extension == ".xlsx" ? "xl/workbook.xml" : "xl/workbook.bin";
        byte[] part = ReadPart(path, partName);
        if (extension == ".xlsx")
        {
            string xml = System.Text.Encoding.UTF8.GetString(part);
            part = System.Text.Encoding.UTF8.GetBytes(xml.Replace("<workbookPr ", "<workbookPr date1904=\"1\" ", StringComparison.Ordinal));
        }
        else
        {
            int recordDataOffset = FindBiffRecordDataOffset(part, 0x0099);
            part[recordDataOffset] |= 1;
        }

        using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
        archive.GetEntry(partName)!.Delete();
        var entry = archive.CreateEntry(partName);
        using var stream = entry.Open();
        stream.Write(part, 0, part.Length);
    }

    private static double ReadFirstDateSerial(string path, string extension)
    {
        byte[] part = ReadPart(path, extension == ".xlsx" ? "xl/worksheets/sheet1.xml" : "xl/worksheets/sheet1.bin");
        if (extension == ".xlsx")
        {
            string xml = System.Text.Encoding.UTF8.GetString(part);
            var match = System.Text.RegularExpressions.Regex.Match(xml, "<c r=\"A1\"[^>]*><v>([^<]+)</v>");
            Assert.True(match.Success, "Updated XLSX date cell was not found.");
            return double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        }

        int recordDataOffset = FindBiffRecordDataOffset(part, 0x0005);
        return BinaryPrimitives.ReadDoubleLittleEndian(part.AsSpan(recordDataOffset + 8));
    }

    private static int FindBiffRecordDataOffset(ReadOnlySpan<byte> data, uint soughtId)
    {
        int position = 0;
        while (position < data.Length)
        {
            uint id = ReadBiffVlq(data, ref position);
            uint length = ReadBiffVlq(data, ref position);
            Assert.InRange(length, 0u, (uint)(data.Length - position));
            if (id == soughtId)
                return position;
            position += checked((int)length);
        }
        throw new InvalidDataException($"BIFF record 0x{soughtId:X} was not found.");
    }

    private static uint ReadBiffVlq(ReadOnlySpan<byte> data, ref int position)
    {
        uint value = 0;
        for (int shift = 0; shift < 35; shift += 7)
        {
            Assert.True(position < data.Length, "Unexpected end of BIFF record.");
            byte current = data[position++];
            value |= (uint)(current & 0x7F) << shift;
            if ((current & 0x80) == 0)
                return value;
        }
        throw new InvalidDataException("Invalid BIFF variable-length integer.");
    }

    private static void DeleteIfExists(string path)
    {
        if (File.Exists(path))
            File.Delete(path);
    }

    private static IDataReader ThrowAfterReads(IDataReader inner, int readsBeforeThrow)
    {
        IDataReader proxy = DispatchProxy.Create<IDataReader, ThrowingDataReaderProxy>();
        ((ThrowingDataReaderProxy)proxy).Initialize(inner, readsBeforeThrow);
        return proxy;
    }

    public class ThrowingDataReaderProxy : DispatchProxy
    {
        private IDataReader _inner = null!;
        private int _readsBeforeThrow;
        private int _successfulReads;
        private bool _didThrow;

        internal void Initialize(IDataReader inner, int readsBeforeThrow)
        {
            _inner = inner;
            _readsBeforeThrow = readsBeforeThrow;
        }

        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args)
        {
            if (targetMethod is null)
                throw new InvalidOperationException("The data reader proxy received no method.");
            if (targetMethod.Name == nameof(IDataReader.Read) && !_didThrow && _successfulReads >= _readsBeforeThrow)
            {
                _didThrow = true;
                throw new InvalidOperationException("Synthetic reader failure.");
            }

            object? result = targetMethod.Invoke(_inner, args);
            if (targetMethod.Name == nameof(IDataReader.Read) && result is true)
                _successfulReads++;
            return result;
        }
    }
}
