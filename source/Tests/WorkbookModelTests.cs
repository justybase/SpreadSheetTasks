using SpreadSheetTasks;
using System.Net;
using System.Net.Sockets;

namespace Tests;

[Collection("Sequential")]
public class WorkbookModelTests
{
    private static string CreateWorkbook(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        using (var writer = ExcelWriter.CreateWriter(path))
        {
            writer.AddSheet("Data");
            writer.WriteSheet(new object?[][]
            {
                ["Region", "Sales", "When"],
                ["North", 120, new DateTime(2024, 1, 2)],
                ["South", 90, new DateTime(2024, 2, 3)],
            }, headers: false);
            writer.AddSheet("Lists");
            writer.WriteSheet(new object?[][] { ["one"], ["two"] }, headers: false);
        }
        return path;
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_LoadEditSave_RoundTrips(string extension)
    {
        string path = CreateWorkbook(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(path))
            {
                Assert.Equal(["Data", "Lists"], workbook.Sheets.Select(sheet => sheet.Name).ToArray());
                Worksheet data = workbook["Data"];
                Assert.Equal("Region", data["A1"]);
                Assert.Equal(120L, data["B2"]);
                Assert.Equal(new DateTime(2024, 1, 2), data["C2"]);
                Assert.Null(data["D9"]);
                Assert.Equal(3, data.MaxRow);
                Assert.Equal(3, data.MaxColumn);
                Assert.Equal("North", data.GetValues()[1][0]);

                data["B2"] = 999;
                data["D2"] = "new";
                data["A3"] = null;
                data["C4"] = new Formula("B2*2", value: 1998);
                workbook.Save(output);

                // After save-to-path the model is rebound to the new file:
                // a further edit + save must keep the earlier edits.
                data["B2"] = 555;
                workbook.Save();
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(555L, rows[1][1]);
            Assert.Equal("new", rows[1][3]);
            Assert.True(rows[2][0] is null or DBNull);
            Assert.Equal(1998L, rows[3][2]);
            var lists = reader.GetRowsOfSheet("Lists").ToList();
            Assert.Equal("two", lists[1][0]);

            // The source file is untouched by save-to-path.
            using var sourceReader = new XlsxOrXlsbReadOrEdit();
            sourceReader.Open(path);
            Assert.Equal(120L, sourceReader.GetRowsOfSheet("Data").ElementAt(1)[1]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx", ".xlsb")]
    [InlineData(".xlsb", ".xlsx")]
    public void Workbook_SaveCrossFormat_RebindsAndEdits(string sourceExtension, string destinationExtension)
    {
        string path = CreateWorkbook(sourceExtension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(destinationExtension);
        try
        {
            using (var workbook = Workbook.Load(path))
            {
                workbook["Data"]["B2"] = 321;
                workbook.Save(output);
                workbook["Data"]["B2"] = 654;
                workbook.Save();
            }

            using var reloaded = Workbook.Load(output);
            Assert.Equal(["Data", "Lists"], reloaded.Sheets.Select(sheet => sheet.Name).ToArray());
            Assert.Equal(654L, reloaded["Data"]["B2"]);
            Assert.Equal("North", reloaded["Data"]["A2"]);

            using var source = Workbook.Load(path);
            Assert.Equal(120L, source["Data"]["B2"]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void WriteOnlyWorkbook_AppendAndSave_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = WriteOnlyWorkbook.Create(path))
            {
                WriteOnlyWorksheet data = workbook.AddSheet("Data");
                Assert.Equal(1, data.Append(["Region", "Sales"]));
                Assert.Equal(2, data.Append(["North", 120]));
                Assert.Equal(3, data.Append([new StyledCell("South", new CellStyle { Bold = true }), 90]));
                workbook.AddSheet("Lists").Append(["one"]);
                Assert.Throws<ArgumentException>(() => workbook.AddSheet("Data"));
                workbook.Save();
            }

            using var loaded = Workbook.Load(path);
            Assert.Equal(["Data", "Lists"], loaded.Sheets.Select(sheet => sheet.Name).ToArray());
            Assert.Equal("South", loaded["Data"]["A3"]);
            Assert.Equal(90L, loaded["Data"]["B3"]);
            Assert.Equal("one", loaded["Lists"]["A1"]);

            // Dispose without save writes nothing.
            string discarded = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
            using (var workbook = WriteOnlyWorkbook.Create(discarded))
            {
                workbook.AddSheet("Data").Append(["x"]);
            }
            Assert.False(File.Exists(discarded));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Workbook_Create_AppendRow_AddsAfterLastRow()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var workbook = Workbook.Create())
            {
                Worksheet data = workbook.AddSheet("Data");
                Assert.Equal(1, data.AppendRow(["a", 1]));
                Assert.Equal(2, data.AppendRow(["b", null, "c"]));
                workbook.Save(path);
            }
            using var loaded = Workbook.Load(path);
            Assert.Equal("b", loaded["Data"]["A2"]);
            Assert.Null(loaded["Data"]["B2"]);
            Assert.Equal("c", loaded["Data"]["C2"]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_Load_ParsesPivotDefinitions(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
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
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                }, headers: false);
            }

            using var workbook = Workbook.Load(path);
            PivotInfo pivot = Assert.Single(workbook["Data"].Pivots);
            Assert.Equal("ByRegion", pivot.Name);
            Assert.Equal("SalesTable", pivot.SourceTableName);
            Assert.Contains("A6", pivot.LocationRef);
            Assert.Equal(["Region", "When", "Sales"], pivot.FieldNames);
            Assert.Equal([0], pivot.RowFieldIndexes);
            PivotValueInfo value = Assert.Single(pivot.Values);
            Assert.Equal(2, value.FieldIndex);
            Assert.Equal("sum", value.Function);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_RemovePivot_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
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
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                Assert.Throws<KeyNotFoundException>(() => workbook["Data"].RemovePivot("Nope"));
                workbook["Data"].RemovePivot("ByRegion");
                Assert.Empty(workbook["Data"].Pivots);
                workbook.Save(output);
            }

            using (var archive = System.IO.Compression.ZipFile.OpenRead(output))
            {
                Assert.DoesNotContain(archive.Entries, e => e.FullName.StartsWith("xl/pivotTables/", StringComparison.Ordinal));
                Assert.DoesNotContain(archive.Entries, e => e.FullName.StartsWith("xl/pivotCache/", StringComparison.Ordinal));
            }

            using var reloaded = Workbook.Load(output);
            Assert.Empty(reloaded["Data"].Pivots);
            Assert.Equal("North", reloaded["Data"]["A2"]);
            Assert.Null(reloaded["Data"]["A6"]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_RenamePivot_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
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
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                    PivotSlicers = [new PivotSlicer("ByRegion", "Region", anchor: "E2")],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                workbook["Data"].RenamePivot("ByRegion", "ByProduct");
                workbook["Data"].RenamePivot("ByProduct", "ByCat");
                Assert.Equal("ByCat", workbook["Data"].Pivots[0].Name);
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            PivotInfo pivot = Assert.Single(reloaded["Data"].Pivots);
            Assert.Equal("ByCat", pivot.Name);
            Assert.Equal("SalesTable", pivot.SourceTableName);

            using var archive = System.IO.Compression.ZipFile.OpenRead(output);
            if (extension == ".xlsx")
            {
                using var stream = archive.GetEntry("xl/slicerCaches/slicerCache1.xml")!.Open();
                using var reader = new StreamReader(stream);
                Assert.Contains("name=\"ByCat\"", reader.ReadToEnd());
            }
            else
            {
                using var stream = archive.GetEntry("xl/slicerCaches/slicerCache1.bin")!.Open();
                using var memory = new MemoryStream();
                stream.CopyTo(memory);
                byte[] bytes = memory.ToArray();
                Assert.True(bytes.AsSpan().IndexOf(System.Text.Encoding.Unicode.GetBytes("ByCat")) >= 0);
                Assert.True(bytes.AsSpan().IndexOf(System.Text.Encoding.Unicode.GetBytes("ByRegion")) < 0);
            }
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditPivotDefinition_Rerenders(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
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
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                PivotInfo pivot = workbook["Data"].Pivots[0];
                pivot.Values = [new PivotValueInfo(2, "average", null)];
                workbook.Save(output);
            }

            using (var reloaded = Workbook.Load(output))
            {
                PivotInfo pivot = Assert.Single(reloaded["Data"].Pivots);
                Assert.Equal("average", pivot.Values[0].Function);
                Assert.Equal(1350.0, Convert.ToDouble(reloaded["Data"]["B7"]));
                Assert.Equal("North", reloaded["Data"]["A7"]);
            }

            using (var workbook = Workbook.Load(output))
            {
                PivotInfo pivot = workbook["Data"].Pivots[0];
                pivot.RowFieldIndexes = [1];
                workbook.Save(output);
            }

            using var reloaded2 = Workbook.Load(output);
            PivotInfo pivot2 = Assert.Single(reloaded2["Data"].Pivots);
            Assert.Equal([1], pivot2.RowFieldIndexes);
            // First rendered row label is the earliest date (Excel serial; the
            // updater writes render dates without a date number format).
            Assert.Equal(45306.0, Convert.ToDouble(reloaded2["Data"]["A7"]));
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_Load_ParsesSlicersAndTimelines(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "When", "Sales"],
                    ["North", new DateTime(2024, 1, 15), 1300],
                    ["South", new DateTime(2024, 6, 20), 1600],
                    ["North", new DateTime(2024, 11, 5), 1400],
                }, new SheetOptions
                {
                    Tables = [table],
                    Slicers = [new Slicer("SalesTable", "Region", anchor: "D2", width: 160, height: 200)],
                    Pivots =
                    [
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                    Timelines = [new Timeline("ByRegion", "When", anchor: "E5")],
                }, headers: false);
            }

            using var workbook = Workbook.Load(path);
            SlicerInfo slicer = Assert.Single(workbook["Data"].Slicers);
            Assert.False(slicer.IsPivotSlicer);
            Assert.Equal("Region", slicer.FieldName);
            Assert.Equal("SalesTable", slicer.TableName);
            Assert.Equal("D2", slicer.Anchor);

            TimelineInfo timeline = Assert.Single(workbook["Data"].Timelines);
            Assert.Equal("When", timeline.FieldName);
            Assert.Equal("ByRegion", timeline.PivotName);
            Assert.Equal(new DateTime(2024, 1, 1), timeline.Start);
            Assert.Equal(new DateTime(2025, 1, 1), timeline.End);
            Assert.Equal("E5", timeline.Anchor);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_RenameAndRemoveSlicerTimeline_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "When", "Sales"],
                    ["North", new DateTime(2024, 1, 15), 1300],
                    ["South", new DateTime(2024, 6, 20), 1600],
                    ["North", new DateTime(2024, 11, 5), 1400],
                }, new SheetOptions
                {
                    Tables = [table],
                    Slicers = [new Slicer("SalesTable", "Region", anchor: "D2", width: 160, height: 200)],
                    Pivots =
                    [
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                    Timelines = [new Timeline("ByRegion", "When", anchor: "E5")],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                string slicerName = workbook["Data"].Slicers[0].Name;
                string timelineName = workbook["Data"].Timelines[0].Name;
                workbook["Data"].RenameSlicer(slicerName, "RegionPicker");
                workbook["Data"].RenameTimeline(timelineName, "WhenPicker");
                workbook.Save(output);
            }

            using (var workbook = Workbook.Load(output))
            {
                Assert.Equal("RegionPicker", Assert.Single(workbook["Data"].Slicers).Name);
                Assert.Equal("WhenPicker", Assert.Single(workbook["Data"].Timelines).Name);
                workbook["Data"].RemoveSlicer("RegionPicker");
                workbook["Data"].RemoveTimeline("WhenPicker");
                workbook.Save();
            }

            using var reloaded = Workbook.Load(output);
            Assert.Empty(reloaded["Data"].Slicers);
            Assert.Empty(reloaded["Data"].Timelines);
            Assert.Single(reloaded["Data"].Pivots);
            using var archive = System.IO.Compression.ZipFile.OpenRead(output);
            Assert.DoesNotContain(archive.Entries, e => e.FullName.StartsWith("xl/slicers/", StringComparison.Ordinal));
            Assert.DoesNotContain(archive.Entries, e => e.FullName.StartsWith("xl/slicerCaches/", StringComparison.Ordinal));
            Assert.DoesNotContain(archive.Entries, e => e.FullName.StartsWith("xl/timelines/", StringComparison.Ordinal));
            Assert.DoesNotContain(archive.Entries, e => e.FullName.StartsWith("xl/timelineCaches/", StringComparison.Ordinal));
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditPivotSlicerSelectionAndTimelineBounds_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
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
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                    PivotSlicers = [new PivotSlicer("ByRegion", "Region", anchor: "E2")],
                    Timelines = [new Timeline("ByRegion", "When", anchor: "E5")],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                SlicerInfo slicer = workbook["Data"].Slicers.Single(s => s.IsPivotSlicer);
                Assert.Equal([0, 1], slicer.SelectedIndexes);
                slicer.SelectedIndexes = [0];
                slicer.Caption = "Pick a region";
                TimelineInfo timeline = workbook["Data"].Timelines[0];
                timeline.Start = new DateTime(2024, 2, 1);
                timeline.Caption = "When picker";
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            SlicerInfo edited = reloaded["Data"].Slicers.Single(s => s.IsPivotSlicer);
            Assert.Equal([0], edited.SelectedIndexes);
            Assert.Equal("Pick a region", edited.Caption);
            TimelineInfo editedTimeline = reloaded["Data"].Timelines[0];
            Assert.Equal(new DateTime(2024, 2, 1), editedTimeline.Start);
            Assert.Equal(new DateTime(2025, 1, 1), editedTimeline.End);
            Assert.Equal("When picker", editedTimeline.Caption);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_Load_ParsesHyperlinks(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [new Hyperlink("https://example.com", text: "Example", tooltip: "Example site"),
                     new Hyperlink("#Lists!B2")],
                }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { [1, 2] }, headers: false);
            }

            using var workbook = Workbook.Load(path);
            var links = workbook["Data"].Hyperlinks;
            Assert.Equal(2, links.Count);
            Assert.Equal("A1", links[0].Ref);
            Assert.Equal("https://example.com", links[0].Target);
            Assert.Equal("Example site", links[0].Tooltip);
            Assert.Equal("B1", links[1].Ref);
            Assert.Equal("#Lists!B2", links[1].Target);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_Load_ParsesCharts(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Quarter", "Sales", "Lit"],
                    ["Q1", 10, 5],
                    ["Q2", 30, 12],
                    ["Q3", 20, 9],
                }, new SheetOptions
                {
                    Charts =
                    [
                        new Chart(
                            "bar",
                            [
                                new ChartSeries("B2:B4", titleCell: "B1", categories: "A2:A4"),
                                new ChartSeries("C2:C4", title: "Lit", categories: "A2:A4"),
                            ],
                            title: "Sales",
                            anchor: "E2"),
                    ],
                }, headers: false);
            }

            using var workbook = Workbook.Load(path);
            ChartInfo chart = Assert.Single(workbook["Data"].Charts);
            Assert.Equal("bar", chart.ChartType);
            Assert.Equal("Sales", chart.Title);
            Assert.Equal("E2", chart.Anchor);
            Assert.Equal(2, chart.Series.Count);
            Assert.Contains("B1", chart.Series[0].TitleFormula);
            Assert.Contains("$B$2", chart.Series[0].ValuesFormula);
            Assert.Contains("$B$4", chart.Series[0].ValuesFormula);
            Assert.Contains("$A$2", chart.Series[0].CategoriesFormula);
            Assert.Contains("$A$4", chart.Series[0].CategoriesFormula);
            Assert.Equal("Lit", chart.Series[1].TitleText);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditAndRemoveChart_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Quarter", "Sales", "Lit"],
                    ["Q1", 10, 5],
                    ["Q2", 30, 12],
                    ["Q3", 20, 9],
                }, new SheetOptions
                {
                    Charts =
                    [
                        new Chart(
                            "bar",
                            [
                                new ChartSeries("B2:B4", titleCell: "B1", categories: "A2:A4"),
                                new ChartSeries("C2:C4", title: "Lit", categories: "A2:A4"),
                            ],
                            title: "Sales",
                            anchor: "E2"),
                    ],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                ChartInfo chart = workbook["Data"].Charts[0];
                chart.Title = "Revenue";
                chart.Series[0].ValuesFormula = "'Data'!$B$2:$B$3";
                chart.Series[1].TitleText = "Lit2";
                workbook.Save(output);
            }

            using (var workbook = Workbook.Load(output))
            {
                ChartInfo chart = Assert.Single(workbook["Data"].Charts);
                Assert.Equal("Revenue", chart.Title);
                Assert.Contains("$B$3", chart.Series[0].ValuesFormula);
                Assert.Equal("Lit2", chart.Series[1].TitleText);
                workbook["Data"].RemoveChart(chart.Name);
                workbook.Save();
            }

            using var reloaded = Workbook.Load(output);
            Assert.Empty(reloaded["Data"].Charts);
            using var archive = System.IO.Compression.ZipFile.OpenRead(output);
            Assert.DoesNotContain(archive.Entries, e => e.FullName.StartsWith("xl/charts/", StringComparison.Ordinal));
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    private static Chart SampleChart() => new(
        "bar",
        [new ChartSeries("B2:B3", titleCell: "B1", categories: "A2:A3")],
        title: "Sales",
        anchor: "E2");

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_CreateWithChartsheet_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Create())
            {
                Worksheet data = workbook.AddSheet("Data");
                data.AppendRow(["Quarter", "Sales"]);
                data.AppendRow(["Q1", 10]);
                data.AppendRow(["Q2", 30]);
                workbook.AddChartsheet("SalesChart", SampleChart());
                workbook.Save(path);
            }

            using (var archive = System.IO.Compression.ZipFile.OpenRead(path))
            {
                Assert.Contains(archive.Entries, e => e.FullName.StartsWith("xl/chartsheets/", StringComparison.Ordinal));
            }

            using var loaded = Workbook.Load(path);
            Chartsheet chartsheet = Assert.Single(loaded.Chartsheets);
            Assert.Equal("SalesChart", chartsheet.Name);
            Assert.Equal("bar", chartsheet.LoadedChart?.ChartType);
            Assert.Equal("Sales", chartsheet.LoadedChart?.Title);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Workbook_Loaded_AddChartsheet_RoundTrips()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Quarter", "Sales"],
                    ["Q1", 10],
                    ["Q2", 30],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                workbook.AddChartsheet("SalesChart", SampleChart());
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            Chartsheet chartsheet = Assert.Single(reloaded.Chartsheets);
            Assert.Equal("SalesChart", chartsheet.Name);
            Assert.Equal("bar", chartsheet.LoadedChart?.ChartType);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_Loaded_AddChartsheetXlsb_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Quarter", "Sales"],
                    ["Q1", 10],
                    ["Q2", 30],
                }, headers: false);
            }

            using (var workbook = Workbook.Load(path))
            {
                workbook.AddChartsheet("SalesChart", SampleChart());
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            Chartsheet chartsheet = Assert.Single(reloaded.Chartsheets);
            Assert.Equal("SalesChart", chartsheet.Name);
            Assert.Equal("bar", chartsheet.LoadedChart?.ChartType);
            Assert.Equal("Sales", reloaded["Data"]["B1"]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    private static void RewriteZipEntry(string path, string entryName, Func<byte[], byte[]> rewrite)
    {
        string temp = path + ".tmp";
        using (var archive = System.IO.Compression.ZipFile.OpenRead(path))
        using (var output = System.IO.Compression.ZipFile.Open(temp, System.IO.Compression.ZipArchiveMode.Create))
        {
            foreach (var entry in archive.Entries)
            {
                var copy = output.CreateEntry(entry.FullName);
                using var entryStream = entry.Open();
                using var copyStream = copy.Open();
                if (entry.FullName == entryName)
                {
                    using var memory = new MemoryStream();
                    entryStream.CopyTo(memory);
                    byte[] rewritten = rewrite(memory.ToArray());
                    copyStream.Write(rewritten, 0, rewritten.Length);
                }
                else
                {
                    entryStream.CopyTo(copyStream);
                }
            }
        }
        File.Move(temp, path, overwrite: true);
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditRangeSourcedPivot_Rerenders(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C4");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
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
                        new PivotTable(table, rows: "Region",
                            values: [new PivotValue("Sales")], location: "A6", name: "ByRegion"),
                    ],
                }, headers: false);
            }

            // Convert the cache source from the table form to the range form
            // (what Excel writes for a pivot built from a plain range).
            if (extension == ".xlsx")
            {
                RewriteZipEntry(path, "xl/pivotCache/pivotCacheDefinition1.xml", bytes =>
                {
                    string xml = System.Text.Encoding.UTF8.GetString(bytes)
                        .Replace("<worksheetSource name=\"SalesTable\"/>", "<worksheetSource ref=\"A1:C4\" sheet=\"Data\"/>", StringComparison.Ordinal);
                    return System.Text.Encoding.UTF8.GetBytes(xml);
                });
            }
            else
            {
                RewriteZipEntry(path, "xl/pivotCache/pivotCacheDefinition1.bin", bytes =>
                {
                    using var outputStream = new MemoryStream();
                    foreach (var record in XlsbFormulaContext.ReadRecords(bytes))
                    {
                        if (record.Id == 0xBB)
                        {
                            using var payload = new MemoryStream();
                            payload.Write([0x00, 0x00, 0x02]);
                            byte[] sheetWide = XlsbFormulaContext.WideString("Data");
                            payload.Write(sheetWide, 0, sheetWide.Length);
                            byte[] rfx = TableRules.Rfx(0, 0, 2, 3);
                            payload.Write(rfx, 0, rfx.Length);
                            byte[] recordBytes = Biff12UpdaterUtils.BuildRecord(0xBB, payload.ToArray());
                            outputStream.Write(recordBytes, 0, recordBytes.Length);
                        }
                        else
                        {
                            outputStream.Write(bytes, record.HeaderStart, record.DataEnd - record.HeaderStart);
                        }
                    }
                    return outputStream.ToArray();
                });
            }

            using (var workbook = Workbook.Load(path))
            {
                PivotInfo pivot = Assert.Single(workbook["Data"].Pivots);
                Assert.Null(pivot.SourceTableName);
                Assert.Equal("Data", pivot.SourceSheetName);
                Assert.Equal("A1:C4", pivot.SourceRef);
                pivot.Values = [new PivotValueInfo(2, "average", null)];
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            PivotInfo edited = Assert.Single(reloaded["Data"].Pivots);
            Assert.Equal("average", edited.Values[0].Function);
            Assert.Equal("A1:C4", edited.SourceRef);
            Assert.Equal(1350.0, Convert.ToDouble(reloaded["Data"]["B7"]));
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    private static string FixturePath(string fileName)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            string candidate = Path.Combine(dir.FullName, "Fixtures", fileName);
            if (File.Exists(candidate))
                return candidate;
            dir = dir.Parent;
        }
        throw new FileNotFoundException($"fixture {fileName} not found");
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditMultiFieldPivotValues_SurgicalPatch(string extension)
    {
        string fixture = FixturePath("multifield-pivot" + extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(fixture))
            {
                PivotInfo pivot = Assert.Single(workbook["Data"].Pivots);
                Assert.Equal([0, 1], pivot.RowFieldIndexes);
                Assert.Null(pivot.SourceTableName); // Excel built it from a plain range
                Assert.Equal("A1:C6", pivot.SourceRef);
                pivot.Values = [new PivotValueInfo(2, "average", null)];
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            PivotInfo edited = Assert.Single(reloaded["Data"].Pivots);
            Assert.Equal("average", edited.Values[0].Function);
            Assert.Equal([0, 1], edited.RowFieldIndexes);
            // North subtotal (33/3), first leaf (Apples 13/2), grand total (45/5).
            Assert.Equal(11.0, Convert.ToDouble(reloaded["Data"]["F2"]));
            Assert.Equal(6.5, Convert.ToDouble(reloaded["Data"]["F3"]));
            Assert.Equal(9.0, Convert.ToDouble(reloaded["Data"]["F8"]));
        }
        finally
        {
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Writers_MultiRowFieldPivot_RendersOutlineLayout(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:C6");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "Category", "Sales"],
                    ["North", "Apples", 10],
                    ["North", "Pears", 20],
                    ["South", "Apples", 5],
                    ["South", "Pears", 7],
                    ["North", "Apples", 3],
                }, new SheetOptions
                {
                    Tables = [table],
                    Pivots =
                    [
                        new PivotTable(table, rows: new[] { "Region", "Category" },
                            values: [new PivotValue("Sales")], location: "A1", sheet: "Summary", name: "ByRegionCat"),
                    ],
                }, headers: false);
                writer.AddSheet("Summary");
                writer.WriteSheet(new object?[][] { [null] }, headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Summary").ToList();
            // Outline layout in A:B (anchor A1, header row 1, data from row 2):
            // North subtotal, Apples, Pears, South subtotal, Apples, Pears, Grand Total.
            Assert.Equal("North", rows[1][0]);
            Assert.Equal(33L, rows[1][1]);
            Assert.Equal("Apples", rows[2][0]);
            Assert.Equal(13L, rows[2][1]);
            Assert.Equal("Pears", rows[3][0]);
            Assert.Equal(20L, rows[3][1]);
            Assert.Equal("South", rows[4][0]);
            Assert.Equal(12L, rows[4][1]);
            Assert.Equal(45L, rows[7][1]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditMultiFieldLayout_Rerenders(string extension)
    {
        string fixture = FixturePath("multifield-pivot" + extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(fixture))
            {
                PivotInfo pivot = workbook["Data"].Pivots[0];
                Assert.Equal([0, 1], pivot.RowFieldIndexes);
                pivot.RowFieldIndexes = [1, 0];
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            PivotInfo edited = Assert.Single(reloaded["Data"].Pivots);
            Assert.Equal([1, 0], edited.RowFieldIndexes);
            // Category-major outline: Apples subtotal 18, North-under-Apples 13, Grand 45.
            Assert.Equal(18L, reloaded["Data"]["F2"]);
            Assert.Equal(13L, reloaded["Data"]["F3"]);
            Assert.Equal(45L, reloaded["Data"]["F8"]);
        }
        finally
        {
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Writers_MultiColumnFieldPivot_RendersOutlineLayout(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:D6");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "Category", "Quarter", "Sales"],
                    ["North", "Apples", "Q1", 10],
                    ["North", "Pears", "Q2", 20],
                    ["South", "Apples", "Q2", 5],
                    ["South", "Pears", "Q1", 7],
                    ["North", "Apples", "Q2", 3],
                }, new SheetOptions
                {
                    Tables = [table],
                    Pivots =
                    [
                        new PivotTable(table, rows: "Region",
                            columns: new[] { "Category", "Quarter" },
                            values: [new PivotValue("Sales")], location: "A1", sheet: "Summary", name: "ByCatQuarter"),
                    ],
                }, headers: false);
                writer.AddSheet("Summary");
                writer.WriteSheet(new object?[][] { [null] }, headers: false);
            }

            using var workbook = Workbook.Load(path);
            Worksheet summary = workbook["Summary"];
            Assert.Equal("Apples", summary["B2"]);
            Assert.Equal("Apples Total", summary["D2"]);
            Assert.Equal("Grand Total", summary["H2"]);
            Assert.Equal("Q1", summary["B3"]);
            Assert.Equal("North", summary["A4"]);
            Assert.Equal(10L, summary["B4"]);
            Assert.Equal(13L, summary["D4"]);
            Assert.Equal(33L, summary["H4"]);
            Assert.Equal(45L, summary["H6"]);
            Assert.Equal("Grand Total", summary["A6"]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditMultiColumnLayout_Rerenders(string extension)
    {
        string fixture = FixturePath("multicol-pivot" + extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(fixture))
            {
                PivotInfo pivot = workbook["Data"].Pivots[0];
                Assert.Equal([1, 2], pivot.ColumnFieldIndexes);
                pivot.ColumnFieldIndexes = [2, 1];
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            PivotInfo edited = Assert.Single(reloaded["Data"].Pivots);
            Assert.Equal([2, 1], edited.ColumnFieldIndexes);
            // Anchor F1: North row is sheet row 4; Q1 group first (Apples 10, Pears blank, Total 10),
            // Q2 group (Apples 3, Pears 20, Total 23), Grand 33 in column M.
            Assert.Equal(10L, reloaded["Data"]["G4"]);
            Assert.Equal(10L, reloaded["Data"]["I4"]);
            Assert.Equal(23L, reloaded["Data"]["L4"]);
            Assert.Equal(33L, reloaded["Data"]["M4"]);
        }
        finally
        {
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Writers_MultiColumnMultiValuePivot_RendersOutlineLayout(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            var table = new ExcelTable("SalesTable", "A1:D6");
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "Category", "Quarter", "Sales"],
                    ["North", "Apples", "Q1", 10],
                    ["North", "Pears", "Q2", 20],
                    ["South", "Apples", "Q2", 5],
                    ["South", "Pears", "Q1", 7],
                    ["North", "Apples", "Q2", 3],
                }, new SheetOptions
                {
                    Tables = [table],
                    Pivots =
                    [
                        new PivotTable(table, rows: "Region",
                            columns: new[] { "Category", "Quarter" },
                            values: [new PivotValue("Sales"), new PivotValue("Sales", "count")],
                            location: "A1", sheet: "Summary", name: "ByCatQuarter"),
                    ],
                }, headers: false);
                writer.AddSheet("Summary");
                writer.WriteSheet(new object?[][] { [null] }, headers: false);
            }

            using var workbook = Workbook.Load(path);
            Worksheet summary = workbook["Summary"];
            Assert.Equal("Apples", summary["B2"]);
            Assert.Equal("Apples Sum of Sales", summary["F2"]);
            Assert.Equal("Apples Count of Sales", summary["G2"]);
            Assert.Equal("Total: Sum of Sales", summary["N2"]);
            Assert.Equal("Q1", summary["B3"]);
            Assert.Equal("Row Labels", summary["A4"]);
            Assert.Equal("Sum of Sales", summary["B4"]);
            Assert.Equal("Count of Sales", summary["C4"]);
            // Subtotal and grand-total columns carry their headings in the
            // column-field header rows; the value-caption row stays blank.
            Assert.Null(summary["F4"]);
            Assert.Null(summary["G4"]);
            Assert.Null(summary["L4"]);
            Assert.Null(summary["M4"]);
            Assert.Null(summary["N4"]);
            Assert.Null(summary["O4"]);
            Assert.Equal("North", summary["A5"]);
            Assert.Equal(10L, summary["B5"]);
            Assert.Equal(13L, summary["F5"]);
            Assert.Equal(33L, summary["N5"]);
            Assert.Equal(45L, summary["N7"]);
            Assert.Equal(5L, summary["O7"]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_EditMultiColumnMultiValueLayout_Rerenders(string extension)
    {
        string fixture = FixturePath("multicol-pivot" + extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(fixture))
            {
                PivotInfo pivot = workbook["Data"].Pivots[0];
                Assert.Equal([1, 2], pivot.ColumnFieldIndexes);
                pivot.ColumnFieldIndexes = [2, 1];
                pivot.Values =
                [
                    new PivotValueInfo(3, "sum", null),
                    new PivotValueInfo(3, "count", null),
                ];
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            PivotInfo edited = Assert.Single(reloaded["Data"].Pivots);
            Assert.Equal([2, 1], edited.ColumnFieldIndexes);
            Assert.Equal(2, edited.Values.Count);
            // Anchor F1: North data row is sheet row 5 (header rows 1-4 with two
            // values); Q1 group first, Q2 group second, Grand last (column T).
            Assert.Equal(10L, reloaded["Data"]["G5"]);
            Assert.Equal(10L, reloaded["Data"]["K5"]);
            Assert.Equal(23L, reloaded["Data"]["Q5"]);
            Assert.Equal(33L, reloaded["Data"]["S5"]);
            Assert.Equal(3L, reloaded["Data"]["T5"]);
        }
        finally
        {
            File.Delete(output);
        }
    }

    [Fact]
    public void Workbook_SaveInPlace_OverwritesSource()
    {
        string path = CreateWorkbook(".xlsx");
        try
        {
            using (var workbook = Workbook.Load(path))
            {
                workbook[0]["A2"] = "Changed";
                workbook.Save();
            }
            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            Assert.Equal("Changed", reader.GetRowsOfSheet("Data").ElementAt(1)[0]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Worksheet_CoordinateValidation()
    {
        string path = CreateWorkbook(".xlsx");
        try
        {
            using var workbook = Workbook.Load(path);
            Worksheet data = workbook["Data"];
            Assert.Throws<ArgumentException>(() => _ = data["A1:B2"]);
            Assert.Throws<ArgumentException>(() => data.SetCell("not-a-cell", 1));
            Assert.Throws<KeyNotFoundException>(() => _ = workbook["Nope"]);
            Assert.Same(data, workbook[0]);
            data["b2"] = 42;
            Assert.Equal(42, data["B2"]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Workbook_RemoteLoad_CannotSave()
    {
        byte[] payload = File.ReadAllBytes(CreateWorkbook(".xlsx"));
        int port;
        using (var probe = new TcpListener(IPAddress.Loopback, 0))
        {
            probe.Start();
            port = ((IPEndPoint)probe.LocalEndpoint).Port;
        }
        var listener = new HttpListener();
        string prefix = $"http://127.0.0.1:{port}/";
        listener.Prefixes.Add(prefix);
        listener.Start();
        _ = Task.Run(async () =>
        {
            try
            {
                HttpListenerContext context = await listener.GetContextAsync();
                context.Response.StatusCode = 200;
                context.Response.ContentLength64 = payload.Length;
                await context.Response.OutputStream.WriteAsync(payload, 0, payload.Length);
                context.Response.Close();
            }
            catch (Exception ex) when (ex is HttpListenerException or ObjectDisposedException)
            {
            }
        });
        try
        {
            using var workbook = Workbook.Load(prefix + "book.xlsx");
            Assert.Equal("North", workbook["Data"]["A2"]);
            Assert.Throws<NotSupportedException>(() => workbook.Save());
            Assert.Throws<NotSupportedException>(() =>
                workbook.Save(SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx")));
        }
        finally
        {
            listener.Stop();
            listener.Close();
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_SheetManagement_RoundTrips(string extension)
    {
        string path = CreateWorkbook(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(path))
            {
                workbook.RenameSheet("Lists", "Items");
                Worksheet extra = workbook.AddSheet("Extra", index: 1);
                extra["A1"] = "extra-value";
                workbook.MoveSheet(extra, 2);
                workbook[1]["A2"] = "changed";
                workbook.Save(output);
            }

            using (var workbook = Workbook.Load(output))
            {
                Assert.Equal(["Data", "Items", "Extra"], workbook.Sheets.Select(sheet => sheet.Name).ToArray());
                Assert.Equal("changed", workbook["Items"]["A2"]);
                Assert.Equal("extra-value", workbook["Extra"]["A1"]);
                workbook.RemoveSheet("Extra");
                workbook.Save();
            }

            using (var reloaded = Workbook.Load(output))
            {
                Assert.Equal(["Data", "Items"], reloaded.Sheets.Select(sheet => sheet.Name).ToArray());
            }
            using var sourceReader = new XlsxOrXlsbReadOrEdit();
            sourceReader.Open(path);
            Assert.Equal(["Data", "Lists"], sourceReader.GetSheetNames().ToArray());
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_RenameSwap_RoundTrips(string extension)
    {
        string path = CreateWorkbook(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(path))
            {
                workbook.RenameSheet("Data", "TmpSwap");
                workbook.RenameSheet("Lists", "Data");
                workbook.RenameSheet("TmpSwap", "Lists");
                workbook[1]["A1"] = "swapped";
                workbook.Save(output);
            }

            using var reloaded = Workbook.Load(output);
            Assert.Equal(["Lists", "Data"], reloaded.Sheets.Select(sheet => sheet.Name).ToArray());
            Assert.Equal("swapped", reloaded[1]["A1"]);
            Assert.Equal("Region", reloaded["Lists"]["A1"]);
            Assert.Equal("two", reloaded["Data"]["A2"]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsm")]
    [InlineData(".xlsb")]
    public void Workbook_Create_SaveAndEdit(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Create())
            {
                Assert.Throws<InvalidOperationException>(() => workbook.Save(path));
                Worksheet data = workbook.AddSheet("Data");
                data["A1"] = "Region";
                data["B2"] = 42;
                workbook.AddSheet("Blank");
                workbook.Save(path);
                data["B2"] = 43;
                workbook.Save();
            }

            using var reloaded2 = Workbook.Load(path);
            Assert.Equal(["Data", "Blank"], reloaded2.Sheets.Select(sheet => sheet.Name).ToArray());
            Assert.Equal("Region", reloaded2["Data"]["A1"]);
            Assert.Equal(43L, reloaded2["Data"]["B2"]);
            Assert.Equal(1, reloaded2["Blank"].MaxRow);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Workbook_SheetValidation()
    {
        string path = CreateWorkbook(".xlsx");
        try
        {
            using var workbook = Workbook.Load(path);
            Assert.Throws<ArgumentException>(() => workbook.AddSheet("Data"));
            Assert.Throws<ArgumentException>(() => workbook.AddSheet("Bad/Name"));
            Assert.Throws<ArgumentException>(() => workbook.AddSheet(new string('x', 32)));
            Assert.Throws<ArgumentException>(() => workbook.RenameSheet("Data", "Lists"));
            Assert.Throws<KeyNotFoundException>(() => workbook.RemoveSheet("Nope"));

            using var created = Workbook.Create();
            created.AddSheet("Only");
            Assert.Throws<InvalidOperationException>(() => created.RemoveSheet("Only"));
        }
        finally
        {
            File.Delete(path);
        }
    }
}
