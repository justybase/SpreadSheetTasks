using SpreadSheetTasks;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class ChartTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-charts-" + Guid.NewGuid().ToString("N"));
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

    private static void AssertWellFormedXml(string path, string name)
    {
        XDocument.Parse(ReadEntryText(path, name));
    }

    private static string ChartXml(string path, int chartId = 1) => ReadEntryText(path, $"xl/charts/chart{chartId}.xml");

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

    private static string ReadWideString(byte[] data, int payloadOffset)
    {
        int chars = BitConverter.ToInt32(data, payloadOffset);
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

    private static object?[][] SampleData() =>
    [
        ["Q", "A", "B"],
        ["Q1", 10, 20],
        ["Q2", 30, 40],
        ["Q3", 50, 60],
    ];

    private static object?[][] ExtendedData() =>
    [
        ["Quarter", "Sales", "Costs", "X"],
        ["Q1", 10, 4, 1.5],
        ["Q2", 30, 12, 2.5],
        ["Q3", 20, 9, 4.0],
    ];

    private static Chart[] SampleCharts() =>
    [
        new Chart(
            "bar",
            [
                new ChartSeries("B2:B4", titleCell: "B1", categories: "A2:A4"),
                new ChartSeries("C2:C4", title: "Lit", categories: "A2:A4"),
            ],
            title: "Sales & <Costs>",
            anchor: "E2",
            style: 10),
        new Chart(
            "pie",
            [new ChartSeries("B2:B4", titleCell: "B1", categories: "A2:A4")],
            title: "Share",
            anchor: "L2"),
    ];

    private static (string Xlsx, string Xlsb) WriteBoth(string dir, string name, object?[][] rows, Chart[] charts)
    {
        string xlsx = Path.Combine(dir, name + ".xlsx");
        using (var writer = new XlsxWriter(xlsx))
        {
            writer.AddSheet("Data");
            writer.WriteSheet(rows, new SheetOptions { Charts = charts }, headers: false);
        }
        string xlsb = Path.Combine(dir, name + ".xlsb");
        using (var writer = new XlsbWriter(xlsb))
        {
            writer.AddSheet("Data");
            writer.WriteSheet(rows, new SheetOptions { Charts = charts }, headers: false);
        }
        return (xlsx, xlsb);
    }

    [Fact]
    public void ChartModelValidatesInputsAndExposesSemantics()
    {
        Assert.Throws<ArgumentException>(() => new Chart("funnel", [new ChartSeries("B2:B4")]));
        Assert.Throws<ArgumentException>(() => new Chart("bar", []));
        Assert.Throws<ArgumentException>(() => new Chart("bar", new ChartSeries[] { null! }));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], anchor: "A1:B2"));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], width: 0));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], width: double.NaN));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], height: -1));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], style: 99));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], style: 0));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], title: "bad\u0001title"));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], legend: "right"));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], y2Axis: new ChartAxis()));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], gapWidth: 600));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], holeSize: 50));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], fill: "white"));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], border: "#12345"));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], plotFill: "#GGGGGG"));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], fontColor: "red"));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], fontSize: 0));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], fontSize: 401));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], titleSize: 0));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], titleSize: 401));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], grouping: "clustered"));
        Assert.Throws<ArgumentException>(() => new Chart("pie", [new ChartSeries("B2:B4")], grouping: "stacked"));
        Assert.Throws<ArgumentException>(() => new Chart("pie", [new ChartSeries("B2:B4")], xAxis: new ChartAxis()));
        Assert.Throws<ArgumentException>(() => new Chart("doughnut", [new ChartSeries("B2:B4")], yAxis: new ChartAxis()));

        Assert.Throws<ArgumentException>(() => new ChartSeries("B2:B4", title: "A", titleCell: "A1"));
        Assert.Throws<ArgumentException>(() => new ChartSeries("B2:B4", titleCell: "A1:A2"));
        Assert.Throws<ArgumentException>(() => new ChartSeries("B2:B4", title: "bad\u0001title"));
        Assert.Throws<ArgumentException>(() => new ChartSeries("B2:B4", categories: "nope"));
        Assert.Throws<ArgumentException>(() => new ChartSeries("B2:B4", categories: "Other!"));
        Assert.Throws<ArgumentException>(() => new ChartSeries("B2:B4", chartType: "pie"));
        Assert.Throws<ArgumentException>(() => new ChartSeries("B2:B4", color: "blue"));
        Assert.Throws<ArgumentNullException>(() => new ChartSeries(null!));

        // A range on another sheet is accepted, including quoted sheet names with apostrophes.
        Assert.Equal("Other!A1:A3", new ChartSeries("B2:B4", categories: "Other!A1:A3").Categories);
        Assert.Equal("'My Data'!A1:A3", new ChartSeries("B2:B4", categories: "'My Data'!A1:A3").Categories);

        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4", marker: new ChartMarker())]));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4", line: false)]));
        Assert.Throws<ArgumentException>(() => new Chart("line", [new ChartSeries("B2:B4", xValues: "C2:C4")]));
        Assert.Throws<ArgumentException>(() => new Chart("pie", [new ChartSeries("B2:B4", color: "FF0000")]));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4", chartType: "line", secondaryAxis: true)], gapWidth: 40));
        Assert.Throws<ArgumentException>(() => new Chart("pie", [new ChartSeries("B2:B4", chartType: "line")]));
        Assert.Throws<ArgumentException>(() => new Chart("barh", [new ChartSeries("B2:B4", secondaryAxis: true)]));
        Assert.Throws<ArgumentException>(() => new Chart("line", [new ChartSeries("B2:B4", line: false)]));
        Assert.Throws<ArgumentException>(() => new Chart("area", [new ChartSeries("B2:B4", line: false)]));
        Assert.Throws<ArgumentException>(() => new Chart("pie", [new ChartSeries("B2:B4", trendline: new Trendline())]));
        Assert.Throws<ArgumentException>(() => new Chart("doughnut", [new ChartSeries("B2:B4", errorBars: new ErrorBars("std_err"))]));
        Assert.Throws<ArgumentException>(() => new Chart("radar", [new ChartSeries("B2:B4", trendline: new Trendline())]));
        Assert.Throws<ArgumentException>(() => new Chart("line", [new ChartSeries("B2:B4", errorBars: new ErrorBars("fixed", 1, axis: "x"))]));
        Assert.Throws<ArgumentException>(() => new Chart("scatter", [new ChartSeries("B2:B4", categories: "A2:A4")]));
        Assert.Throws<ArgumentException>(() => new Chart("area", [new ChartSeries("B2:B4")], dataLabels: new DataLabels(position: "center")));
        Assert.Throws<ArgumentException>(() => new Chart("line", [new ChartSeries("B2:B4")], dataLabels: new DataLabels(position: "outside_end")));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], gapWidth: 600));
        Assert.Throws<ArgumentException>(() => new Chart("pie", [new ChartSeries("B2:B4")], gapWidth: 40));
        Assert.Throws<ArgumentException>(() => new Chart("bar", [new ChartSeries("B2:B4")], holeSize: 50));
        Assert.Throws<ArgumentException>(() => new Chart("doughnut", [new ChartSeries("B2:B4")], holeSize: 5));
        Assert.Throws<ArgumentException>(() => new Chart("doughnut", [new ChartSeries("B2:B4")], holeSize: 91));

        Assert.Throws<ArgumentException>(() => new ChartMarker("hex"));
        Assert.Throws<ArgumentException>(() => new ChartMarker("circle", 1));
        Assert.Throws<ArgumentException>(() => new ChartMarker("circle", 73));
        Assert.Throws<ArgumentException>(() => new ChartAxis(minimum: 5, maximum: 5));
        Assert.Throws<ArgumentException>(() => new ChartAxis(minimum: 6, maximum: 5));
        Assert.Throws<ArgumentException>(() => new ChartAxis(majorUnit: 0));
        Assert.Throws<ArgumentException>(() => new ChartAxis(numberFormat: ""));
        Assert.Throws<ArgumentException>(() => new ChartAxis(title: "bad\u0001title"));
        Assert.Throws<ArgumentException>(() => new ChartLegend("center"));
        Assert.Throws<ArgumentException>(() => new DataLabels(numberFormat: ""));
        Assert.Throws<ArgumentException>(() => new DataLabels(position: "middle"));

        Assert.Throws<ArgumentException>(() => new Trendline("nope"));
        Assert.Throws<ArgumentException>(() => new Trendline("linear", order: 2));
        Assert.Throws<ArgumentException>(() => new Trendline("polynomial", order: 9));
        Assert.Throws<ArgumentException>(() => new Trendline("polynomial", order: 1));
        Assert.Throws<ArgumentException>(() => new Trendline("moving_average", period: 1));
        Assert.Throws<ArgumentException>(() => new Trendline("linear", period: 2));
        Assert.Throws<ArgumentException>(() => new Trendline("linear", forward: -1));
        Assert.Throws<ArgumentException>(() => new Trendline("linear", color: "red"));
        Assert.Equal(2, new Trendline("polynomial").Order);
        Assert.Equal(2, new Trendline("moving_average").Period);

        Assert.Throws<ArgumentException>(() => new ErrorBars("nope"));
        Assert.Throws<ArgumentException>(() => new ErrorBars("fixed"));
        Assert.Throws<ArgumentException>(() => new ErrorBars("std_err", 1));
        Assert.Throws<ArgumentException>(() => new ErrorBars("fixed", 1, direction: "up"));
        Assert.Throws<ArgumentException>(() => new ErrorBars("fixed", 1, axis: "z"));
        Assert.Throws<ArgumentException>(() => new ErrorBars("fixed", -1));
        Assert.Throws<ArgumentException>(() => new ErrorBars("fixed", 1, color: "red"));
        Assert.Equal(1.0, new ErrorBars("std_dev").Value);

        var basic = new Chart("bar", [new ChartSeries("B2:B4")]);
        Assert.False(basic.LabelsEnabled);
        Assert.False(basic.UsesExtendedFeatures);
        Assert.Equal(new[] { "bar" }, basic.SeriesTypes);

        var combo = new Chart(
            "bar",
            [
                new ChartSeries("B2:B4", categories: "A2:A4"),
                new ChartSeries("C2:C4", categories: "A2:A4", chartType: "line", secondaryAxis: true),
            ],
            y2Axis: new ChartAxis(title: "Totals"),
            dataLabels: new DataLabels(position: "center"),
            gapWidth: 40);
        Assert.Equal(new[] { "bar", "line" }, combo.SeriesTypes);
        Assert.True(combo.LabelsEnabled);
        Assert.True(combo.UsesExtendedFeatures);

        Assert.True(new Chart("bar", [new ChartSeries("B2:B4")], legend: false).UsesExtendedFeatures);
        Assert.True(new Chart("bar", [new ChartSeries("B2:B4")], showDataLabels: true).LabelsEnabled);
    }

    [Fact]
    public void Writers_XlsxChartPartsMatchExpectedShape()
    {
        string dir = NewTempDir();
        try
        {
            string xlsx = Path.Combine(dir, "charts.xlsx");
            using (var writer = new XlsxWriter(xlsx))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleData(), new SheetOptions { Charts = SampleCharts() }, headers: false);
                writer.AddSheet("Other");
                writer.WriteSheet([["x", 1]], new SheetOptions
                {
                    Charts = [new Chart("bar", [new ChartSeries("B1:B1")], anchor: "C3")],
                }, headers: false);
            }

            List<string> names = ZipNames(xlsx);
            Assert.Contains("xl/charts/chart1.xml", names);
            Assert.Contains("xl/charts/chart2.xml", names);
            Assert.Contains("xl/charts/chart3.xml", names);
            Assert.DoesNotContain("xl/charts/chart4.xml", names);
            Assert.Contains("xl/drawings/drawing1.xml", names);
            Assert.Contains("xl/drawings/drawing2.xml", names);
            Assert.Contains("xl/theme/theme1.xml", names);

            string contentTypes = ReadEntryText(xlsx, "[Content_Types].xml");
            Assert.Contains("/xl/drawings/drawing1.xml", contentTypes);
            Assert.Contains("/xl/drawings/drawing2.xml", contentTypes);
            Assert.Contains("/xl/charts/chart1.xml", contentTypes);
            Assert.Contains("/xl/charts/chart3.xml", contentTypes);
            Assert.DoesNotContain("/xl/charts/chart4.xml", contentTypes);
            Assert.Contains("/xl/theme/theme1.xml", contentTypes);

            string sheet1 = ReadEntryText(xlsx, "xl/worksheets/sheet1.xml");
            string sheet2 = ReadEntryText(xlsx, "xl/worksheets/sheet2.xml");
            Assert.Contains("<drawing r:id=\"rId1\"/>", sheet1);
            Assert.Contains("<drawing r:id=\"rId1\"/>", sheet2);
            Assert.Contains("Target=\"../drawings/drawing1.xml\"", ReadEntryText(xlsx, "xl/worksheets/_rels/sheet1.xml.rels"));
            Assert.Contains("Target=\"../drawings/drawing2.xml\"", ReadEntryText(xlsx, "xl/worksheets/_rels/sheet2.xml.rels"));
            Assert.Contains("Target=\"theme/theme1.xml\"", ReadEntryText(xlsx, "xl/_rels/workbook.xml.rels"));

            string drawing1 = ReadEntryText(xlsx, "xl/drawings/drawing1.xml");
            Assert.Contains("<c:chart r:id=\"rId1\"/>", drawing1);
            Assert.Contains("<c:chart r:id=\"rId2\"/>", drawing1);
            Assert.Contains("<cNvPr id=\"1\" name=\"Chart 1\"/>", drawing1);
            Assert.Contains("<cNvPr id=\"2\" name=\"Chart 2\"/>", drawing1);
            Assert.Contains("<from><col>4</col><colOff>0</colOff><row>1</row><rowOff>0</rowOff></from>", drawing1);
            Assert.Contains("<ext cx=\"5400000\" cy=\"2700000\"/>", drawing1);
            Assert.Contains("<from><col>11</col><colOff>0</colOff><row>1</row><rowOff>0</rowOff></from>", drawing1);
            string drawingRels = ReadEntryText(xlsx, "xl/drawings/_rels/drawing1.xml.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"", drawingRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart2.xml\"", drawingRels);

            string chart = ChartXml(xlsx, 1);
            Assert.StartsWith("<chartSpace ", chart);
            Assert.Contains("<style val=\"10\"/>", chart);
            Assert.Contains("<a:t>Sales &amp; &lt;Costs&gt;</a:t>", chart);
            Assert.Equal(2, chart.Split("<ser>").Length - 1);
            Assert.Contains("<f>'Data'!$B$2:$B$4</f>", chart);
            Assert.Contains("<f>'Data'!B1</f>", chart);
            Assert.Contains("<tx><v>Lit</v></tx>", chart);
            Assert.Contains("<cat><numRef><f>'Data'!$A$2:$A$4</f></numRef></cat>", chart);
            Assert.Contains("<barDir val=\"col\"/>", chart);
            Assert.Contains("<gapWidth val=\"150\"/>", chart);
            Assert.Contains("<legend><legendPos val=\"r\"/><overlay val=\"0\"/></legend>", chart);
            Assert.DoesNotContain("numCache", chart);
            Assert.DoesNotContain("strCache", chart);
            Assert.DoesNotContain("varyColors", chart);

            string pie = ChartXml(xlsx, 2);
            Assert.Contains("<pieChart><varyColors val=\"1\"/>", pie);
            Assert.Contains("<cat><numRef><f>'Data'!$A$2:$A$4</f></numRef></cat>", pie);
            Assert.DoesNotContain("numCache", pie);
            Assert.DoesNotContain("strCache", pie);

            string other = ChartXml(xlsx, 3);
            Assert.Contains("<chart><title><overlay val=\"0\"/></title><autoTitleDeleted val=\"0\"/>", other);
            Assert.Contains("<f>'Other'!$B$1:$B$1</f>", other);

            AssertWellFormedXml(xlsx, "xl/drawings/drawing1.xml");
            AssertWellFormedXml(xlsx, "xl/drawings/_rels/drawing1.xml.rels");
            AssertWellFormedXml(xlsx, "xl/charts/chart1.xml");
            AssertWellFormedXml(xlsx, "xl/charts/chart2.xml");
            AssertWellFormedXml(xlsx, "xl/charts/chart3.xml");
            AssertWellFormedXml(xlsx, "xl/theme/theme1.xml");
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_XlsbChartsAddCachesAndMatchXlsxDrawings()
    {
        string dir = NewTempDir();
        try
        {
            var (xlsx, xlsb) = WriteBoth(dir, "same", SampleData(), SampleCharts());
            Assert.Equal(ReadEntryText(xlsx, "xl/drawings/drawing1.xml"), ReadEntryText(xlsb, "xl/drawings/drawing1.xml"));
            Assert.Equal(ReadEntryText(xlsx, "xl/drawings/_rels/drawing1.xml.rels"), ReadEntryText(xlsb, "xl/drawings/_rels/drawing1.xml.rels"));

            string barRef = ChartXml(xlsx, 1);
            Assert.DoesNotContain("strCache", barRef);
            Assert.DoesNotContain("numCache", barRef);
            Assert.DoesNotContain("varyColors", barRef);
            string pieRef = ChartXml(xlsx, 2);
            Assert.DoesNotContain("strCache", pieRef);
            Assert.DoesNotContain("numCache", pieRef);
            Assert.Contains("<pieChart><varyColors val=\"1\"/>", pieRef);

            string bar = ChartXml(xlsb, 1);
            string pie = ChartXml(xlsb, 2);
            Assert.NotEqual(ReadEntryText(xlsx, "xl/charts/chart1.xml"), bar);
            Assert.Contains("<numCache><formatCode>General</formatCode><ptCount val=\"3\"/>"
                + "<pt idx=\"0\"><v>10</v></pt><pt idx=\"1\"><v>30</v></pt><pt idx=\"2\"><v>50</v></pt></numCache>", bar);
            Assert.Contains("<pt idx=\"0\"><v>20</v></pt><pt idx=\"1\"><v>40</v></pt><pt idx=\"2\"><v>60</v></pt>", bar);
            Assert.Contains("<f>'Data'!B1</f><strCache><ptCount val=\"1\"/><pt idx=\"0\"><v>A</v></pt></strCache>", bar);
            Assert.Contains("<tx><v>Lit</v></tx>", bar);
            Assert.Contains("<cat><strRef><f>'Data'!$A$2:$A$4</f><strCache><ptCount val=\"3\"/>"
                + "<pt idx=\"0\"><v>Q1</v></pt><pt idx=\"1\"><v>Q2</v></pt><pt idx=\"2\"><v>Q3</v></pt></strCache></strRef></cat>", bar);
            Assert.DoesNotContain("<cat><numRef>", bar);
            Assert.Contains("<barChart><barDir val=\"col\"/><grouping val=\"clustered\"/><varyColors val=\"0\"/>", bar);
            Assert.Contains("<delete val=\"0\"/><axPos val=\"b\"/>", bar);
            Assert.Contains("<delete val=\"0\"/><axPos val=\"l\"/><majorGridlines/>", bar);
            Assert.Contains("<tickLblPos val=\"nextTo\"/>", bar);
            Assert.Contains("<a:srgbClr val=\"4F81BD\"/>", bar);
            Assert.Contains("<a:srgbClr val=\"C0504D\"/>", bar);
            Assert.Contains("<a:rPr lang=\"en-US\" sz=\"1800\" b=\"1\"/>", bar);
            string expectedStyle = "<mc:AlternateContent"
                + " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
                + "<mc:Choice Requires=\"c14\""
                + " xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\">"
                + "<c14:style val=\"110\"/></mc:Choice>"
                + "<mc:Fallback><style val=\"10\"/></mc:Fallback>"
                + "</mc:AlternateContent>";
            Assert.Contains(expectedStyle, bar);
            Assert.DoesNotContain("<style val=\"10\"/><chart>", bar);
            Assert.Contains("<pieChart><varyColors val=\"1\"/>", pie);
            for (int point = 0; point < 3; point++)
            {
                string[] accents = ["4F81BD", "C0504D", "9BBB59"];
                Assert.Contains($"<dPt><idx val=\"{point}\"/><spPr><a:solidFill><a:srgbClr val=\"{accents[point]}\"/></a:solidFill>", pie);
            }
            AssertWellFormedXml(xlsb, "xl/charts/chart1.xml");
            AssertWellFormedXml(xlsb, "xl/charts/chart2.xml");
            AssertWellFormedXml(xlsb, "xl/drawings/drawing1.xml");

            string sheetRels = ReadEntryText(xlsb, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("Id=\"rId1\"", sheetRels);
            Assert.Contains("xlBinaryIndex", sheetRels);
            Assert.Contains("Id=\"rId2\"", sheetRels);
            Assert.Contains("Target=\"../drawings/drawing1.xml\"", sheetRels);
            string contentTypes = ReadEntryText(xlsb, "[Content_Types].xml");
            Assert.Contains("/xl/drawings/drawing1.xml", contentTypes);
            Assert.Contains("/xl/charts/chart1.xml", contentTypes);
            Assert.Contains("/xl/charts/chart2.xml", contentTypes);
            Assert.Contains("/xl/theme/theme1.xml", contentTypes);
            Assert.DoesNotContain("drawing2", contentTypes);
            Assert.StartsWith("<?xml", ReadEntryText(xlsb, "xl/theme/theme1.xml"));
            Assert.Contains("Target=\"theme/theme1.xml\"", ReadEntryText(xlsb, "xl/_rels/workbook.bin.rels"));

            byte[] sheetBin = ReadEntry(xlsb, "xl/worksheets/sheet1.bin");
            var records = ReadRecords(sheetBin);
            int drawingIndex = records.FindIndex(record => record.Id == 0x226);
            Assert.True(drawingIndex > 0);
            Assert.Equal("rId2", ReadWideString(sheetBin, records[drawingIndex].Offset));
            Assert.Equal(476, records[drawingIndex - 1].Id);
            Assert.Equal(0x25, records[drawingIndex + 1].Id);
            Assert.True(records.FindIndex(record => record.Id == 130) > drawingIndex);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_XlsbChartsMultiSheetAndPlainOutput()
    {
        string dir = NewTempDir();
        try
        {
            string plain = Path.Combine(dir, "plain.xlsb");
            using (var writer = new XlsbWriter(plain))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleData(), new SheetOptions(), headers: false);
            }
            string charted = Path.Combine(dir, "charted.xlsb");
            using (var writer = new XlsbWriter(charted))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleData(), new SheetOptions { Charts = SampleCharts() }, headers: false);
            }
            List<string> plainNames = ZipNames(plain);
            Assert.DoesNotContain(plainNames, name => name.Contains("/drawings/", StringComparison.Ordinal) || name.Contains("/charts/", StringComparison.Ordinal));
            Assert.DoesNotContain("drawing", ReadEntryText(plain, "[Content_Types].xml"));
            Assert.Equal(ReadEntry(plain, "xl/theme/theme1.xml"), ReadEntry(charted, "xl/theme/theme1.xml"));
            Assert.Equal(ReadEntry(plain, "xl/workbook.bin"), ReadEntry(charted, "xl/workbook.bin"));
            Assert.Equal(ReadEntry(plain, "xl/styles.bin"), ReadEntry(charted, "xl/styles.bin"));
            byte[] plainSheet = ReadEntry(plain, "xl/worksheets/sheet1.bin");
            Assert.DoesNotContain(ReadRecords(plainSheet), record => record.Id == 0x226);

            string multi = Path.Combine(dir, "multi.xlsb");
            using (var writer = new XlsbWriter(multi))
            {
                writer.AddSheet("First");
                writer.WriteSheet(SampleData(), new SheetOptions { Charts = SampleCharts() }, headers: false);
                writer.AddSheet("Second");
                writer.WriteSheet([["x", 1]], new SheetOptions
                {
                    Charts = [new Chart("bar", [new ChartSeries("B1:B1")], anchor: "C3")],
                }, headers: false);
            }
            List<string> names = ZipNames(multi);
            Assert.Contains("xl/drawings/drawing1.xml", names);
            Assert.Contains("xl/drawings/drawing2.xml", names);
            Assert.Contains("xl/charts/chart3.xml", names);
            Assert.DoesNotContain("xl/charts/chart4.xml", names);
            Assert.Equal(1, ReadRecords(ReadEntry(multi, "xl/worksheets/sheet1.bin")).Count(record => record.Id == 0x226));
            Assert.Equal(1, ReadRecords(ReadEntry(multi, "xl/worksheets/sheet2.bin")).Count(record => record.Id == 0x226));
            Assert.Contains("Id=\"rId2\"", ReadEntryText(multi, "xl/worksheets/_rels/sheet2.bin.rels"));
            Assert.Contains("Target=\"../drawings/drawing2.xml\"", ReadEntryText(multi, "xl/worksheets/_rels/sheet2.bin.rels"));
            Assert.Contains("xlBinaryIndex", ReadEntryText(multi, "xl/worksheets/_rels/sheet1.bin.rels"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_XlsbChartCachesUnwrapRichTextAndFormattedCells()
    {
        string dir = NewTempDir();
        try
        {
            var rich = new CellRichText(new TextBlock(new InlineFont(bold: true), "Q"), "1");
            object?[][] rows =
            [
                ["Q", 123, "B"],
                [rich, new FormattedCell(10, "0.0"), new FormattedCell(20.5, "0.0")],
                [new CellRichText("Q2"), null, new FormattedCell(40, "0.0")],
                [new CellRichText("Q3"), new FormattedCell(50, "0.0"), null],
            ];
            string path = Path.Combine(dir, "rich.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(rows, new SheetOptions
                {
                    Charts =
                    [
                        new Chart("bar", [
                            new ChartSeries("B2:B4", titleCell: "B1", categories: "A2:A4"),
                            new ChartSeries("C2:C4", categories: "A2:A4"),
                        ]),
                    ],
                }, headers: false);
            }
            string xml = ChartXml(path);
            Assert.DoesNotContain("CellRichText", xml);
            Assert.DoesNotContain("FormattedCell", xml);
            Assert.Contains("<cat><strRef><f>'Data'!$A$2:$A$4</f><strCache><ptCount val=\"3\"/>"
                + "<pt idx=\"0\"><v>Q1</v></pt><pt idx=\"1\"><v>Q2</v></pt><pt idx=\"2\"><v>Q3</v></pt></strCache></strRef></cat>", xml);
            Assert.Contains("<f>'Data'!B1</f><strCache><ptCount val=\"1\"/><pt idx=\"0\"><v>123</v></pt></strCache>", xml);
            Assert.Contains("<numCache><formatCode>General</formatCode><ptCount val=\"3\"/>"
                + "<pt idx=\"0\"><v>10</v></pt><pt idx=\"2\"><v>50</v></pt></numCache>", xml);
            Assert.Contains("<numCache><formatCode>General</formatCode><ptCount val=\"3\"/>"
                + "<pt idx=\"0\"><v>20.5</v></pt><pt idx=\"1\"><v>40</v></pt></numCache>", xml);
            AssertWellFormedXml(path, "xl/charts/chart1.xml");
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_XlsbChartCachesRespectStartingRowAndColumn()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "offset.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                    [["Q1", 10], ["Q2", 20]],
                    new SheetOptions
                    {
                        Charts = [new Chart("bar", [new ChartSeries("D2:D3", categories: "C2:C3")])],
                    },
                    startingRow: 1,
                    startingColumn: 2,
                    headers: false);
            }
            string xml = ChartXml(path);
            Assert.Contains("<cat><strRef><f>'Data'!$C$2:$C$3</f><strCache><ptCount val=\"2\"/>"
                + "<pt idx=\"0\"><v>Q1</v></pt><pt idx=\"1\"><v>Q2</v></pt></strCache></strRef></cat>", xml);
            Assert.Contains("<numCache><formatCode>General</formatCode><ptCount val=\"2\"/>"
                + "<pt idx=\"0\"><v>10</v></pt><pt idx=\"1\"><v>20</v></pt></numCache>", xml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_WriteEverySupportedChartTypeInBothFormats()
    {
        string dir = NewTempDir();
        try
        {
            var cases = new (string Type, string ChartXml, string Extra)[]
            {
                ("area", "<areaChart>", "<grouping val=\"standard\"/>"),
                ("bar", "<barChart>", "<barDir val=\"col\"/>"),
                ("barh", "<barChart>", "<barDir val=\"bar\"/>"),
                ("doughnut", "<doughnutChart>", "<holeSize val=\"50\"/>"),
                ("line", "<lineChart>", "<grouping val=\"standard\"/>"),
                ("pie", "<pieChart>", "<firstSliceAng val=\"0\"/>"),
                ("radar", "<radarChart>", "<radarStyle val=\"marker\"/>"),
                ("scatter", "<scatterChart>", "<scatterStyle val=\"lineMarker\"/>"),
            };
            foreach (var item in cases)
            {
                ChartSeries series = item.Type == "scatter"
                    ? new ChartSeries("B2:B4", xValues: "D2:D4", title: "Sales")
                    : new ChartSeries("B2:B4", categories: "A2:A4", title: "Sales");
                Chart chart = new(item.Type, [series], title: "T", anchor: "F2", style: 4);
                var (xlsx, xlsb) = WriteBoth(dir, "type-" + item.Type, ExtendedData(), [chart]);
                foreach (string path in new[] { xlsx, xlsb })
                {
                    string xml = ChartXml(path);
                    Assert.Contains(item.ChartXml, xml);
                    Assert.Contains(item.Extra, xml);
                    if (item.Type is "pie" or "doughnut")
                    {
                        Assert.Contains("<varyColors val=\"1\"/>", xml);
                    }
                    if (item.Type == "scatter")
                    {
                        Assert.Contains("<xVal>", xml);
                        Assert.Contains("<yVal>", xml);
                    }
                    AssertWellFormedXml(path, "xl/charts/chart1.xml");
                }
                Assert.Contains("numCache", ChartXml(xlsb));
                if (item.Type != "scatter")
                {
                    Assert.Contains("strCache", ChartXml(xlsb));
                }
                Assert.DoesNotContain("strCache", ChartXml(xlsx));
                Assert.DoesNotContain("numCache", ChartXml(xlsx));
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_WriteChartFormattingGroupingLabelsAxesAndMarkers()
    {
        string dir = NewTempDir();
        try
        {
            ChartSeries[] two = [
                new ChartSeries("B2:B4", titleCell: "B1", categories: "A2:A4"),
                new ChartSeries("C2:C4", titleCell: "C1", categories: "A2:A4"),
            ];
            Chart stacked = new("bar", two, grouping: "stacked", gapWidth: 40, title: "Stacked");
            Chart percent = new("area", two, grouping: "percent_stacked", title: "Percent");
            Chart axes = new(
                "line",
                two,
                title: "Axes",
                xAxis: new ChartAxis(title: "Quarter", gridlines: true, reverse: true),
                yAxis: new ChartAxis(title: "Value", minimum: 0, maximum: 40, majorUnit: 10, numberFormat: "0.0"));
            Chart axesHidden = new("barh", two, title: "Hidden", yAxis: new ChartAxis(visible: false, gridlines: false));
            Chart legend = new("bar", two, legend: new ChartLegend("bottom", overlay: true), title: "Legend");
            Chart noLegend = new("bar", two, legend: false, title: "NoLegend");
            Chart labels = new("bar", two, title: "Labels", dataLabels: new DataLabels("0", "outside_end", showCategory: true, showSeriesName: true));
            Chart showLabels = new("line", two, title: "ShowLabels", showDataLabels: true);
            Chart markers = new(
                "line",
                [
                    new ChartSeries("B2:B4", marker: new ChartMarker("square", 9)),
                    new ChartSeries("C2:C4", line: false, marker: new ChartMarker()),
                ],
                title: "Markers");
            Chart colours = new(
                "bar",
                [new ChartSeries("B2:B4", color: "00B050"), new ChartSeries("C2:C4", color: "7030A0")],
                title: "Colours");
            Chart formatting = new(
                "bar",
                [new ChartSeries("B2:B4", categories: "A2:A4")],
                title: "Fmt",
                gapWidth: 40,
                fill: "#FFFFFF",
                border: "#D9D9D9",
                plotFill: "#F7F9FC",
                fontSize: 9,
                fontColor: "#595959");
            Chart titleSize = new("bar", two, title: "Small title", titleSize: 12.25);
            Chart doughnut = new("doughnut", [new ChartSeries("B2:B4", categories: "A2:A4")], holeSize: 65, title: "Donut");

            void Check(string name, Chart chart, Action<string> verify)
            {
                var (xlsx, xlsb) = WriteBoth(dir, name, ExtendedData(), [chart]);
                foreach (string path in new[] { xlsx, xlsb })
                {
                    verify(ChartXml(path));
                    AssertWellFormedXml(path, "xl/charts/chart1.xml");
                }
            }

            Check("stacked", stacked, xml =>
            {
                Assert.Contains("<grouping val=\"stacked\"/>", xml);
                Assert.Contains("<gapWidth val=\"40\"/>", xml);
                Assert.Contains("<overlap val=\"100\"/>", xml);
            });
            Check("percent", percent, xml =>
            {
                Assert.Contains("<grouping val=\"percentStacked\"/>", xml);
                Assert.DoesNotContain("<overlap ", xml);
            });
            Check("axes", axes, xml =>
            {
                Assert.Contains("<orientation val=\"maxMin\"/>", xml);
                Assert.Contains("<max val=\"40\"/><min val=\"0\"/>", xml);
                Assert.Contains("<majorUnit val=\"10\"/>", xml);
                Assert.Contains("<numFmt formatCode=\"0.0\" sourceLinked=\"0\"/>", xml);
                Assert.Contains("<a:t>Quarter</a:t>", xml);
                Assert.Contains("<a:t>Value</a:t>", xml);
                Assert.Contains("<majorGridlines/>", xml);
            });
            Check("axes-hidden", axesHidden, xml =>
            {
                Assert.Contains("<delete val=\"1\"/>", xml);
                Assert.DoesNotContain("<majorGridlines/>", xml);
                Assert.Contains("<barDir val=\"bar\"/>", xml);
            });
            Check("legend", legend, xml =>
            {
                Assert.Contains("<legend><legendPos val=\"b\"/><overlay val=\"1\"/></legend>", xml);
            });
            Check("nolegend", noLegend, xml =>
            {
                Assert.DoesNotContain("<legend>", xml);
            });
            Check("labels", labels, xml =>
            {
                Assert.Contains("<numFmt formatCode=\"0\" sourceLinked=\"0\"/>", xml);
                Assert.Contains("<dLblPos val=\"outEnd\"/>", xml);
                Assert.Contains("<showCatName val=\"1\"/>", xml);
                Assert.Contains("<showSerName val=\"1\"/>", xml);
                Assert.Contains("<showVal val=\"1\"/>", xml);
            });
            Check("showlabels", showLabels, xml =>
            {
                Assert.Contains("<dLbls><showLegendKey val=\"0\"/><showVal val=\"1\"/><showCatName val=\"0\"/>", xml);
            });
            Check("markers", markers, xml =>
            {
                Assert.Contains("<marker><symbol val=\"square\"/><size val=\"9\"/>", xml);
                Assert.Contains("<a:ln w=\"19050\"><a:noFill/></a:ln>", xml);
                Assert.Contains("<marker><symbol val=\"circle\"/><size val=\"7\"/>", xml);
                if (xml.Contains("varyColors"))
                {
                    Assert.Equal(2, xml.Split("<smooth val=\"0\"/></ser>").Length - 1);
                }
                else
                {
                    Assert.DoesNotContain("<smooth val=\"0\"/>", xml);
                }
            });
            Check("colours", colours, xml =>
            {
                Assert.Contains("<a:srgbClr val=\"00B050\"/>", xml);
                Assert.Contains("<a:srgbClr val=\"7030A0\"/>", xml);
            });
            Check("formatting", formatting, xml =>
            {
                Assert.Contains("<gapWidth val=\"40\"/>", xml);
                XDocument document = XDocument.Parse(xml);
                List<string> children = document.Root!.Elements().Select(element => element.Name.LocalName).ToList();
                Assert.True(children.IndexOf("chart") < children.IndexOf("spPr"));
                Assert.True(children.IndexOf("spPr") < children.IndexOf("txPr"));
                Assert.Contains("<spPr><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"D9D9D9\"/></a:solidFill></a:ln></spPr>", xml);
                Assert.Contains("<txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"900\"><a:solidFill><a:srgbClr val=\"595959\"/></a:solidFill></a:defRPr></a:pPr>", xml);
                Assert.Contains("<spPr><a:solidFill><a:srgbClr val=\"F7F9FC\"/></a:solidFill><a:ln><a:noFill/></a:ln></spPr></plotArea>", xml);
            });
            Check("titlesize", titleSize, xml =>
            {
                Assert.Contains("<a:pPr><a:defRPr sz=\"1225\"", xml);
                Assert.Contains("<a:rPr lang=\"en-US\" sz=\"1225\"", xml);
                Assert.DoesNotContain("autoTitleDeleted", xml);
            });
            Check("doughnut", doughnut, xml =>
            {
                Assert.Contains("<doughnutChart>", xml);
                Assert.Contains("<holeSize val=\"65\"/>", xml);
            });
            Chart autoMulti = new("bar", [new ChartSeries("B2:B4"), new ChartSeries("C2:C4")]);
            Check("automulti", autoMulti, xml =>
            {
                Assert.DoesNotContain("<title>", xml);
                Assert.Contains("<chart><autoTitleDeleted val=\"0\"/><plotArea>", xml);
            });
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_WriteCombinedChartsSecondaryAxesTrendlinesAndErrorBars()
    {
        string dir = NewTempDir();
        try
        {
            Chart combo = new(
                "bar",
                [
                    new ChartSeries("B2:B4", categories: "A2:A4"),
                    new ChartSeries("C2:C4", categories: "A2:A4", chartType: "line", secondaryAxis: true),
                ],
                title: "Combo",
                y2Axis: new ChartAxis(title: "Totals"));
            var (comboXlsx, comboXlsb) = WriteBoth(dir, "combo", ExtendedData(), [combo]);
            foreach (string path in new[] { comboXlsx, comboXlsb })
            {
                string xml = ChartXml(path);
                Assert.True(xml.IndexOf("<barChart>", StringComparison.Ordinal) < xml.IndexOf("<lineChart>", StringComparison.Ordinal));
                Assert.Equal(2, xml.Split("<axId val=\"200\"/>").Length - 1);
                Assert.Contains("<crosses val=\"max\"/>", xml);
                Assert.Contains("<axPos val=\"r\"/>", xml);
                Assert.Contains("<idx val=\"0\"/>", xml);
                Assert.Contains("<idx val=\"1\"/>", xml);
                Assert.Contains("<a:t>Totals</a:t>", xml);
                AssertWellFormedXml(path, "xl/charts/chart1.xml");
            }

            Chart trend = new(
                "line",
                [
                    new ChartSeries(
                        "B2:B4",
                        categories: "A2:A4",
                        title: "Trend",
                        trendline: new Trendline("polynomial", order: 3, forward: 1, displayEquation: true, color: "#FF0000"),
                        errorBars: new ErrorBars("percentage", 10, direction: "plus", endCap: false)),
                ],
                title: "Trend");
            var (trendXlsx, trendXlsb) = WriteBoth(dir, "trend", ExtendedData(), [trend]);
            foreach (string path in new[] { trendXlsx, trendXlsb })
            {
                string xml = ChartXml(path);
                Assert.Contains("<trendlineType val=\"poly\"/><order val=\"3\"/><forward val=\"1\"/>", xml);
                Assert.Contains("<dispRSqr val=\"0\"/><dispEq val=\"1\"/></trendline>", xml);
                Assert.Contains("<errDir val=\"y\"/><errBarType val=\"plus\"/><errValType val=\"percentage\"/><noEndCap val=\"1\"/><val val=\"10\"/>", xml);
                Assert.Contains("<marker><symbol val=\"none\"/><spPr><a:ln><a:prstDash val=\"solid\"/></a:ln></spPr></marker>", xml);
                Assert.True(xml.IndexOf("<trendline>", StringComparison.Ordinal)
                    < xml.IndexOf("<errBars>", StringComparison.Ordinal));
                Assert.True(xml.IndexOf("<errBars>", StringComparison.Ordinal)
                    < xml.IndexOf("<cat>", StringComparison.Ordinal));
            }

            Chart scatter = new(
                "scatter",
                [
                    new ChartSeries(
                        "C2:C4",
                        xValues: "B2:B4",
                        errorBars: new ErrorBars("std_err", axis: "x"),
                        trendline: new Trendline("moving_average", period: 2)),
                ],
                title: "Scatter");
            var (scatterXlsx, scatterXlsb) = WriteBoth(dir, "scatter", ExtendedData(), [scatter]);
            foreach (string path in new[] { scatterXlsx, scatterXlsb })
            {
                string xml = ChartXml(path);
                Assert.Contains("<errDir val=\"x\"/>", xml);
                Assert.Contains("<period val=\"2\"/>", xml);
                Assert.True(xml.IndexOf("<errBars>", StringComparison.Ordinal) < xml.IndexOf("<xVal>", StringComparison.Ordinal));
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ChartSheetReferencesAreQuotedAndEscaped()
    {
        string dir = NewTempDir();
        try
        {
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string path = Path.Combine(dir, "amp." + extension);
                ExcelWriter writer = ExcelWriter.CreateWriter(path);
                using (writer)
                {
                    writer.AddSheet("Q&A");
                    writer.WriteSheet(
                        [["Q", "A", "B"], ["Q1", 10, 20], ["Q2", 30, 40]],
                        new SheetOptions
                        {
                            Charts =
                            [
                                new Chart("bar", [
                                    new ChartSeries("B2:B3", titleCell: "B1", categories: "A2:A3"),
                                    new ChartSeries("Other Sheet!C1:C2", categories: "Other Sheet!A1:A2"),
                                ]),
                            ],
                        },
                        headers: false);
                }
                string xml = ChartXml(path);
                Assert.Contains("<f>'Q&amp;A'!$B$2:$B$3</f>", xml);
                Assert.Contains("<f>'Q&amp;A'!B1</f>", xml);
                Assert.Contains("<f>'Other Sheet'!$C$1:$C$2</f>", xml);
                XDocument document = XDocument.Parse(xml);
                List<string> formulas = document.Descendants()
                    .Where(element => element.Name.LocalName == "f")
                    .Select(element => element.Value)
                    .ToList();
                Assert.Contains("'Q&A'!$B$2:$B$3", formulas);
                Assert.Contains("'Q&A'!B1", formulas);
                Assert.Contains("'Other Sheet'!$C$1:$C$2", formulas);
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ChartDrawingsMixWithImagesTablesAndComments()
    {
        string dir = NewTempDir();
        try
        {
            byte[] png = PngHeader(20, 10);
            object?[][] rows =
            [
                ["name", "qty"],
                ["a", 1],
                ["b", 2],
            ];
            Chart[] charts =
            [
                new Chart("bar", [new ChartSeries("B2:B3", categories: "A2:A3")], title: "One", anchor: "F2"),
                new Chart("line", [new ChartSeries("B2:B3", categories: "A2:A3")], title: "Two", anchor: "F20"),
            ];
            string xlsx = Path.Combine(dir, "mixed.xlsx");
            using (var writer = new XlsxWriter(xlsx))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(rows, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                    Charts = charts,
                    Images = [new Image(png, anchor: "K2"), new Image(png, anchor: "K20")],
                    Comments = new Dictionary<string, Comment> { ["A1"] = new Comment("note", "Jan") },
                    ThreadedComments = new Dictionary<string, ThreadedComment>
                    {
                        ["B1"] = new ThreadedComment("thread", "Ola"),
                    },
                }, headers: false);
            }
            string sheetXml = ReadEntryText(xlsx, "xl/worksheets/sheet1.xml");
            Assert.Contains("<drawing r:id=\"rId2\"/>", sheetXml);
            Assert.Contains("<legacyDrawing r:id=\"rId4\"/>", sheetXml);
            Assert.True(sheetXml.IndexOf("<drawing ", StringComparison.Ordinal) < sheetXml.IndexOf("<legacyDrawing ", StringComparison.Ordinal));
            Assert.True(sheetXml.IndexOf("<legacyDrawing ", StringComparison.Ordinal) < sheetXml.IndexOf("<tableParts ", StringComparison.Ordinal));
            string sheetRels = ReadEntryText(xlsx, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\"", sheetRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", sheetRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\"", sheetRels);
            Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\"", sheetRels);
            Assert.Contains("Id=\"rId5\" Type=\"" + ThreadedCommentParts.ThreadedRelationshipType + "\"", sheetRels);

            string drawing = ReadEntryText(xlsx, "xl/drawings/drawing1.xml");
            Assert.Contains("<cNvPr id=\"1\" name=\"Chart 1\"/>", drawing);
            Assert.Contains("<cNvPr id=\"2\" name=\"Chart 2\"/>", drawing);
            Assert.Contains("<cNvPr id=\"3\" name=\"Picture 3\"", drawing);
            Assert.Contains("<cNvPr id=\"4\" name=\"Picture 4\"", drawing);
            Assert.True(drawing.IndexOf("<c:chart r:id=\"rId1\"/>", StringComparison.Ordinal)
                < drawing.IndexOf("<c:chart r:id=\"rId2\"/>", StringComparison.Ordinal));
            Assert.True(drawing.IndexOf("<c:chart r:id=\"rId2\"/>", StringComparison.Ordinal)
                < drawing.IndexOf("<a:blip r:embed=\"rId3\"/>", StringComparison.Ordinal));
            string drawingRels = ReadEntryText(xlsx, "xl/drawings/_rels/drawing1.xml.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"", drawingRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart2.xml\"", drawingRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image1.png\"", drawingRels);
            Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image1.png\"", drawingRels);

            string xlsb = Path.Combine(dir, "mixed.xlsb");
            using (var writer = new XlsbWriter(xlsb))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(rows, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                    Charts = charts,
                    Images = [new Image(png, anchor: "K2"), new Image(png, anchor: "K20")],
                    Comments = new Dictionary<string, Comment> { ["A1"] = new Comment("note", "Jan") },
                    ThreadedComments = new Dictionary<string, ThreadedComment>
                    {
                        ["B1"] = new ThreadedComment("thread", "Ola"),
                    },
                }, headers: false);
            }
            Assert.Equal(drawing, ReadEntryText(xlsb, "xl/drawings/drawing1.xml"));
            Assert.Equal(drawingRels, ReadEntryText(xlsb, "xl/drawings/_rels/drawing1.xml.rels"));
            string xlsbRels = ReadEntryText(xlsb, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", xlsbRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\"", xlsbRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", xlsbRels);
            Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\"", xlsbRels);
            Assert.Contains("Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\"", xlsbRels);
            Assert.Contains("Id=\"rId6\" Type=\"" + ThreadedCommentParts.ThreadedRelationshipType + "\"", xlsbRels);
            byte[] sheetBin = ReadEntry(xlsb, "xl/worksheets/sheet1.bin");
            var records = ReadRecords(sheetBin);
            int drawingIndex = records.FindIndex(record => record.Id == 0x226);
            Assert.True(drawingIndex > 0);
            Assert.Equal("rId3", ReadWideString(sheetBin, records[drawingIndex].Offset));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ChartsValidateBeforeRowsAndWorkInNonMemoryAndStreams()
    {
        string dir = NewTempDir();
        try
        {
            string xlsx = Path.Combine(dir, "nonmemory.xlsx");
            using (var writer = new XlsxWriter(xlsx, InMemoryMode: false))
            {
                writer.AddSheet("Data");
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(SampleData(), new SheetOptions
                {
                    Charts = new Chart[] { null! },
                }, headers: false));
                writer.WriteSheet(SampleData(), new SheetOptions { Charts = SampleCharts() }, headers: false);
            }
            Assert.Contains("xl/charts/chart1.xml", ZipNames(xlsx));
            Assert.Contains("xl/drawings/drawing1.xml", ZipNames(xlsx));

            string xlsb = Path.Combine(dir, "invalid.xlsb");
            using (var writer = new XlsbWriter(xlsb))
            {
                writer.AddSheet("Data");
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(SampleData(), new SheetOptions
                {
                    Charts = new Chart[] { null! },
                }, headers: false));
                writer.WriteSheet(SampleData(), new SheetOptions { Charts = SampleCharts() }, headers: false);
            }
            Assert.Contains("xl/charts/chart1.xml", ZipNames(xlsb));

            var stream = new MemoryStream();
            using (var writer = new XlsxWriter(stream, leaveExcelArchiveOpen: true))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleData(), new SheetOptions { Charts = SampleCharts() }, headers: false);
            }
            using (var archive = new ZipArchive(new MemoryStream(stream.ToArray()), ZipArchiveMode.Read))
            {
                Assert.NotNull(archive.GetEntry("xl/charts/chart1.xml"));
                Assert.NotNull(archive.GetEntry("xl/charts/chart2.xml"));
                Assert.NotNull(archive.GetEntry("xl/drawings/drawing1.xml"));
                Assert.NotNull(archive.GetEntry("xl/theme/theme1.xml"));
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ChartSaveFailureIsAtomic()
    {
        string dir = NewTempDir();
        try
        {
            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string path = Path.Combine(dir, "atomic." + extension);
                File.WriteAllText(path, "SENTINEL", new UTF8Encoding(false));
                Assert.Throws<ArgumentException>(() =>
                {
                    using ExcelWriter writer = ExcelWriter.CreateWriter(path);
                    writer.AddSheet("Data");
                    writer.WriteSheet(new object?[][] { ["x", 1] }, new SheetOptions
                    {
                        Charts = [new Chart("bar", [new ChartSeries("B1:B1")], anchor: "Other!A1")],
                    }, headers: false);
                });
                Assert.Equal("SENTINEL", File.ReadAllText(path, Encoding.UTF8));
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
