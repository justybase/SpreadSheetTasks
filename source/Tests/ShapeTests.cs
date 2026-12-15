using SpreadSheetTasks;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class ShapeTests
{
    private static string ReadEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static Shape[] SampleShapes() =>
    [
        new Shape("A4", width: 240, height: 60, kind: "round",
            text: "Sales overview", fill: "#183C52", fontColor: "#FFFFFF", bold: true, valign: "center"),
        new Shape("B6", width: 100, height: 40, kind: "textbox",
            text: "live\nvalue", linkCell: "B2", line: "#FF0000", name: "KPI card"),
        new Shape("C6", kind: "ellipse"),
    ];

    [Fact]
    public void Shape_ValidatesArguments()
    {
        Assert.Throws<ArgumentException>(() => new Shape("A1:B2"));
        Assert.Throws<ArgumentException>(() => new Shape("A1", width: 0));
        Assert.Throws<ArgumentException>(() => new Shape("A1", kind: "star"));
        Assert.Throws<ArgumentException>(() => new Shape("A1", fill: "blue"));
        Assert.Throws<ArgumentException>(() => new Shape("A1", fontSize: 500));
        Assert.Throws<ArgumentException>(() => new Shape("A1", linkCell: "B2:C3"));
        Assert.Throws<ArgumentException>(() => new Shape("A1", name: ""));
    }

    [Fact]
    public void XlsxWriter_Shapes_EmitDrawingFrames()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["Region", "Sales"], ["North", 120] },
                    new SheetOptions { Shapes = SampleShapes() }, headers: false);
            }

            string drawing = ReadEntry(path, "xl/drawings/drawing1.xml");
            Assert.Contains("<oneCellAnchor><from><col>0</col><colOff>0</colOff><row>3</row>", drawing);
            Assert.Contains("cx=\"2286000\" cy=\"571500\"", drawing);
            Assert.Contains("<sp macro=\"\"><nvSpPr><cNvPr id=\"1\" name=\"Shape 1\"/>", drawing);
            Assert.Contains("<a:prstGeom prst=\"roundRect\">", drawing);
            Assert.Contains("<a:solidFill><a:srgbClr val=\"183C52\"/></a:solidFill>", drawing);
            Assert.Contains("<a:t>Sales overview</a:t>", drawing);
            Assert.Contains("sz=\"1100\" b=\"1\"", drawing);
            Assert.Contains("name=\"KPI card\"", drawing);
            Assert.Contains("txBox=\"1\"", drawing);
            Assert.Contains("textlink=\"$B$2\"", drawing);
            Assert.Contains("type=\"TxLink\"", drawing);
            Assert.Contains("<a:prstGeom prst=\"ellipse\">", drawing);
            Assert.Contains("<a:noFill/>", drawing);
            string sheet = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<drawing", sheet);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_Shapes_EmitDrawingFrames()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["Region", "Sales"], ["North", 120] },
                    new SheetOptions { Shapes = SampleShapes() }, headers: false);
            }

            string drawing = ReadEntry(path, "xl/drawings/drawing1.xml");
            Assert.Contains("<sp macro=\"\">", drawing);
            Assert.Contains("Sales overview", drawing);
            Assert.Contains("textlink=\"$B$2\"", drawing);
            string contentTypes = ReadEntry(path, "[Content_Types].xml");
            Assert.Contains("/xl/drawings/drawing1.xml", contentTypes);
        }
        finally
        {
            File.Delete(path);
        }
    }
}
