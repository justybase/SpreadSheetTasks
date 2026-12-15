using SpreadSheetTasks;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class SlicerTests
{
    private static string ReadEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static object?[][] SalesRows() =>
    [
        ["Region", "Sales"],
        ["North", 120],
        ["South", 90],
        ["East", 75],
    ];

    [Fact]
    public void Slicer_ValidatesArguments()
    {
        Assert.Throws<ArgumentException>(() => new Slicer("", "Region"));
        Assert.Throws<ArgumentException>(() => new Slicer("SalesTable", "Region", anchor: "A1:B2"));
        Assert.Throws<ArgumentException>(() => new Slicer("SalesTable", "Region", width: 0));
        Assert.Throws<ArgumentException>(() => new Slicer("SalesTable", "Region", columns: 0));
        var slicer = new Slicer("SalesTable", "Region");
        Assert.Equal("Region", slicer.DisplayName);
        Assert.Equal("Region", slicer.DisplayCaption);
        Assert.Equal("Slicer_Region", slicer.CacheName);
    }

    [Fact]
    public void XlsxWriter_TableSlicer_WritesPartsAndDrawing()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SalesRows(), new SheetOptions
                {
                    Tables = [new ExcelTable("SalesTable", "A1:B4")],
                    Slicers =
                    [
                        new Slicer("SalesTable", "Region", anchor: "D2",
                            width: 160, height: 200, caption: "Region"),
                    ],
                }, headers: false);
            }

            string slicerPart = ReadEntry(path, "xl/slicers/slicer1.xml");
            Assert.Contains("<slicer name=\"Region\" cache=\"Slicer_Region\" caption=\"Region\" rowHeight=\"241300\"/>", slicerPart);

            string cachePart = ReadEntry(path, "xl/slicerCaches/slicerCache1.xml");
            Assert.Contains("name=\"Slicer_Region\" sourceName=\"Region\"", cachePart);
            Assert.Contains("<x15:tableSlicerCache tableId=\"1\" column=\"1\"/>", cachePart);

            string drawing = ReadEntry(path, "xl/drawings/drawing1.xml");
            Assert.Contains("<sle:slicer", drawing);
            Assert.Contains("Table slicers are not supported in this version of Excel", drawing);

            string sheet = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<extLst>", sheet);
            Assert.Contains("<x14:slicerList><x14:slicer r:id=\"rId", sheet);

            string workbook = ReadEntry(path, "xl/workbook.xml");
            Assert.Contains("<definedName name=\"Slicer_Region\">#N/A</definedName>", workbook);
            Assert.Contains("<x15:slicerCaches><x14:slicerCache r:id=\"rId", workbook);

            string contentTypes = ReadEntry(path, "[Content_Types].xml");
            Assert.Contains("/xl/slicers/slicer1.xml", contentTypes);
            Assert.Contains("application/vnd.ms-excel.slicer+xml", contentTypes);
            Assert.Contains("/xl/slicerCaches/slicerCache1.xml", contentTypes);
            Assert.Contains("application/vnd.ms-excel.slicerCache+xml", contentTypes);

            string sheetRels = ReadEntry(path, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("relationships/slicer\" Target=\"../slicers/slicer1.xml\"", sheetRels);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Slicer_UnknownColumnThrows()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using var writer = new XlsxWriter(path);
            writer.AddSheet("Data");
            var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(SalesRows(), new SheetOptions
            {
                Tables = [new ExcelTable("SalesTable", "A1:B4")],
                Slicers = [new Slicer("SalesTable", "Nope")],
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
    public void XlsbWriter_TableSlicers_RefusedForNow()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using var writer = new XlsbWriter(path);
            writer.AddSheet("Data");
            Assert.Throws<UnsupportedFeatureException>(() => writer.WriteSheet(SalesRows(), new SheetOptions
            {
                Tables = [new ExcelTable("SalesTable", "A1:B4")],
                Slicers = [new Slicer("SalesTable", "Region")],
            }, headers: false));
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }
}
