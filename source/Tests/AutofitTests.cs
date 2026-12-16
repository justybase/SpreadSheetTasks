using SpreadSheetTasks;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

/// <summary>
/// Automatic column widths: the default build uses the simplified length
/// estimator; <c>-p:UseExactFontMetrics=true</c> enables exact xlspy font
/// metrics (assertions pick the matching expected widths). Columns are still
/// emitted explicitly at the default width.
/// </summary>
[Collection("Sequential")]
public class AutofitTests
{
    private static double W(double exact, double simplified)
    {
#if EXACT_FONT_METRICS
        return exact;
#else
        return simplified;
#endif
    }

    private static List<double> ReadXlsxColWidths(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        XDocument document = XDocument.Load(stream);
        XNamespace ns = document.Root!.Name.Namespace;
        return document.Root!.Element(ns + "cols")!.Elements(ns + "col")
            .Select(col => double.Parse(col.Attribute("width")!.Value, System.Globalization.CultureInfo.InvariantCulture))
            .ToList();
    }

    private static List<(int Column, double Width)> ReadXlsbColWidths(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry("xl/worksheets/sheet1.bin")!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        byte[] data = memory.ToArray();
        var result = new List<(int, double)>();
        int i = 0;
        while (i < data.Length)
        {
            int id = ReadVarint(data, ref i);
            int length = ReadVarint(data, ref i);
            if (id == 0x3C && length >= 12)
            {
                int column = BitConverter.ToInt32(data, i);
                uint coldx = BitConverter.ToUInt32(data, i + 8);
                result.Add((column, coldx / 256.0));
            }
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

    private static object?[][] TextRows() =>
    [
        ["Region", "Sales", "Note", "Code"],
        ["North", "iiii", "WWWW wide", "zażółć gęślą jaźń"],
        ["South-east", "x", "a", "12345.678"],
        ["i", "MMMM", "short", "0"],
    ];

    [Fact]
    public void XlsxWriter_Autofit_TextWidths()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(TextRows(), headers: true);
            }
            // Column 2 ("Sales"/"MMMM") measures below the default width, stored as 9.14.
            Assert.Equal([W(10.71, 14.5), W(9.14, 9.14), W(13.57, 13.25), W(15.43, 23.25)],
                ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_NumberAndDateWidths()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Amount", "When", "Flag"],
                    [12345.678, new DateTime(2024, 1, 2), true],
                    [-42, new DateTime(2024, 12, 31), false],
                    [0.25, new DateTime(1999, 6, 15), true],
                }, headers: true);
            }
            Assert.Equal([W(10.14, 13.25), W(16.0, 16.0), W(9.14, 9.5)], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_HeaderMeasuredBold()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            var table = new System.Data.DataTable();
            table.Columns.Add("WWWWWW", typeof(string));
            table.Rows.Add("WWWWWW");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(table.CreateDataReader(), headers: true);
            }
            // Bold header (6 characters) wins over the regular data text.
            Assert.Equal([W(13.29, 9.88)], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_StyledSizesAndItalic()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(size: 16) }),
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(size: 16, italic: true) }),
                        new StyledCell("WWWW", new CellStyle { Font = new Font(size: 20, bold: true) }),
                    ],
                }, headers: false);
            }
            Assert.Equal([W(17.0, 12.91), W(18.29, 13.24), W(15.57, 11.55)], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_FontFamilies()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Arial") }),
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Arial", bold: true) }),
                        new StyledCell("Region", new CellStyle { Font = new Font(name: "Arial", size: 14) }),
                        new StyledCell("Region", new CellStyle { Font = new Font(name: "Bookman Old Style") }),
                    ],
                }, headers: false);
            }
            Assert.Equal([W(10.57, 9.5), W(12.29, 9.88), W(10.14, 11.55), W(9.71, 9.5)],
                ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_AdditionalFamilies()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Aptos") }),
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Georgia") }),
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Verdana") }),
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Segoe UI") }),
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Comic Sans MS") }),
                        new StyledCell("MMMMMM", new CellStyle { Font = new Font(name: "Calibri Light") }),
                    ],
                }, headers: false);
            }
            Assert.Equal(
                [W(11.43, 9.5), W(13.57, 9.5), W(12.57, 9.5), W(12.29, 9.5), W(12.57, 9.5), W(12.29, 9.5)],
                ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_Autofit_WidthsAndOmitDefault()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(TextRows(), headers: true);
            }
            Assert.Equal([(0, W(10.71, 14.5)), (1, W(9.14, 9.14)), (2, W(13.57, 13.25)), (3, W(15.43, 23.25))],
                ReadXlsbColWidths(path).Select(c => (c.Column, Math.Round(c.Width, 2))).ToList());
        }
        finally
        {
            File.Delete(path);
        }
    }
}
