using SpreadSheetTasks;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

/// <summary>
/// Automatic column widths measured with Calibri 11 advances (xlspy parity):
/// stored widths match xlspy's writer exactly for text, numbers and dates
/// (columns are still emitted explicitly at the default width).
/// </summary>
[Collection("Sequential")]
public class AutofitTests
{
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
    public void XlsxWriter_Autofit_TextWidthsMatchXlspy()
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
            Assert.Equal([10.71, 9.14, 13.57, 15.43], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_NumberAndDateWidthsMatchXlspy()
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
            Assert.Equal([10.14, 16.0, 9.14], ReadXlsxColWidths(path));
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
            // Bold header (6 × 14px) wins over the regular data text (6 × 13px).
            Assert.Equal([13.29], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_StyledSizesAndItalicMatchXlspy()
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
            Assert.Equal([17.0, 18.29, 15.57], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_FontFamiliesMatchXlspy()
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
            Assert.Equal([10.57, 12.29, 10.14, 9.71], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_Autofit_AdditionalFamiliesMatchXlspy()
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
            Assert.Equal([11.43, 13.57, 12.57, 12.29, 12.57, 12.29], ReadXlsxColWidths(path));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_Autofit_WidthsMatchXlspyAndOmitDefault()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(TextRows(), headers: true);
            }
            Assert.Equal([(0, 10.71), (1, 9.14), (2, 13.57), (3, 15.43)],
                ReadXlsbColWidths(path).Select(c => (c.Column, Math.Round(c.Width, 2))).ToList());
        }
        finally
        {
            File.Delete(path);
        }
    }
}
