using SpreadSheetTasks;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class PrintSettingsTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-print-" + Guid.NewGuid().ToString("N"));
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

    private static byte[] HexBytes(string hex)
        => Convert.FromHexString(hex.Replace(" ", string.Empty));

    private static PrintSettings FullSettings(string printArea = "A1:D20") => new(
        orientation: "landscape",
        paperSize: "A4",
        margins: new PageMargins(0.5, 0.6, 0.7, 0.8, 0.25, 0.35),
        printArea: printArea,
        repeatRows: "1:2",
        repeatColumns: "A:A",
        fitToWidth: 1,
        fitToHeight: 0,
        centerHorizontally: true,
        centerVertically: true,
        header: "&LReport&RPage &P of &N",
        footer: "&CFooter",
        rowBreaks: [10],
        colBreaks: [2]);

    [Fact]
    public void PageMargins_ValidatesAndDefaults()
    {
        var defaults = new PageMargins();
        Assert.Equal(0.7, defaults.Left);
        Assert.Equal(0.7, defaults.Right);
        Assert.Equal(0.75, defaults.Top);
        Assert.Equal(0.75, defaults.Bottom);
        Assert.Equal(0.3, defaults.Header);
        Assert.Equal(0.3, defaults.Footer);
        var custom = new PageMargins(left: 0.5, right: 0.6, top: 0.7, bottom: 0.8, header: 0.25, footer: 0.35);
        Assert.Equal(0.5, custom.Left);
        Assert.Throws<ArgumentException>(() => new PageMargins(left: -1));
        Assert.Throws<ArgumentException>(() => new PageMargins(right: 50.1));
        Assert.Throws<ArgumentException>(() => new PageMargins(top: double.NaN));
        Assert.Throws<ArgumentException>(() => new PageMargins(bottom: double.PositiveInfinity));
    }

    [Theory]
    [InlineData("portrait")]
    [InlineData("landscape")]
    public void PrintSettings_Orientations(string orientation)
    {
        Assert.Equal(orientation, new PrintSettings(orientation: orientation).Orientation);
    }

    [Fact]
    public void PrintSettings_ValidatesInputs()
    {
        Assert.Throws<ArgumentException>(() => new PrintSettings(orientation: "sideways"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(paperSize: "A9"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(paperSize: true));
        Assert.Throws<ArgumentException>(() => new PrintSettings(paperSize: 0));
        Assert.Throws<ArgumentException>(() => new PrintSettings(paperSize: 256));
        Assert.Throws<ArgumentException>(() => new PrintSettings(paperSize: new object()));
        Assert.Throws<ArgumentException>(() => new PrintSettings(repeatRows: "3:1"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(repeatRows: "1"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(repeatRows: "0:1"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(repeatRows: "a:b"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(repeatColumns: "1:2"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(repeatColumns: "B:A"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(repeatColumns: "A"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(printArea: ""));
        Assert.Throws<ArgumentException>(() => new PrintSettings(printArea: "A1:B2,C3:D4,E5:F6:"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(printArea: "B2:A1"));
        Assert.Throws<ArgumentException>(() => new PrintSettings(scale: 80, fitToWidth: 1));
        Assert.Throws<ArgumentException>(() => new PrintSettings(scale: 80, fitToHeight: 0));
        Assert.Throws<ArgumentException>(() => new PrintSettings(scale: 5));
        Assert.Throws<ArgumentException>(() => new PrintSettings(scale: 401));
        Assert.Throws<ArgumentException>(() => new PrintSettings(fitToWidth: -1));
        Assert.Throws<ArgumentException>(() => new PrintSettings(fitToHeight: 32768));
        Assert.Throws<ArgumentException>(() => new PrintSettings(header: new string('x', 256)));
        Assert.Throws<ArgumentException>(() => new PrintSettings(footer: new string('x', 256)));
        Assert.Throws<ArgumentException>(() => new PrintSettings(rowBreaks: [0]));
        Assert.Throws<ArgumentException>(() => new PrintSettings(rowBreaks: [1_048_576]));
        Assert.Throws<ArgumentException>(() => new PrintSettings(colBreaks: [16_384]));
        Assert.Throws<ArgumentException>(() => new PrintSettings(colBreaks: [0]));
    }

    [Fact]
    public void PrintSettings_NormalizesValues()
    {
        Assert.Equal(9, new PrintSettings(paperSize: "A4").PaperSize);
        Assert.Equal(10, new PrintSettings(paperSize: "A4 small").PaperSize);
        Assert.Equal(10, new PrintSettings(paperSize: "a4-small").PaperSize);
        Assert.Equal(37, new PrintSettings(paperSize: "envelope-monarch").PaperSize);
        Assert.Equal(5, new PrintSettings(paperSize: 5).PaperSize);
        Assert.Equal("B:C", new PrintSettings(repeatColumns: "b:c").RepeatColumns);
        Assert.Equal("A:B", new PrintSettings(repeatColumns: "a:b").RepeatColumns);
        Assert.Equal(["10", "20"], new PrintSettings(rowBreaks: [20, 10, 20]).RowBreaks!.Select(v => v.ToString(CultureInfo.InvariantCulture)));
        Assert.True(new PrintSettings(fitToWidth: 1).FitToPage);
        Assert.True(new PrintSettings(fitToHeight: 0).FitToPage);
        Assert.False(new PrintSettings(scale: 80).FitToPage);
        Assert.Null(new PrintSettings().RowBreaks);
        Assert.Empty(new PrintSettings(rowBreaks: []).RowBreaks!);
        Assert.Equal("'S'!$A$1", PrintSettingsWriterProbe.PrintArea("S", "A1"));
        Assert.Equal("'My ''Sheet'' Data'!$A$1:$B$2,'My ''Sheet'' Data'!$D$4", PrintSettingsWriterProbe.PrintArea("My 'Sheet' Data", "A1:B2,D4"));
        Assert.Equal("'Print'!$1:$2,'Print'!$A:$B", PrintSettingsWriterProbe.PrintTitles("Print", new PrintSettings(repeatRows: "1:2", repeatColumns: "a:b")));
        Assert.Null(PrintSettingsWriterProbe.PrintTitles("Print", new PrintSettings()));
    }

    // Small reflection-free probes through the public writer behavior are covered below;
    // this helper exercises internal formatting indirectly via a generated workbook.
    private static class PrintSettingsWriterProbe
    {
        public static string PrintArea(string sheet, string area)
        {
            string dir = NewTempDir();
            try
            {
                string path = Path.Combine(dir, "probe.xlsx");
                using (var writer = new XlsxWriter(path))
                {
                    writer.AddSheet(sheet);
                    writer.WriteSheet(new object?[][] { ["a"] },
                        new SheetOptions { PrintSettings = new PrintSettings(printArea: area) }, headers: false);
                }
                XDocument workbook = LoadXmlEntry(path, "xl/workbook.xml");
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                return workbook.Root!.Element(ns + "definedNames")!.Element(ns + "definedName")!.Value;
            }
            finally
            {
                Directory.Delete(dir, recursive: true);
            }
        }

        public static string? PrintTitles(string sheet, PrintSettings settings)
        {
            string dir = NewTempDir();
            try
            {
                string path = Path.Combine(dir, "probe.xlsx");
                using (var writer = new XlsxWriter(path))
                {
                    writer.AddSheet(sheet);
                    writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions { PrintSettings = settings }, headers: false);
                }
                XDocument workbook = LoadXmlEntry(path, "xl/workbook.xml");
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                return workbook.Root!.Element(ns + "definedNames")?.Elements(ns + "definedName")
                    .SingleOrDefault(e => e.Attribute("name")!.Value == "_xlnm.Print_Titles")?.Value;
            }
            finally
            {
                Directory.Delete(dir, recursive: true);
            }
        }
    }

    [Fact]
    public void XlsxWriter_WritesFullPrintSettings()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "print.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Print");
                writer.WriteSheet(new object?[][]
                {
                    ["h", "x"],
                    [1, 2],
                }, new SheetOptions { PrintSettings = FullSettings() }, headers: false);
                writer.AddSheet("Plain");
                writer.WriteSheet(new object?[][] { ["y"] }, headers: false);
            }

            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XElement root = sheet.Root!;
            Assert.NotNull(root.Element(ns + "sheetPr")!.Element(ns + "pageSetUpPr"));
            Assert.Equal("1", root.Element(ns + "sheetPr")!.Element(ns + "pageSetUpPr")!.Attribute("fitToPage")!.Value);

            XElement printOptions = root.Element(ns + "printOptions")!;
            Assert.Equal("1", printOptions.Attribute("horizontalCentered")!.Value);
            Assert.Equal("1", printOptions.Attribute("verticalCentered")!.Value);

            XElement margins = root.Element(ns + "pageMargins")!;
            Assert.Equal("0.5", margins.Attribute("left")!.Value);
            Assert.Equal("0.6", margins.Attribute("right")!.Value);
            Assert.Equal("0.7", margins.Attribute("top")!.Value);
            Assert.Equal("0.8", margins.Attribute("bottom")!.Value);
            Assert.Equal("0.25", margins.Attribute("header")!.Value);
            Assert.Equal("0.35", margins.Attribute("footer")!.Value);

            XElement setup = root.Element(ns + "pageSetup")!;
            Assert.Equal("9", setup.Attribute("paperSize")!.Value);
            Assert.Equal("1", setup.Attribute("fitToWidth")!.Value);
            Assert.Equal("0", setup.Attribute("fitToHeight")!.Value);
            Assert.Equal("landscape", setup.Attribute("orientation")!.Value);
            Assert.Null(setup.Attribute("scale"));

            XElement headerFooter = root.Element(ns + "headerFooter")!;
            Assert.Equal("&LReport&RPage &P of &N", headerFooter.Element(ns + "oddHeader")!.Value);
            Assert.Equal("&CFooter", headerFooter.Element(ns + "oddFooter")!.Value);

            XElement rowBreaks = root.Element(ns + "rowBreaks")!;
            Assert.Equal("1", rowBreaks.Attribute("count")!.Value);
            Assert.Equal("1", rowBreaks.Attribute("manualBreakCount")!.Value);
            XElement rowBreak = rowBreaks.Element(ns + "brk")!;
            Assert.Equal("10", rowBreak.Attribute("id")!.Value);
            Assert.Equal("16383", rowBreak.Attribute("max")!.Value);
            Assert.Equal("1", rowBreak.Attribute("man")!.Value);

            XElement colBreaks = root.Element(ns + "colBreaks")!;
            Assert.Equal("1", colBreaks.Attribute("count")!.Value);
            XElement colBreak = colBreaks.Element(ns + "brk")!;
            Assert.Equal("2", colBreak.Attribute("id")!.Value);
            Assert.Equal("1048575", colBreak.Attribute("max")!.Value);

            var names = root.Elements().Select(e => e.Name.LocalName).ToList();
            Assert.True(names.IndexOf("printOptions") < names.IndexOf("pageMargins"));
            Assert.True(names.IndexOf("pageMargins") < names.IndexOf("pageSetup"));
            Assert.True(names.IndexOf("pageSetup") < names.IndexOf("headerFooter"));
            Assert.True(names.IndexOf("headerFooter") < names.IndexOf("rowBreaks"));
            Assert.True(names.IndexOf("rowBreaks") < names.IndexOf("colBreaks"));

            XDocument workbook = LoadXmlEntry(path, "xl/workbook.xml");
            var definedNames = workbook.Root!.Element(ns + "definedNames")!.Elements(ns + "definedName").ToList();
            Assert.Equal(2, definedNames.Count);
            Assert.Equal("_xlnm.Print_Area", definedNames[0].Attribute("name")!.Value);
            Assert.Equal("0", definedNames[0].Attribute("localSheetId")!.Value);
            Assert.Equal("'Print'!$A$1:$D$20", definedNames[0].Value);
            Assert.Equal("_xlnm.Print_Titles", definedNames[1].Attribute("name")!.Value);
            Assert.Equal("0", definedNames[1].Attribute("localSheetId")!.Value);
            Assert.Equal("'Print'!$1:$2,'Print'!$A:$A", definedNames[1].Value);

            XDocument plain = LoadXmlEntry(path, "xl/worksheets/sheet2.xml");
            Assert.Null(plain.Root!.Element(ns + "sheetPr"));
            Assert.Null(plain.Root!.Element(ns + "printOptions"));
            Assert.Null(plain.Root!.Element(ns + "pageSetup"));
            Assert.Null(plain.Root!.Element(ns + "headerFooter"));
            Assert.Null(plain.Root!.Element(ns + "rowBreaks"));
            Assert.Equal("0.7", plain.Root!.Element(ns + "pageMargins")!.Attribute("left")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_ScaleAndTabColorOrderAndMultiRangePrintArea()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "scale.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Q1 Sales");
                writer.WriteSheet(new object?[][]
                {
                    ["a", "b"],
                    ["c", "d"],
                }, new SheetOptions
                {
                    AutoFilter = true,
                    TabColor = "#C00000",
                    PrintSettings = new PrintSettings(
                        printArea: "A1:B2,D4:E5",
                        scale: 80,
                        paperSize: "letter",
                        repeatColumns: "B:C"),
                }, headers: false);
            }
            string sheetXml = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/sheet1.xml"));
            Assert.Contains("<sheetPr><tabColor rgb=\"FFC00000\"/></sheetPr>", sheetXml);
            Assert.DoesNotContain("fitToPage", sheetXml);
            Assert.Contains("<pageSetup paperSize=\"1\" scale=\"80\"/>", sheetXml);
            Assert.DoesNotContain("printOptions", sheetXml);

            XDocument workbook = LoadXmlEntry(path, "xl/workbook.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var names = workbook.Root!.Element(ns + "definedNames")!.Elements(ns + "definedName").ToList();
            Assert.Equal(3, names.Count);
            Assert.Equal("_xlnm._FilterDatabase", names[0].Attribute("name")!.Value);
            Assert.Equal("'Q1 Sales'!$A$1:$B$2", names[0].Value);
            Assert.Equal("_xlnm.Print_Area", names[1].Attribute("name")!.Value);
            Assert.Equal("'Q1 Sales'!$A$1:$B$2,'Q1 Sales'!$D$4:$E$5", names[1].Value);
            Assert.Equal("_xlnm.Print_Titles", names[2].Attribute("name")!.Value);
            Assert.Equal("'Q1 Sales'!$B:$C", names[2].Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_FitToPageWithTabColorKeepsOrderAndStreamingMode()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "streamed.xlsx");
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                writer.AddSheet("Report");
                writer.WriteSheet(new object?[][] { ["a", "b"], [1, 2] }, new SheetOptions
                {
                    TabColor = "#00AA00",
                    PrintSettings = new PrintSettings(
                        fitToWidth: 1,
                        orientation: "portrait",
                        header: "&LReport",
                        margins: new PageMargins(left: 1.0, right: 1.0)),
                }, headers: false);
            }
            string sheetXml = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/sheet1.xml"));
            Assert.Contains("<sheetPr><tabColor rgb=\"FF00AA00\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>", sheetXml);
            Assert.Contains("<pageMargins left=\"1\" right=\"1\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>", sheetXml);
            Assert.Contains("<pageSetup fitToWidth=\"1\" fitToHeight=\"1\" orientation=\"portrait\"/>", sheetXml);
            Assert.Contains("<headerFooter><oddHeader>&amp;LReport</oddHeader></headerFooter>", sheetXml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_HeaderFooterEscapingAndEmptyHeaderWritten()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "escape.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions
                {
                    PrintSettings = new PrintSettings(header: "A & B < C > D", footer: ""),
                }, headers: false);
            }
            string xml = System.Text.Encoding.UTF8.GetString(ReadEntry(path, "xl/worksheets/sheet1.xml"));
            Assert.Contains("<headerFooter><oddHeader>A &amp; B &lt; C &gt; D</oddHeader><oddFooter></oddFooter></headerFooter>", xml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_PrintRecordsMatchExcelAndXlspy()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "print.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Print");
                writer.WriteSheet(new object?[][] { ["h1", "h2", "h3", "h4"] }.Concat(
                    Enumerable.Range(0, 30).Select(i => new object?[] { i, i, i, i })).ToArray(),
                    new SheetOptions { PrintSettings = FullSettings() }, headers: false);
            }

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            var records = ReadRecords(sheet);
            var payloads = records.GroupBy(r => r.Id).ToDictionary(g => g.Key, g => g.Last());
            byte[] Payload(int id)
            {
                var r = payloads[id];
                return sheet[r.Offset..(r.Offset + r.Length)];
            }

            Assert.Equal(HexBytes("13 00"), Payload(0x1DD));
            Assert.Equal(HexBytes(
                "00 00 00 00 00 00 e0 3f 33 33 33 33 33 33 e3 3f 66 66 66 66 66 66 e6 3f " +
                "9a 99 99 99 99 99 e9 3f 00 00 00 00 00 00 d0 3f 66 66 66 66 66 66 d6 3f"), Payload(0x1DC));
            Assert.Equal(HexBytes(
                "09 00 00 00 64 00 00 00 58 02 00 00 58 02 00 00 01 00 00 00 01 00 00 00 " +
                "01 00 00 00 00 00 00 00 02 00 ff ff ff ff"), Payload(0x1DE));
            Assert.Equal(HexBytes("01 00 00 00 01 00 00 00"), Payload(0x188));
            Assert.Equal(HexBytes("01 00 00 00 01 00 00 00"), Payload(0x18A));
            var breaks = records.Where(r => r.Id == 0x18C).Select(r => sheet[r.Offset..(r.Offset + r.Length)]).ToList();
            Assert.Equal(HexBytes("0a 00 00 00 00 00 00 00 ff 3f 00 00 01 00 00 00 00 00 00 00"), breaks[0]);
            Assert.Equal(HexBytes("02 00 00 00 00 00 00 00 ff ff 0f 00 01 00 00 00 00 00 00 00"), breaks[1]);

            byte[] hf = Payload(0x1DF);
            Assert.Equal((ushort)0x0C, BitConverter.ToUInt16(hf, 0));
            string header = ReadNullableWide(hf, 2, out int offset);
            string footer = ReadNullableWide(hf, offset, out offset);
            Assert.Equal("&LReport&RPage &P of &N", header);
            Assert.Equal("&CFooter", footer);
            Assert.Equal(Enumerable.Repeat((byte)0xFF, 16), hf[offset..]);
            Assert.Contains(records, r => r.Id == 0x1E0);

            var kinds = records.Select(r => r.Id).ToList();
            int[] order = [0x1DD, 0x1DC, 0x1DE, 0x1DF, 0x1E0, 0x188, 0x189, 0x18A, 0x18B];
            Assert.Equal(order, kinds.Where(kind => order.Contains(kind)).ToArray());

            var wsProp = records.First(r => r.Id == 0x93);
            Assert.True((sheet[wsProp.Offset + 1] & 0x01) != 0);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_PrintNamesMatchXlspyTokens()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "print.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Print");
                writer.WriteSheet(new object?[][] { ["h1", "h2", "h3", "h4"] }.Concat(
                    Enumerable.Range(0, 30).Select(i => new object?[] { i, i, i, i })).ToArray(),
                    new SheetOptions { PrintSettings = FullSettings() }, headers: false);
            }

            byte[] workbook = ReadEntry(path, "xl/workbook.bin");
            var records = ReadRecords(workbook);
            var names = new List<(uint Flags, int Scope, string Name, byte[] Tokens)>();
            foreach (var record in records.Where(r => r.Id == 0x27))
            {
                byte[] payload = workbook[record.Offset..(record.Offset + record.Length)];
                uint flags = BitConverter.ToUInt32(payload, 0);
                int scope = (int)BitConverter.ToUInt32(payload, 5);
                string name = ReadNullableWide(payload, 9, out int offset);
                uint cce = BitConverter.ToUInt32(payload, offset);
                names.Add((flags, scope, name, payload[(offset + 4)..(offset + 4 + (int)cce)]));
            }
            Assert.Equal(2, names.Count);
            Assert.Equal((0x20u, 0, "Print_Area"), (names[0].Flags, names[0].Scope, names[0].Name));
            Assert.Equal(HexBytes("3b 00 00 00 00 00 00 13 00 00 00 00 00 03 00"), names[0].Tokens);
            Assert.Equal((0x20u, 0, "Print_Titles"), (names[1].Flags, names[1].Scope, names[1].Name));
            Assert.Equal(HexBytes(
                "3b 00 00 00 00 00 00 01 00 00 00 00 00 ff 3f " +
                "3b 00 00 00 00 00 00 ff ff 0f 00 00 00 00 00 10"), names[1].Tokens);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_PrintSettingsDefaultsMatchNoSettings()
    {
        string dir = NewTempDir();
        try
        {
            string plain = Path.Combine(dir, "plain.xlsb");
            string defaults = Path.Combine(dir, "defaults.xlsb");
            using (var writer = new XlsbWriter(plain))
            {
                writer.AddSheet("Print");
                writer.WriteSheet(new object?[][] { ["a"] }, headers: false);
            }
            using (var writer = new XlsbWriter(defaults))
            {
                writer.AddSheet("Print");
                writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions
                {
                    PrintSettings = new PrintSettings(),
                }, headers: false);
            }
            Assert.Equal(ReadEntry(plain, "xl/worksheets/sheet1.bin"), ReadEntry(defaults, "xl/worksheets/sheet1.bin"));
            Assert.Equal(ReadEntry(plain, "xl/workbook.bin"), ReadEntry(defaults, "xl/workbook.bin"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_PageSetupDefaultsAndOmission()
    {
        string dir = NewTempDir();
        try
        {
            byte[]? PageSetup(PrintSettings settings, string name)
            {
                string path = Path.Combine(dir, name + ".xlsb");
                using (var writer = new XlsbWriter(path))
                {
                    writer.AddSheet("Print");
                    writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions { PrintSettings = settings }, headers: false);
                }
                byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
                var record = ReadRecords(sheet).SingleOrDefault(r => r.Id == 0x1DE);
                if (record.Length == 0) return null;
                return sheet[record.Offset..(record.Offset + record.Length)];
            }

            Assert.Equal(HexBytes(
                "01 00 00 00 50 00 00 00 58 02 00 00 58 02 00 00 01 00 00 00 01 00 00 00 " +
                "01 00 00 00 01 00 00 00 40 00 ff ff ff ff"), PageSetup(new PrintSettings(scale: 80), "scale"));
            byte[] portrait = PageSetup(new PrintSettings(orientation: "portrait"), "portrait")!;
            Assert.Equal(new byte[] { 0, 0 }, portrait[32..34]);
            Assert.Null(PageSetup(new PrintSettings(header: "&COnly"), "header"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_MultiRangePrintAreaAndTitleTokensMatchXlspy()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "areas.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("S1");
                writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions
                {
                    PrintSettings = new PrintSettings(printArea: "A1", repeatRows: "1:2", repeatColumns: "A:B"),
                }, headers: false);
                writer.AddSheet("S2");
                writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions
                {
                    PrintSettings = new PrintSettings(printArea: "A1:B2,D4:E5,F6"),
                }, headers: false);
            }
            byte[] workbook = ReadEntry(path, "xl/workbook.bin");
            var records = ReadRecords(workbook);
            var names = new List<(string Name, int Scope, byte[] Tokens)>();
            foreach (var record in records.Where(r => r.Id == 0x27))
            {
                byte[] payload = workbook[record.Offset..(record.Offset + record.Length)];
                int scope = (int)BitConverter.ToUInt32(payload, 5);
                string name = ReadNullableWide(payload, 9, out int offset);
                uint cce = BitConverter.ToUInt32(payload, offset);
                names.Add((name, scope, payload[(offset + 4)..(offset + 4 + (int)cce)]));
            }
            Assert.Equal(("Print_Area", 0), (names[0].Name, names[0].Scope));
            Assert.Equal(HexBytes("3a 00 00 00 00 00 00 00 00"), names[0].Tokens);
            Assert.Equal(("Print_Titles", 0), (names[1].Name, names[1].Scope));
            Assert.Equal(HexBytes(
                "3b 00 00 00 00 00 00 01 00 00 00 00 00 ff 3f " +
                "3b 00 00 00 00 00 00 ff ff 0f 00 00 00 01 00 10"), names[1].Tokens);
            Assert.Equal(("Print_Area", 1), (names[2].Name, names[2].Scope));
            Assert.Equal(HexBytes(
                "3b 01 00 00 00 00 00 01 00 00 00 00 00 01 00 " +
                "3b 01 00 03 00 00 00 04 00 00 00 03 00 04 00 10 " +
                "3a 01 00 05 00 00 00 05 00 10"), names[2].Tokens);

            var extSheet = records.Single(r => r.Id == 0x16A);
            byte[] extPayload = workbook[extSheet.Offset..(extSheet.Offset + extSheet.Length)];
            Assert.Equal(2u, BitConverter.ToUInt32(extPayload, 0));
            Assert.Equal(28, extPayload.Length);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_CombinesFilterAndPrintNamesInXtiOrder()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "combined.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["h1", "h2"],
                    [1, 2],
                    [3, 4],
                }, new SheetOptions
                {
                    AutoFilter = true,
                    PrintSettings = new PrintSettings(printArea: "A1:B3"),
                }, headers: false);
                writer.AddSheet("Other");
                writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    PrintSettings = new PrintSettings(printArea: "A1"),
                }, headers: false);
            }
            byte[] workbook = ReadEntry(path, "xl/workbook.bin");
            var records = ReadRecords(workbook);
            var extSheet = records.Single(r => r.Id == 0x16A);
            byte[] extPayload = workbook[extSheet.Offset..(extSheet.Offset + extSheet.Length)];
            Assert.Equal(2u, BitConverter.ToUInt32(extPayload, 0));
            Assert.Equal(0, BitConverter.ToInt32(extPayload, 8));
            Assert.Equal(1, BitConverter.ToInt32(extPayload, 24));

            var names = new List<(string Name, int Scope, byte[] Tokens)>();
            foreach (var record in records.Where(r => r.Id == 0x27))
            {
                byte[] payload = workbook[record.Offset..(record.Offset + record.Length)];
                int scope = (int)BitConverter.ToUInt32(payload, 5);
                string name = ReadNullableWide(payload, 9, out int offset);
                uint cce = BitConverter.ToUInt32(payload, offset);
                names.Add((name, scope, payload[(offset + 4)..(offset + 4 + (int)cce)]));
            }
            Assert.Equal(["_FilterDatabase", "Print_Area", "Print_Area"], names.Select(n => n.Name));
            Assert.Equal([0, 0, 1], names.Select(n => n.Scope));
            Assert.Equal(0, names[0].Tokens[1]);
            Assert.Equal(0, names[1].Tokens[1]);
            Assert.Equal(1, names[2].Tokens[1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
