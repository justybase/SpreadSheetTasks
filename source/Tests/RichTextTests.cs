using SpreadSheetTasks;
using System.Data;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class RichTextTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-richtext-" + Guid.NewGuid().ToString("N"));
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

    private static string ReadTextEntry(string path, string name)
        => Encoding.UTF8.GetString(ReadEntry(path, name));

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

    private static object?[][] RichRows() =>
    [
        ["Header"],
        [new CellRichText(
            "Total: ",
            new TextBlock(new InlineFont(bold: true, color: "C00000", size: 14), "1 234"),
            " EUR")],
        [new CellRichText(
            new TextBlock(new InlineFont(italic: true, underline: "double", name: "Arial"), "italic"),
            new TextBlock(new InlineFont(strike: true, vertAlign: "superscript"), "x2"),
            " end")],
        [new StyledCell(new CellRichText(
            "cell ",
            new TextBlock(new InlineFont(color: "0070C0"), "style")),
            new CellStyle { PatternFill = new PatternFill("solid", new Color(rgb: "FFF2CC")) })],
        [new CellRichText(new TextBlock(new InlineFont(bold: true), "whole"))],
        [new CellRichText("no format")],
    ];

    [Fact]
    public void RichTextModel_ComposesPartsAndValidatesFonts()
    {
        var rich = new CellRichText("a", new TextBlock(new InlineFont(bold: true), "b"));
        rich.Append("c").Extend([new TextBlock(new InlineFont(italic: true), "d")]);
        Assert.Equal("abcd", rich.ToString());
        Assert.Equal("abcd", string.Join("", rich.AsList()));
        Assert.Equal(new[] { "a", "b", "c", "d" }, rich.AsList());
        Assert.Equal(4, rich.Count);
        Assert.IsType<string>(rich[0]);
        Assert.IsType<TextBlock>(rich[1]);
        Assert.Equal("b", rich[1].ToString());

        Assert.Throws<ArgumentException>(() => new CellRichText(3));
        Assert.Throws<ArgumentException>(() => rich.Extend(new object[] { 3 }));
        Assert.Throws<ArgumentNullException>(() => new TextBlock(null!, "x"));
        Assert.Throws<ArgumentNullException>(() => new TextBlock(new InlineFont(), null!));
        Assert.Throws<ArgumentException>(() => new InlineFont(underline: "wavy"));
        Assert.Throws<ArgumentException>(() => new InlineFont(vertAlign: "bogus"));
        Assert.Throws<ArgumentOutOfRangeException>(() => new InlineFont(size: 0.5));
        Assert.Throws<ArgumentOutOfRangeException>(() => new InlineFont(size: 410));
        Assert.Throws<ArgumentOutOfRangeException>(() => new InlineFont(family: 15));
        Assert.Throws<ArgumentOutOfRangeException>(() => new InlineFont(charset: 256));
        Assert.Throws<ArgumentException>(() => new InlineFont(scheme: "other"));

        var font = new InlineFont(underline: "single", vertAlign: "subscript");
        var richFont = new CellRichText(new TextBlock(font, "x"));
        Assert.Contains("<rPr><u/><vertAlign val=\"subscript\"/></rPr>", richFont.RunsXml());
        Assert.Equal("<r><t>x</t></r>", new CellRichText(new TextBlock(new InlineFont(), "x")).RunsXml());
    }

    [Fact]
    public void CellRichText_RunsXml_MatchesSpreadsheetMlShape()
    {
        var rich = new CellRichText(" lead ", "", new TextBlock(new InlineFont(bold: true), ""), "a<b&\"c\"");
        string xml = rich.RunsXml();
        Assert.Contains("<r><t xml:space=\"preserve\"> lead </t></r>", xml);
        Assert.Contains("<r><t>a&lt;b&amp;&quot;c&quot;</t></r>", xml);
        Assert.Equal(2, xml.Split("<r>").Length - 1);
        Assert.Equal("<t/>", new CellRichText("").RunsXml());

        var prefixed = new CellRichText(new TextBlock(new InlineFont(bold: true, size: 14, underline: "double",
            color: Color.IndexedColor(3), name: "Arial", family: 2, charset: 1, scheme: "minor",
            strike: true, outline: true, shadow: true, condense: true, extend: true, vertAlign: "superscript"), "run"));
        string pxml = prefixed.RunsXml("x:");
        foreach (string fragment in new[]
        {
            "<x:b/>", "<x:strike/>", "<x:condense/>", "<x:extend/>", "<x:outline/>", "<x:shadow/>",
            "<x:u val=\"double\"/>", "<x:vertAlign val=\"superscript\"/>", "<x:sz val=\"14\"/>",
            "<x:color indexed=\"3\"/>", "<x:rFont val=\"Arial\"/>", "<x:family val=\"2\"/>",
            "<x:charset val=\"1\"/>", "<x:scheme val=\"minor\"/>",
        })
        {
            Assert.Contains(fragment, pxml);
        }
        Assert.StartsWith("<x:r><x:rPr>", pxml);
        Assert.EndsWith("</x:t></x:r>", pxml);
        Assert.DoesNotContain("<x:i/>", pxml); // italic was not set

        var escaped = new CellRichText("_x0041_\r\u0001").RunsXml();
        Assert.Contains("_x005F_x0041__x000D__x0001_", escaped);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void XlsxWriter_WritesRichTextAndReaderReturnsPlainText(bool useSharedStrings)
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, useSharedStrings ? "rich_shared.xlsx" : "rich_inline.xlsx");
            using (var writer = new XlsxWriter(path, useScharedStrings: useSharedStrings))
            {
                writer.AddSheet("Text");
                writer.WriteSheet(RichRows(), headers: false);
            }

            if (useSharedStrings)
            {
                XDocument shared = LoadXmlEntry(path, "xl/sharedStrings.xml");
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                Assert.Equal("6", shared.Root!.Attribute("count")!.Value);
                Assert.Equal("6", shared.Root!.Attribute("uniqueCount")!.Value);
                var items = shared.Root.Elements(ns + "si").ToList();
                Assert.Contains(items, si => si.Elements(ns + "r").Count() > 1);
                XElement totalRich = items.First(si => si.ToString().Contains("Total: "));
                Assert.Contains("<r>", totalRich.ToString());
                Assert.Contains("rgb=\"FFC00000\"", totalRich.ToString());
                Assert.Contains("sz val=\"14\"", totalRich.ToString());
                Assert.Contains("<t xml:space=\"preserve\">Total: </t>", totalRich.ToString());
                Assert.Contains("rFont val=\"Arial\"", shared.ToString());
                Assert.Contains("vertAlign val=\"superscript\"", shared.ToString());
                Assert.Contains("u val=\"double\"", shared.ToString());
            }
            else
            {
                string sheetXml = ReadTextEntry(path, "xl/worksheets/sheet1.xml");
                Assert.Contains("t=\"inlineStr\"><is><r>", sheetXml);
                Assert.Contains("<rPr><b/></rPr>", sheetXml);
                Assert.Contains("<t>1 234</t>", sheetXml);
                Assert.DoesNotContain("sharedStrings", ReadTextEntry(path, "[Content_Types].xml"));
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Text").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("Header", rows[0][0]);
            Assert.Equal("Total: 1 234 EUR", rows[1][0]);
            Assert.Equal("italicx2 end", rows[2][0]);
            Assert.Equal("cell style", rows[3][0]);
            Assert.Equal("whole", rows[4][0]);
            Assert.Equal("no format", rows[5][0]);

            // The same plain text and rich text are separate shared-string entries.
            using var readerXml = new XlsxOrXlsbReadOrEdit { _disableFastSharedStringsReader = true };
            readerXml.Open(path);
            Assert.Equal("Total: 1 234 EUR", readerXml.GetRowsOfSheet("Text").ElementAt(1)[0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_StyledAndFormattedRichText_PreservesCellStyle()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "rich_styled.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    new object?[] { new StyledCell(new CellRichText("a", new TextBlock(new InlineFont(bold: true), "b")),
                        new CellStyle { PatternFill = new PatternFill("solid", new Color(rgb: "FFF2CC")) }) },
                    new object?[] { new FormattedCell(new CellRichText("v", new TextBlock(new InlineFont(italic: true), "x")), F.THOUSANDS_SEP) },
                }, headers: false);
            }

            XDocument styles = LoadXmlEntry(path, "xl/styles.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Single(styles.Root!.Element(ns + "fills")!.Elements(ns + "fill"),
                f => f.Element(ns + "patternFill")?.Element(ns + "fgColor")?.Attribute("rgb")?.Value == "FFFFF2CC");

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("ab", rows[0][0]);
            Assert.Equal("vx", rows[1][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void XlsbWriter_WritesRichTextSharedStringsAndReaderReturnsPlainText(bool useSharedStrings)
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, useSharedStrings ? "rich_shared.xlsb" : "rich_inline.xlsb");
            using (var writer = new XlsbWriter(path, useSharedStrings: useSharedStrings))
            {
                writer.AddSheet("Text");
                writer.WriteSheet(RichRows(), headers: false);
            }

            using (var archive = ZipFile.OpenRead(path))
            {
                Assert.NotNull(archive.GetEntry("xl/sharedStrings.bin"));
                Assert.NotNull(archive.GetEntry("xl/theme/theme1.xml"));
                Assert.Contains("sharedStrings.bin", ReadTextEntry(path, "[Content_Types].xml"));
                Assert.Contains("sharedStrings.bin", ReadTextEntry(path, "xl/_rels/workbook.bin.rels"));
                Assert.Contains("theme/theme1.xml", ReadTextEntry(path, "xl/_rels/workbook.bin.rels"));
            }

            byte[] sst = ReadEntry(path, "xl/sharedStrings.bin");
            var sstRecords = ReadRecords(sst);
            Assert.Contains(sstRecords, r => r.Id == 0x009F);
            var begin = sstRecords.First(r => r.Id == 0x009F);
            int total = BitConverter.ToInt32(sst, begin.Offset);
            int unique = BitConverter.ToInt32(sst, begin.Offset + 4);
            Assert.True(total >= unique && unique > 0);

            var itemRecords = sstRecords.Where(r => r.Id == 0x0013).ToList();
            Assert.NotEmpty(itemRecords);
            var richRecord = itemRecords.First(r => sst[r.Offset] == 0x01);
            int length = BitConverter.ToInt32(sst, richRecord.Offset + 1);
            string text = Encoding.Unicode.GetString(sst, richRecord.Offset + 5, length * 2);
            Assert.Equal("Total: 1 234 EUR", text);
            int runsOffset = richRecord.Offset + 5 + length * 2;
            uint runCount = BitConverter.ToUInt32(sst, runsOffset);
            Assert.Equal(2u, runCount); // bold run at position 7, plain fallback at position 12
            Assert.Equal(7, BitConverter.ToUInt16(sst, runsOffset + 4));
            Assert.Equal(12, BitConverter.ToUInt16(sst, runsOffset + 8));

            byte[] styles = ReadEntry(path, "xl/styles.bin");
            var styleRecords = ReadRecords(styles);
            var fonts = styleRecords.Where(r => r.Id == 0x002B).ToList();
            Assert.True(fonts.Count >= 3); // built-ins + rich run fonts
            Assert.Contains(styleRecords, r => r.Id == 0x0269); // BrtBeginCellXfs present

            if (useSharedStrings)
            {
                Assert.Equal(6, itemRecords.Count);
                Assert.Equal(6, unique);
            }
            else
            {
                // Plain strings stay inline; only rich items with formatting occupy the shared table.
                Assert.Equal(4, itemRecords.Count);
                Assert.Equal(4, unique);
                byte[] sheetBin = ReadEntry(path, "xl/worksheets/sheet1.bin");
                Assert.True(sheetBin.AsSpan().IndexOf(Encoding.Unicode.GetBytes("Header")) >= 0);
                Assert.True(sheetBin.AsSpan().IndexOf(Encoding.Unicode.GetBytes("no format")) >= 0);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Text").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("Header", rows[0][0]);
            Assert.Equal("Total: 1 234 EUR", rows[1][0]);
            Assert.Equal("italicx2 end", rows[2][0]);
            Assert.Equal("cell style", rows[3][0]);
            Assert.Equal("whole", rows[4][0]);
            Assert.Equal("no format", rows[5][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_RejectsOverlongRichFontName()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "rich_bad.xlsb");
            using var writer = new XlsbWriter(path);
            writer.AddSheet("Data");
            Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][]
            {
                new object?[]
                {
                    new CellRichText(new TextBlock(new InlineFont(name: new string('A', 32)), "x")),
                },
            }, headers: false));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void RichText_WorksThroughDataTableObjectColumn(string extension)
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "rich_table" + extension);
            var table = new DataTable();
            table.Columns.Add("Mixed", typeof(object));
            table.Rows.Add(new CellRichText("plain ", new TextBlock(new InlineFont(bold: true), "bold")));
            table.Rows.Add("ordinary");

            using (ExcelWriter writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(table, headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("plain bold", rows[0][0]);
            Assert.Equal("ordinary", rows[1][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
