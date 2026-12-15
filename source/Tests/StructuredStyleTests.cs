using SpreadSheetTasks;
using System.Data;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class StructuredStyleTests
{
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

    private static CellStyle FullStructuredStyle() => new()
    {
        PatternFill = new PatternFill(fillType: "solid", startColor: new Color(rgb: "1F4E78")),
        Font = new Font(
            name: "Arial", size: 14, bold: true, italic: true, strike: true,
            underline: "double", vertAlign: "superscript", color: new Color(rgb: "#FFFFFF")),
        Border = new Border(
            left: new Side("thin", new Color(rgb: "BF9000")),
            bottom: new Side("double", new Color(rgb: "008000")),
            diagonal: new Side("dashed", new Color(rgb: "FF0000"))),
        Alignment = new Alignment(
            horizontal: "center", vertical: "center", wrapText: true, shrinkToFit: true,
            indent: 1, textRotation: 45, readingOrder: 1),
        Protection = new Protection(locked: false, hidden: true),
        NumberFormat = F.THOUSANDS_SEP,
    };

    [Fact]
    public void XlsxWriter_WritesStructuredStyleComponents()
    {
        string path = "test_structured_style.xlsx";
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    new object?[] { "Name", "Amount" },
                    new object?[] { "Apples", 1234.5 },
                }, headerStyle: FullStructuredStyle(), headers: false);
            }

            XDocument styles = LoadXmlEntry(path, "xl/styles.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var root = styles.Root!;
            string stylesXml = styles.ToString();

            Assert.Contains("name val=\"Arial\"", stylesXml);
            Assert.Contains("sz val=\"14\"", stylesXml);
            Assert.Contains("<color rgb=\"FFFFFFFF\" />", stylesXml.Replace(" />", " />"));
            Assert.Contains("<b />", stylesXml);
            Assert.Contains("<i />", stylesXml);
            Assert.Contains("<strike />", stylesXml);
            Assert.Contains("<u val=\"double\" />", stylesXml);
            Assert.Contains("<vertAlign val=\"superscript\" />", stylesXml);

            XElement gradientOrPattern = root.Element(ns + "fills")!.Elements(ns + "fill")
                .Single(f => f.Element(ns + "patternFill")?.Element(ns + "fgColor")?.Attribute("rgb")?.Value == "FF1F4E78")
                .Element(ns + "patternFill")!;
            Assert.Equal("solid", gradientOrPattern.Attribute("patternType")!.Value);
            Assert.Equal("64", gradientOrPattern.Element(ns + "bgColor")!.Attribute("indexed")!.Value);

            XElement border = root.Element(ns + "borders")!.Elements(ns + "border")
                .Single(b => b.Element(ns + "left")?.Attribute("style")?.Value == "thin");
            Assert.Equal("FFBF9000", border.Element(ns + "left")!.Element(ns + "color")!.Attribute("rgb")!.Value);
            Assert.Equal("double", border.Element(ns + "bottom")!.Attribute("style")!.Value);
            Assert.Equal("FF008000", border.Element(ns + "bottom")!.Element(ns + "color")!.Attribute("rgb")!.Value);
            Assert.Equal("dashed", border.Element(ns + "diagonal")!.Attribute("style")!.Value);

            XElement customXf = root.Element(ns + "cellXfs")!.Elements(ns + "xf")
                .Single(xf => xf.Attribute("applyAlignment") is not null);
            Assert.Equal("1", customXf.Attribute("applyBorder")!.Value);
            Assert.Equal("1", customXf.Attribute("applyProtection")!.Value);
            XElement alignment = customXf.Element(ns + "alignment")!;
            Assert.Equal("center", alignment.Attribute("horizontal")!.Value);
            Assert.Equal("center", alignment.Attribute("vertical")!.Value);
            Assert.Equal("1", alignment.Attribute("wrapText")!.Value);
            Assert.Equal("1", alignment.Attribute("shrinkToFit")!.Value);
            Assert.Equal("1", alignment.Attribute("indent")!.Value);
            Assert.Equal("45", alignment.Attribute("textRotation")!.Value);
            Assert.Equal("1", alignment.Attribute("readingOrder")!.Value);
            XElement protection = customXf.Element(ns + "protection")!;
            Assert.Equal("0", protection.Attribute("locked")!.Value);
            Assert.Equal("1", protection.Attribute("hidden")!.Value);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("Apples", rows[1][0]);
            Assert.Equal(1234.5, Convert.ToDouble(rows[1][1]));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxWriter_WritesGradientColorsAndFormatFlags()
    {
        string path = "test_structured_gradient.xlsx";
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    new object?[]
                    {
                        new StyledCell("g", new CellStyle
                        {
                            GradientFill = new GradientFill(fillType: "linear", degree: 90, stop: new[]
                            {
                                new Stop(new Color(rgb: "FF0000"), 0),
                                new Stop(new Color(rgb: "0000FF"), 1),
                            }),
                        }),
                        new StyledCell("p", new CellStyle
                        {
                            PatternFill = new PatternFill("solid",
                                startColor: Color.ThemeColor(2, 0.25),
                                endColor: Color.IndexedColor(64)),
                        }),
                        new StyledCell("f", new CellStyle
                        {
                            Font = new Font(color: Color.Automatic, underline: "single"),
                            QuotePrefix = true,
                            PivotButton = true,
                        }),
                    },
                }, headers: false);
            }

            XDocument styles = LoadXmlEntry(path, "xl/styles.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var root = styles.Root!;
            XElement gradient = root.Element(ns + "fills")!.Descendants(ns + "gradientFill").Single();
            Assert.Equal("linear", gradient.Attribute("type")!.Value);
            Assert.Equal("90", gradient.Attribute("degree")!.Value);
            var stops = gradient.Elements(ns + "stop").ToList();
            Assert.Equal(2, stops.Count);
            Assert.Equal("0", stops[0].Attribute("position")!.Value);
            Assert.Equal("FFFF0000", stops[0].Element(ns + "color")!.Attribute("rgb")!.Value);
            Assert.Equal("1", stops[1].Attribute("position")!.Value);
            Assert.Equal("FF0000FF", stops[1].Element(ns + "color")!.Attribute("rgb")!.Value);

            XElement pattern = root.Element(ns + "fills")!.Elements(ns + "fill")
                .Select(f => f.Element(ns + "patternFill")).First(p => p?.Attribute("patternType")?.Value == "solid" && p.Element(ns + "fgColor")?.Attribute("theme") is not null)!;
            XElement fg = pattern.Element(ns + "fgColor")!;
            Assert.Equal("2", fg.Attribute("theme")!.Value);
            Assert.Equal("0.25", fg.Attribute("tint")!.Value);
            Assert.Equal("64", pattern.Element(ns + "bgColor")!.Attribute("indexed")!.Value);

            string stylesXml = styles.ToString();
            Assert.Contains("auto=\"1\"", stylesXml);
            XElement flagsXf = root.Element(ns + "cellXfs")!.Elements(ns + "xf")
                .Single(xf => xf.Attribute("quotePrefix") is not null);
            Assert.Equal("1", flagsXf.Attribute("quotePrefix")!.Value);
            Assert.Equal("1", flagsXf.Attribute("pivotButton")!.Value);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("g", rows[0][0]);
            Assert.Equal("p", rows[0][1]);
            Assert.Equal("f", rows[0][2]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void OpenRangesAndStyledCells_ComposeAndDoNotAddRows(string extension)
    {
        string path = $"test_structured_open_ranges{extension}";
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    new object?[] { "a", 1.5, "x" },
                    new object?[] { "b", new StyledCell(2.5, new CellStyle
                        {
                            Font = new Font(italic: true),
                            NumberFormat = F.TWO_DECIMALS,
                        }), "y" },
                    new object?[] { "c", 3.5, "z" },
                },
                    headerStyle: null,
                    styles: new Dictionary<string, CellStyle>
                    {
                        ["B:B"] = new CellStyle { PatternFill = new PatternFill("solid", new Color(rgb: "FFF2CC")) },
                        ["C2:C"] = new CellStyle { Font = new Font(bold: true) },
                        ["1:1"] = new CellStyle { NumberFormat = F.THOUSANDS_SEP },
                    },
                    headers: false);
            }

            using (var reader = new XlsxOrXlsbReadOrEdit())
            {
                reader.Open(path);
                var rows = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
                Assert.Equal(3, rows.Count);
                Assert.Equal("a", rows[0][0]);
                Assert.Equal(1.5, Convert.ToDouble(rows[0][1]));
                Assert.Equal(2.5, Convert.ToDouble(rows[1][1]));
                Assert.Equal("z", rows[2][2]);
            }

            if (extension == ".xlsx")
            {
                XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                Assert.Equal(3, sheet.Root!.Element(ns + "sheetData")!.Elements(ns + "row").Count());

                XDocument styles = LoadXmlEntry(path, "xl/styles.xml");
                XNamespace sns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                var xfs = styles.Root!.Element(sns + "cellXfs")!.Elements(sns + "xf").ToList();
                var sheetRows = sheet.Root!.Element(sns + "sheetData")!.Elements(sns + "row").ToList();
                var row1Cells = sheetRows[0].Elements(sns + "c").ToList();
                var row2Cells = sheetRows[1].Elements(sns + "c").ToList();

                // B2: range fill + per-cell italic + per-cell number format.
                XElement b2Xf = xfs[int.Parse(row2Cells[1].Attribute("s")!.Value)];
                Assert.NotEqual("0", b2Xf.Attribute("fillId")!.Value);
                Assert.Contains("applyFont=\"1\"", b2Xf.ToString());
                var italicFont = styles.Root!.Element(sns + "fonts")!.Elements(sns + "font")
                    .Single(f => f.Element(sns + "i") is not null);
                Assert.Equal(styles.Root!.Element(sns + "fonts")!.Elements(sns + "font").ToList().IndexOf(italicFont).ToString(),
                    b2Xf.Attribute("fontId")!.Value);
                string twoDecimalsFormatCode = F.TWO_DECIMALS;
                int twoDecimalsId = styles.Root!.Element(sns + "numFmts")!.Elements(sns + "numFmt")
                    .Single(f => f.Attribute("formatCode")!.Value == twoDecimalsFormatCode)
                    .Attribute("numFmtId")!.Value is string s ? int.Parse(s) : -1;
                Assert.Equal(twoDecimalsId, int.Parse(b2Xf.Attribute("numFmtId")!.Value));

                // A1: whole-row range number format only.
                XElement a1Xf = xfs[int.Parse(row1Cells[0].Attribute("s")!.Value)];
                int thousandsId = styles.Root!.Element(sns + "numFmts")!.Elements(sns + "numFmt")
                    .Single(f => f.Attribute("formatCode")!.Value == F.THOUSANDS_SEP)
                    .Attribute("numFmtId")!.Value is string ts ? int.Parse(ts) : -1;
                Assert.Equal(thousandsId, int.Parse(a1Xf.Attribute("numFmtId")!.Value));

                // C2 is bold (C2:C); C1 is not.
                XElement c2Xf = xfs[int.Parse(row2Cells[2].Attribute("s")!.Value)];
                var boldFont = styles.Root!.Element(sns + "fonts")!.Elements(sns + "font")
                    .Single(f => f.Element(sns + "b") is not null);
                Assert.Equal(styles.Root!.Element(sns + "fonts")!.Elements(sns + "font").ToList().IndexOf(boldFont).ToString(),
                    c2Xf.Attribute("fontId")!.Value);
                XElement c1Xf = xfs[int.Parse(row1Cells[2].Attribute("s")!.Value)];
                Assert.Equal("0", c1Xf.Attribute("fontId")!.Value);
            }
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_WritesStructuredFontFillBorderAlignmentAndProtection()
    {
        string path = "test_structured_style.xlsb";
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    new object?[]
                    {
                        new StyledCell("x", new CellStyle
                        {
                            Font = new Font(name: "Arial", size: 14, bold: true, italic: true, strike: true,
                                underline: "double", color: new Color(rgb: "#FFFFFF")),
                            PatternFill = new PatternFill("solid", startColor: new Color(rgb: "1F4E78")),
                            Border = new Border(
                                left: new Side("thin", new Color(rgb: "BF9000")),
                                diagonal: new Side("dashed", new Color(rgb: "FF0000")),
                                diagonalDirection: "up"),
                            Alignment = new Alignment(horizontal: "center", vertical: "top",
                                wrapText: true, shrinkToFit: true, indent: 2, textRotation: 30, readingOrder: 2),
                            Protection = new Protection(locked: false, hidden: true),
                        }),
                    },
                }, headers: false);
            }

            byte[] styles = ReadEntry(path, "xl/styles.bin");
            var records = ReadRecords(styles);

            var fonts = records.Where(r => r.Id == 0x2B).OrderBy(r => r.Offset).ToList();
            Assert.Equal(3, fonts.Count); // two built-ins + one custom
            var font = fonts[2];
            Assert.Equal(280, BitConverter.ToUInt16(styles, font.Offset)); // 14 pt * 20
            Assert.Equal(0x0B, BitConverter.ToUInt16(styles, font.Offset + 2)); // bold | italic | strike
            Assert.Equal(700, BitConverter.ToUInt16(styles, font.Offset + 4));
            Assert.Equal(0, BitConverter.ToUInt16(styles, font.Offset + 6)); // baseline
            Assert.Equal(0x02, styles[font.Offset + 8]); // double underline
            Assert.Equal(2, styles[font.Offset + 9]); // family default
            Assert.Equal(new byte[] { 0x05, 0xFF, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF },
                styles.AsSpan(font.Offset + 12, 8).ToArray());
            Assert.Equal(0, styles[font.Offset + 20]); // explicit name: no theme scheme
            Assert.Equal(5u, BitConverter.ToUInt32(styles, font.Offset + 21));
            Assert.Equal("Arial", System.Text.Encoding.Unicode.GetString(styles, font.Offset + 25, 10));

            var fills = records.Where(r => r.Id == 0x2D).OrderBy(r => r.Offset).ToList();
            Assert.Equal(3, fills.Count); // none, gray125 + one custom
            var fill = fills[2];
            Assert.Equal(1u, BitConverter.ToUInt32(styles, fill.Offset)); // solid
            Assert.Equal(new byte[] { 0x05, 0xFF, 0x00, 0x00, 0x1F, 0x4E, 0x78, 0xFF },
                styles.AsSpan(fill.Offset + 4, 8).ToArray());

            var borders = records.Where(r => r.Id == 0x2E).OrderBy(r => r.Offset).ToList();
            Assert.Equal(2, borders.Count); // built-in + one custom
            var border = borders[1];
            Assert.Equal(0x02, styles[border.Offset]); // diagonal up
            // top, bottom, left, right, diagonal; each edge is style+reserved+8-byte color.
            Assert.Equal(1, styles[border.Offset + 1 + 20]); // left style = thin
            Assert.Equal(new byte[] { 0x05, 0xFF, 0x00, 0x00, 0xBF, 0x90, 0x00, 0xFF },
                styles.AsSpan(border.Offset + 1 + 22, 8).ToArray());
            Assert.Equal(0x03, styles[border.Offset + 1 + 40]); // diagonal style = dashed
            Assert.Equal(new byte[] { 0x05, 0xFF, 0x00, 0x00, 0xFF, 0x00, 0x00, 0xFF },
                styles.AsSpan(border.Offset + 1 + 42, 8).ToArray());

            var cellXfs = new List<(int Offset, int Length)>();
            bool inCellXfs = false;
            foreach (var record in records)
            {
                if (record.Id == 0x269) { inCellXfs = true; continue; }
                if (record.Id == 0x26A) { inCellXfs = false; continue; }
                if (inCellXfs && record.Id == 0x2F) { cellXfs.Add((record.Offset, record.Length)); }
            }
            Assert.Equal(5, cellXfs.Count); // four built-ins + one custom
            var xf = cellXfs[4];
            Assert.Equal(2, BitConverter.ToUInt16(styles, xf.Offset + 4)); // font id
            Assert.Equal(2, BitConverter.ToUInt16(styles, xf.Offset + 6)); // fill id
            Assert.Equal(1, BitConverter.ToUInt16(styles, xf.Offset + 8)); // border id
            Assert.Equal(30, styles[xf.Offset + 10]); // text rotation
            Assert.Equal(2, styles[xf.Offset + 11]);  // indent
            // horizontal center (2), vertical top (0), wrap (0x40)
            Assert.Equal(0x42, styles[xf.Offset + 12]);
            // locked false, hidden true, shrink (0x01), reading order 2 (<<2)
            Assert.Equal(0x29, styles[xf.Offset + 13]);
            Assert.Equal(0x3E, BitConverter.ToUInt16(styles, xf.Offset + 14));

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").Select(r => (object[])r.Clone()).ToList();
            Assert.Equal("x", rows[0][0]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void StyleModel_ValidatesProperties()
    {
        Assert.Throws<ArgumentException>(() => new Color(rgb: "#FF0000", indexed: 1));
        Assert.Throws<ArgumentException>(() => new Color());
        Assert.Throws<ArgumentException>(() => new Color(rgb: "red"));
        Assert.Throws<ArgumentOutOfRangeException>(() => new Color(theme: 12));
        Assert.Throws<ArgumentException>(() => new Color(theme: 1, tint: 0.5, indexed: 2));
        Assert.Throws<ArgumentException>(() => new Color(theme: 1, auto: true));

        Assert.Throws<ArgumentException>(() => new Font(size: 0));
        Assert.Throws<ArgumentException>(() => new Font(underline: "wavy"));
        Assert.Throws<ArgumentOutOfRangeException>(() => new Font(family: 15));
        Assert.Throws<ArgumentException>(() => new PatternFill("checker"));
        Assert.Throws<ArgumentException>(() => new Side("curly"));
        Assert.Throws<ArgumentException>(() => new Border(diagonalDirection: "left"));
        Assert.Throws<ArgumentOutOfRangeException>(() => new Alignment(indent: 251));
        Assert.Throws<ArgumentOutOfRangeException>(() => new Alignment(textRotation: 181));
        Assert.Throws<ArgumentOutOfRangeException>(() => new Alignment(readingOrder: 3));
        Assert.Throws<ArgumentOutOfRangeException>(() => new Stop("FF0000", 1.5));
        Assert.Throws<ArgumentException>(() => new GradientFill(stop: Array.Empty<Stop>()));
        Assert.Throws<ArgumentException>(() => new GradientFill(fillType: "path", degree: 45,
            stop: new[] { new Stop("FF0000", 0) }));
        Assert.Throws<ArgumentNullException>(() => new StyledCell("x", null!));

        var color = new Color(rgb: "#aabbcc");
        Assert.Equal("FFAABBCC", color.Rgb);
        var style = new CellStyle { Font = new Font(bold: true, color: "#ff0000"), Alignment = new Alignment(horizontal: "center") };
        var merged = CellStyle.Merge(style, new CellStyle { Font = new Font(italic: true) });
        Assert.Same(style.Font, style.Font);
        Assert.NotNull(merged.Font);
        Assert.True(merged.Font!.Italic);
        Assert.Null(merged.Font.Bold); // structured fields replace whole object, like xlspy merge_styles
        Assert.NotNull(merged.Alignment);
        Assert.Equal("center", merged.Alignment!.Horizontal);

        var differential = new DifferentialStyle(
            font: new Font(bold: true),
            fill: new PatternFill("solid", startColor: "FF0000"),
            numberFormat: F.THOUSANDS_SEP);
        Assert.NotNull(differential.Fill);
        var named = new NamedStyle("Title", new Font(bold: true), new PatternFill("solid", "008000"),
            null, null, null, null);
        Assert.Equal("Title", named.Name);
    }

    [Fact]
    public void XlsbWriter_RejectsUnsupportedStructuredFlags()
    {
        string path = "test_structured_reject.xlsb";
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                Assert.Throws<UnsupportedFeatureException>(() => writer.WriteSheet(
                    new object?[][] { new object?[] { new StyledCell("x", new CellStyle { QuotePrefix = true }) } },
                    headers: false));
            }
            File.Delete(path);
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                    new object?[][] { new object?[] { new StyledCell("x", new CellStyle
                    {
                        Font = new Font(name: new string('A', 32)),
                    }) } },
                    headers: false));
            }
            File.Delete(path);
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { new object?[] { "ok" } }, headers: false);
            }
        }
        finally
        {
            File.Delete(path);
        }
    }
}
