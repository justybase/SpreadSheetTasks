using SpreadSheetTasks;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class ConditionalFormattingTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-cf-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static string ReadEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static XDocument LoadXmlEntry(string path, string name)
    {
        using var memory = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(ReadEntry(path, name).TrimStart('\uFEFF')));
        return XDocument.Load(memory);
    }

    private static byte[] ReadEntryBytes(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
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

    private static List<(int Id, string Hex)> BinaryRecords(string path, string entry, params int[] ids)
    {
        byte[] data = ReadEntryBytes(path, entry);
        return ReadRecords(data)
            .Where(record => ids.Contains(record.Id))
            .Select(record => (record.Id, Convert.ToHexString(data.AsSpan(record.Offset, record.Length)).ToLowerInvariant()))
            .ToList();
    }

    private static DifferentialStyle RedDxf() => new(
        font: new Font(bold: true, color: new Color(rgb: "9C0006")),
        fill: new PatternFill(fillType: "solid", startColor: new Color(rgb: "FFC7CE")));

    private static DifferentialStyle FullDxf() => new(
        font: new Font(bold: true, color: new Color(rgb: "FF0000")),
        numberFormat: "0.00%",
        fill: new PatternFill(fillType: "solid", startColor: new Color(rgb: "FFFF00")),
        alignment: new Alignment(horizontal: "center"),
        border: new Border(left: new Side("thin", new Color(rgb: "0000FF"))),
        protection: new Protection(locked: false));

    [Fact]
    public void Rules_ValidateInputsLikeXlspy()
    {
        Assert.Throws<ArgumentException>(() => new CellIsRule("A1:A5 nope", "lessThan", new[] { "5" }));
        Assert.Throws<ArgumentException>(() => new CellIsRule("", "lessThan", new[] { "5" }));
        Assert.Throws<ArgumentException>(() => new CellIsRule("A1:A5", "outside", new[] { "5" }));
        Assert.Throws<ArgumentException>(() => new CellIsRule("A1:A5", "lessThan", new[] { "5" }, priority: 0));
        Assert.Throws<ArgumentException>(() => new CellIsRule("A1:A5", "lessThan", new[] { "5" }, priority: -2));
        Assert.Throws<ArgumentNullException>(() => new CellIsRule("A1:A5", "lessThan", (IEnumerable<string>)null!));
        Assert.Throws<ArgumentException>(() => new CellIsRule("A1:A5", "lessThan", new string?[] { "5", null }!));
        Assert.Throws<ArgumentException>(() => new FormulaRule("A1", new[] { "A1>0" }, priority: 0));

        Assert.Throws<ArgumentException>(() => new FormatObject("bogus"));
        Assert.Throws<ArgumentException>(() => new FormatObject("num", true));
        Assert.Throws<ArgumentException>(() => new FormatObject("num", new object()));
        Assert.Equal("min", new FormatObject("min").Type);
        Assert.Equal("50", new FormatObject("percentile", 50).ValueTextProbe());
        Assert.Equal("2.5", new FormatObject("num", 2.5).ValueTextProbe());
        Assert.Equal("$D$1", new FormatObject("formula", "$D$1").ValueTextProbe());

        Assert.Throws<ArgumentException>(() => new ColorScaleRule(
            "A1:A5", new FormatObject("min"), null, new FormatObject("max"),
            new Color[] { new(rgb: "FF0000") }));
        Assert.Throws<ArgumentException>(() => new ColorScaleRule(
            "A1:A5", new FormatObject("min"), new FormatObject("percentile", 50), new FormatObject("max"),
            new Color[] { new(rgb: "FF0000"), new(rgb: "00FF00") }));
        Assert.Throws<ArgumentNullException>(() => new ColorScaleRule(
            "A1:A5", new FormatObject("min"), null, new FormatObject("max"), null!));

        Assert.Throws<ArgumentException>(() => new DataBarRule(
            "A1", null, null, new Color(rgb: "638EC6"), minLength: -1));
        Assert.Throws<ArgumentException>(() => new DataBarRule(
            "A1", null, null, new Color(rgb: "638EC6"), maxLength: -1));
        Assert.Throws<ArgumentException>(() => new DataBarRule("A1", null, null, null!));

        Assert.Throws<ArgumentException>(() => new IconSetRule("A1:A5", "3Stars", new object[] { 0, 50 }));
        Assert.Throws<ArgumentException>(() => new IconSetRule("A1:A5", "5Arrows", Array.Empty<object>()));
        Assert.Throws<ArgumentException>(() => new IconSetRule("A1:A5", "5Arrows", new object[] { 0 }, cfvoType: "bogus"));
        Assert.Throws<ArgumentException>(() => new IconSetRule("A1:A5", "5Arrows", new object[] { 0, "=A1" }, cfvoType: "percent"));
        Assert.Throws<ArgumentException>(() => new IconSetRule("A1:A5", "5Arrows", new object[] { "=A1", 0 }, cfvoType: "formula"));
        Assert.Throws<ArgumentException>(() => new IconSetRule("A1:A5", "5Arrows", new object[] { 0 }, priority: 0));

        Assert.Throws<ArgumentException>(() => new TopBottomRule("A1", rank: 0));
        Assert.Throws<ArgumentException>(() => new TopBottomRule("A1", rank: 1001));
        Assert.Throws<ArgumentException>(() => new TopBottomRule("A1", rank: 101, percent: true));
        Assert.Equal(10, new TopBottomRule("A1").Rank);
        Assert.Equal(100, new TopBottomRule("A1", rank: 100, percent: true).Rank);
        Assert.Throws<ArgumentException>(() => new AboveAverageRule("A1", stdDev: 0));
        Assert.Throws<ArgumentException>(() => new AboveAverageRule("A1", stdDev: 4));
        Assert.Throws<ArgumentException>(() => new TextRule("A1", "equals", "x"));
        Assert.Throws<ArgumentException>(() => new TextRule("A1", "contains", ""));
        Assert.Throws<ArgumentException>(() => new TextRule("A1", "contains", new string('x', 256)));
        Assert.Throws<ArgumentException>(() => new TimePeriodRule("A1", "someday"));
        Assert.Throws<ArgumentException>(() => new BlanksRule("A1", "nope"));
        Assert.Equal("duplicateValues", new DuplicateRule("A1").Type);
        Assert.Equal("uniqueValues", new DuplicateRule("A1", unique: true).Type);
        Assert.Equal("containsText", new TextRule("A1", "contains", "x").Type);
        Assert.Equal("notContains", new TextRule("A1", "notContains", "x").Type);
        Assert.Equal("notContainsErrors", new BlanksRule("A1", "no_errors").Type);
    }

    [Fact]
    public void XlsxWriter_WritesAllRuleFamiliesWithDifferentialStyles()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "cf.xlsx");
            DifferentialStyle red = FullDxf();
            var gradient = new DifferentialStyle(
                fill: new GradientFill("linear", degree: 45,
                    stop: new[] { new Stop("FF0000", 0), new Stop("0000FF", 1) }));
            var rules = new ConditionalFormatRule[]
            {
                new CellIsRule("A1:A5", "lessThan", ["5"], dxf: red, stopIfTrue: true),
                new FormulaRule("A1:A5", ["A1>0"], dxf: red),
                new TopBottomRule("B1:B5", rank: 3, percent: true, bottom: true, dxf: red, stopIfTrue: false),
                new AboveAverageRule("B1:B5", below: true, equalAverage: true, stdDev: 2, dxf: red),
                new TextRule("C1:C5", "contains", "x\"y", dxf: red),
                new DuplicateRule("C1:C5", unique: true, dxf: red),
                new TimePeriodRule("D1:D5", "lastWeek", dxf: red),
                new BlanksRule("D1:D5", "no_errors", dxf: red),
                new ColorScaleRule("E1:E5", new FormatObject("min"), new FormatObject("percentile", 50),
                    new FormatObject("max"), ["FF0000", "FFFF00", "00FF00"]),
                new ColorScaleRule("F1:F5", null, null, null, ["FF0000", "00FF00"]),
                new DataBarRule("G1:G5", new FormatObject("num", 2), new FormatObject("formula", "$A$1"),
                    "638EC6", showValue: false, minLength: 5, maxLength: 95),
                new IconSetRule("H1:H5", "5Arrows", [0, 20, 40, 60, 80],
                    showValue: true, percent: false, reverse: true),
                new IconSetRule("I1:I5", "3TrafficLights1", ["=A1", "=A2", "=A3"], cfvoType: "formula"),
                new FormulaRule("J1:J5", "A1>0", dxf: gradient),
            };
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["h"], [1] },
                    new SheetOptions { ConditionalFormats = rules });
            }

            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var groups = sheet.Root!.Elements(ns + "conditionalFormatting").ToList();
            Assert.Equal(new[] { "A1:A5", "B1:B5", "C1:C5", "D1:D5", "E1:E5", "F1:F5", "G1:G5", "H1:H5", "I1:I5", "J1:J5" },
                groups.Select(g => g.Attribute("sqref")!.Value));
            Assert.Equal(2 + 2 + 2 + 2 + 1 + 1 + 1 + 1 + 1 + 1,
                groups.Sum(g => g.Elements(ns + "cfRule").Count()));

            var groupA = groups[0].Elements(ns + "cfRule").ToList();
            Assert.Equal("cellIs", groupA[0].Attribute("type")!.Value);
            Assert.Equal("lessThan", groupA[0].Attribute("operator")!.Value);
            Assert.Equal("1", groupA[0].Attribute("priority")!.Value);
            Assert.Equal("0", groupA[0].Attribute("dxfId")!.Value);
            Assert.Equal("1", groupA[0].Attribute("stopIfTrue")!.Value);
            Assert.Equal("5", groupA[0].Element(ns + "formula")!.Value);
            Assert.Equal("expression", groupA[1].Attribute("type")!.Value);
            Assert.Equal("2", groupA[1].Attribute("priority")!.Value);
            Assert.Equal("A1>0", groupA[1].Element(ns + "formula")!.Value);

            var groupB = groups[1].Elements(ns + "cfRule").ToList();
            Assert.Equal("top10", groupB[0].Attribute("type")!.Value);
            Assert.Equal("3", groupB[0].Attribute("rank")!.Value);
            Assert.Equal("1", groupB[0].Attribute("percent")!.Value);
            Assert.Equal("1", groupB[0].Attribute("bottom")!.Value);
            Assert.Null(groupB[0].Attribute("stopIfTrue"));
            Assert.Empty(groupB[0].Elements());
            Assert.Equal("aboveAverage", groupB[1].Attribute("type")!.Value);
            Assert.Equal("0", groupB[1].Attribute("aboveAverage")!.Value);
            Assert.Equal("1", groupB[1].Attribute("equalAverage")!.Value);
            Assert.Equal("2", groupB[1].Attribute("stdDev")!.Value);
            Assert.Equal("4", groupB[1].Attribute("priority")!.Value);

            var groupC = groups[2].Elements(ns + "cfRule").ToList();
            Assert.Equal("containsText", groupC[0].Attribute("type")!.Value);
            Assert.Equal("containsText", groupC[0].Attribute("operator")!.Value);
            Assert.Equal("x\"y", groupC[0].Attribute("text")!.Value);
            Assert.Equal("NOT(ISERROR(SEARCH(\"x\"\"y\",C1)))", groupC[0].Element(ns + "formula")!.Value);
            Assert.Equal("uniqueValues", groupC[1].Attribute("type")!.Value);
            Assert.Equal("6", groupC[1].Attribute("priority")!.Value);

            var groupD = groups[3].Elements(ns + "cfRule").ToList();
            Assert.Equal("timePeriod", groupD[0].Attribute("type")!.Value);
            Assert.Equal("lastWeek", groupD[0].Attribute("timePeriod")!.Value);
            Assert.Contains("ROUNDDOWN(D1,0)", groupD[0].Element(ns + "formula")!.Value);
            Assert.Equal("notContainsErrors", groupD[1].Attribute("type")!.Value);
            Assert.Equal("NOT(ISERROR(D1))", groupD[1].Element(ns + "formula")!.Value);

            var scale = groups[4].Elements(ns + "cfRule").Single();
            Assert.Equal("9", scale.Attribute("priority")!.Value);
            Assert.Null(scale.Attribute("dxfId"));
            var scaleCfvos = scale.Element(ns + "colorScale")!.Elements(ns + "cfvo").ToList();
            Assert.Equal(new[] { "min", "percentile", "max" }, scaleCfvos.Select(e => e.Attribute("type")!.Value));
            Assert.Equal("50", scaleCfvos[1].Attribute("val")!.Value);
            Assert.Equal(new[] { "FFFF0000", "FFFFFF00", "FF00FF00" },
                scale.Element(ns + "colorScale")!.Elements(ns + "color").Select(e => e.Attribute("rgb")!.Value));

            var twoColor = groups[5].Elements(ns + "cfRule").Single();
            var twoCfvos = twoColor.Element(ns + "colorScale")!.Elements(ns + "cfvo").ToList();
            Assert.Equal(new[] { "min", "max" }, twoCfvos.Select(e => e.Attribute("type")!.Value));
            Assert.Equal(2, twoColor.Element(ns + "colorScale")!.Elements(ns + "color").Count());

            var bar = groups[6].Elements(ns + "cfRule").Single();
            XElement dataBar = bar.Element(ns + "dataBar")!;
            Assert.Equal("5", dataBar.Attribute("minLength")!.Value);
            Assert.Equal("95", dataBar.Attribute("maxLength")!.Value);
            Assert.Equal("0", dataBar.Attribute("showValue")!.Value);
            Assert.Equal("2", dataBar.Elements(ns + "cfvo").First().Attribute("val")!.Value);
            Assert.Equal("formula", dataBar.Elements(ns + "cfvo").Last().Attribute("type")!.Value);
            Assert.Equal("$A$1", dataBar.Elements(ns + "cfvo").Last().Attribute("val")!.Value);
            Assert.Equal("FF638EC6", dataBar.Element(ns + "color")!.Attribute("rgb")!.Value);

            var icons = groups[7].Elements(ns + "cfRule").Single();
            XElement iconSet = icons.Element(ns + "iconSet")!;
            Assert.Equal("5Arrows", iconSet.Attribute("iconSet")!.Value);
            Assert.Equal("1", iconSet.Attribute("showValue")!.Value);
            Assert.Equal("0", iconSet.Attribute("percent")!.Value);
            Assert.Equal("1", iconSet.Attribute("reverse")!.Value);
            Assert.Equal(new[] { "0", "20", "40", "60", "80" },
                iconSet.Elements(ns + "cfvo").Select(e => e.Attribute("val")!.Value));
            Assert.All(iconSet.Elements(ns + "cfvo"), e => Assert.Equal("percent", e.Attribute("type")!.Value));

            var formulaIcons = groups[8].Elements(ns + "cfRule").Single();
            Assert.Equal(new[] { "=A1", "=A2", "=A3" },
                formulaIcons.Element(ns + "iconSet")!.Elements(ns + "cfvo").Select(e => e.Attribute("val")!.Value));
            Assert.All(formulaIcons.Element(ns + "iconSet")!.Elements(ns + "cfvo"),
                e => Assert.Equal("formula", e.Attribute("type")!.Value));

            var gradientRule = groups[9].Elements(ns + "cfRule").Single();
            Assert.Equal("14", gradientRule.Attribute("priority")!.Value);
            Assert.Equal("1", gradientRule.Attribute("dxfId")!.Value);

            string styles = ReadEntry(path, "xl/styles.xml");
            Assert.Contains("<dxfs count=\"2\">", styles);
            int firstDxfStart = styles.IndexOf("<dxf>", StringComparison.Ordinal);
            int firstDxfEnd = styles.IndexOf("</dxf>", firstDxfStart, StringComparison.Ordinal);
            string firstDxf = styles[firstDxfStart..firstDxfEnd];
            var tags = new[] { "<font>", "<numFmt", "<fill>", "<alignment", "<border", "<protection" };
            int[] positions = tags.Select(tag => firstDxf.IndexOf(tag, StringComparison.Ordinal)).ToArray();
            Assert.All(positions, position => Assert.True(position >= 0));
            Assert.Equal(positions.OrderBy(p => p), positions);
            Assert.Contains("<bgColor rgb=\"FFFFFF00\"/>", firstDxf);
            Assert.Contains("formatCode=\"0.00%\"", firstDxf);
            string numFmts = styles[styles.IndexOf("<numFmts", StringComparison.Ordinal)..styles.IndexOf("</numFmts>", StringComparison.Ordinal)];
            Assert.Contains("formatCode=\"0.00%\"", numFmts);
            Assert.Contains("<dxf><fill><gradientFill type=\"linear\" degree=\"45\">", styles);
            Assert.Contains("<stop position=\"0\"><color rgb=\"FFFF0000\"/></stop>", styles);
            Assert.Contains("<stop position=\"1\"><color rgb=\"FF0000FF\"/></stop>", styles);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_GroupsRulesSharesDxfsAndEmitsSolidStartColorBackground()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "dedup.xlsx");
            DifferentialStyle red = new(
                font: new Font(bold: true),
                fill: new PatternFill(fillType: "solid", startColor: new Color(rgb: "FFC7CE")));
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["v"] }, new SheetOptions
                {
                    ConditionalFormats =
                    [
                        new CellIsRule("A1:A5", "lessThan", ["5"], dxf: red),
                        new FormulaRule("B1:B5", "A1>0", dxf: red),
                        new CellIsRule("A1:A5", "greaterThan", ["10"], dxf: red),
                    ],
                });
            }

            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var groups = sheet.Root!.Elements(ns + "conditionalFormatting").ToList();
            Assert.Equal(new[] { "A1:A5", "B1:B5" }, groups.Select(g => g.Attribute("sqref")!.Value));
            Assert.Equal(2, groups[0].Elements(ns + "cfRule").Count());
            Assert.Equal("1", groups[0].Elements(ns + "cfRule").First().Attribute("priority")!.Value);
            Assert.Equal("2", groups[0].Elements(ns + "cfRule").Last().Attribute("priority")!.Value);
            Assert.Equal("3", groups[1].Elements(ns + "cfRule").Single().Attribute("priority")!.Value);
            Assert.All(groups.SelectMany(g => g.Elements(ns + "cfRule")),
                rule => Assert.Equal("0", rule.Attribute("dxfId")!.Value));

            string styles = ReadEntry(path, "xl/styles.xml");
            Assert.Contains("<dxfs count=\"1\">", styles);
            int start = styles.IndexOf("<dxf>", StringComparison.Ordinal);
            int end = styles.IndexOf("</dxf>", start, StringComparison.Ordinal);
            string dxf = styles[start..end];
            Assert.Contains("<b/>", dxf);
            Assert.DoesNotContain("<name", dxf);
            Assert.DoesNotContain("<sz", dxf);
            Assert.DoesNotContain("<family", dxf);
            Assert.DoesNotContain("<scheme", dxf);
            Assert.DoesNotContain("theme=", dxf);
            Assert.Contains("<fgColor rgb=\"FFFFC7CE\"/>", dxf);
            Assert.Contains("<bgColor rgb=\"FFFFC7CE\"/>", dxf);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_EsccapesTextAndFormulaAndKeepsSchemaOrder()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "escape.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a", "b"] }, new SheetOptions
                {
                    Merges = ["A1:B1"],
                    ConditionalFormats =
                    [
                        new TextRule("A1:A5", "contains", "a&b\"<c>"),
                        new FormulaRule("A1:A5", "A1<5 & B1>2"),
                    ],
                    DataValidations = [new DataValidation("whole", "A1", 1, 10)],
                }, headers: false);
            }

            string raw = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("text=\"a&amp;b&quot;&lt;c&gt;\"", raw);
            Assert.Contains("<formula>NOT(ISERROR(SEARCH(\"a&amp;b\"\"&lt;c&gt;\",A1)))</formula>", raw);
            Assert.Contains("<formula>A1&lt;5 &amp; B1&gt;2</formula>", raw);

            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var names = sheet.Root!.Elements().Select(e => e.Name.LocalName).ToList();
            Assert.True(names.IndexOf("mergeCells") < names.IndexOf("conditionalFormatting"));
            Assert.True(names.IndexOf("conditionalFormatting") < names.IndexOf("dataValidations"));
            Assert.True(names.IndexOf("dataValidations") < names.IndexOf("pageMargins"));
            XElement textRule = sheet.Root!.Element(ns + "conditionalFormatting")!.Elements(ns + "cfRule").First();
            Assert.Equal("a&b\"<c>", textRule.Attribute("text")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_ExplicitPriorityReservedBeforeAutomaticOnes()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "priority.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["h", 1] }, new SheetOptions
                {
                    ConditionalFormats =
                    [
                        new CellIsRule("A1:A2", "lessThan", ["5"]),
                        new IconSetRule("B1:B2", "3Arrows", [0, 33, 67], priority: 5),
                        new CellIsRule("A1:A2", "greaterThan", ["1"]),
                    ],
                });
            }

            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var groups = sheet.Root!.Elements(ns + "conditionalFormatting").ToList();
            Assert.Equal(new[] { "A1:A2", "B1:B2" }, groups.Select(g => g.Attribute("sqref")!.Value));
            Assert.Equal(new[] { "6", "7" },
                groups[0].Elements(ns + "cfRule").Select(r => r.Attribute("priority")!.Value));
            Assert.Equal("5", groups[1].Elements(ns + "cfRule").Single().Attribute("priority")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_RejectedPrioritiesLeaveWriterUsableAndCrossSheetDuplicatesAreRefused()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "retry.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("One");
                var duplicate = new ConditionalFormatRule[]
                {
                    new CellIsRule("A1:A2", "lessThan", ["5"], priority: 3),
                    new FormulaRule("A1:A2", "A1>0", priority: 3),
                };
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                    new object?[][] { ["h", 1] }, new SheetOptions { ConditionalFormats = duplicate }));
                writer.WriteSheet(new object?[][] { ["h", 1] }, new SheetOptions
                {
                    ConditionalFormats = [new CellIsRule("A1:A2", "lessThan", ["5"], priority: 3)],
                });

                writer.AddSheet("Two");
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                    new object?[][] { ["h", 1] }, new SheetOptions
                    {
                        ConditionalFormats = [new CellIsRule("A1:A2", "lessThan", ["5"], priority: 3)],
                    }));
                writer.WriteSheet(new object?[][] { ["h", 1] }, new SheetOptions
                {
                    ConditionalFormats = [new CellIsRule("A1:A2", "lessThan", ["5"])],
                });
            }

            XDocument sheet1 = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XDocument sheet2 = LoadXmlEntry(path, "xl/worksheets/sheet2.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Equal("3", sheet1.Root!.Element(ns + "conditionalFormatting")!.Element(ns + "cfRule")!.Attribute("priority")!.Value);
            Assert.Equal("4", sheet2.Root!.Element(ns + "conditionalFormatting")!.Element(ns + "cfRule")!.Attribute("priority")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_RejectsNonRgbScaleColorsBeforeWritingAndStaysUsable()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "colors.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                var bad = new ColorScaleRule("A1:A2", null, null, null,
                    new[] { Color.ThemeColor(1), new Color(rgb: "00FF00") });
                var ex = Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                    new object?[][] { [1, 2] }, new SheetOptions { ConditionalFormats = [bad] }));
                Assert.Contains("RGB", ex.Message);
                writer.WriteSheet(new object?[][] { [1, 2] });
            }
            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Null(sheet.Root!.Element(ns + "conditionalFormatting"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_ConditionalFormats_WriteRecordsMatchingXlspy()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "cf.xlsb");
            var warning = RedDxf();
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    ConditionalFormats =
                    [
                        new CellIsRule("B2:B50", "greaterThan", ["100"], dxf: warning, stopIfTrue: true),
                        new FormulaRule("C2:C50", ["MOD(C2,2)=0"], dxf: warning),
                        new ColorScaleRule("D2:D50", new FormatObject("min"), new FormatObject("percentile", 50), new FormatObject("max"),
                            new[] { new Color("FFF8696B"), new Color("FFFFEB84"), new Color("FF63BE7B") }),
                        new DataBarRule("E2:E50", new FormatObject("min"), new FormatObject("max"), new Color("FF638EC6"), showValue: false),
                        new IconSetRule("F2:F50", "3Arrows", new object[] { 0, 33, 67 }, reverse: true),
                        new TextRule("G2:G50", "contains", "urgent", dxf: warning),
                        new TopBottomRule("H2:H50", rank: 5, percent: true, bottom: true, dxf: warning),
                        new AboveAverageRule("I2:I50", below: true, dxf: warning),
                        new DuplicateRule("J2:J50", dxf: warning),
                        new TimePeriodRule("K2:K50", "today", dxf: warning),
                        new BlanksRule("L2:L50", "no_blanks", dxf: warning),
                    ],
                }, headers: false);
            }

            var cfIds = new HashSet<int> { 0x1CD, 0x1CE, 0x1CF, 0x1D0, 0x1D1, 0x1D2, 0x1D3, 0x1D4, 0x1D5, 0x1D6, 0x1D7, 0x234 };
            byte[] sheet = ReadEntryBytes(path, "xl/worksheets/sheet1.bin");
            var allRecords = ReadRecords(sheet)
                .Where(record => cfIds.Contains(record.Id))
                .Select(record => (Id: record.Id, Hex: Convert.ToHexString(sheet.AsSpan(record.Offset, record.Length)).ToLowerInvariant()))
                .ToList();
            Assert.Equal(62, allRecords.Count);
            Assert.Equal(
                [0x1CD, 0x1CF, 0x1D0, 0x1CE],
                allRecords.Take(4).Select(record => record.Id).ToArray());
            Assert.Equal("01000000000000000100000001000000310000000100000001000000", allRecords[0].Hex);
            Assert.Equal("010000000000000000000000010000000500000000000000000000000200030000000000000000000000ffffffff030000001e640000000000", allRecords[1].Hex);
            Assert.Equal("020000000100000000000000020000000000000000000000000000000000130000000000000000000000ffffffff110000004c0000000000c01e02004127001e00000b00000000",
                allRecords.Single(record => record.Hex.Contains("4c0000000000c01e0200")).Hex);
            Assert.Contains(("0x1D7", "050000000000000000004940000000000000000000000000"), allRecords.Select(r => ($"0x{r.Id:X}", r.Hex)).ToArray());
            Assert.Contains(("0x1D3", "0a5a00"), allRecords.Select(r => ($"0x{r.Id:X}", r.Hex)).ToArray());
            Assert.Contains(("0x1D1", "000000000400"), allRecords.Select(r => ($"0x{r.Id:X}", r.Hex)).ToArray());
            Assert.Contains(allRecords, record => record.Id == 0x1CF
                && record.Hex == "0200000008000000000000000600000000000000000000000000000000002200000000000000000000000600000075007200670065006e0074002000000017060075007200670065006e0074004c0000000000c04202520041030041260000000000");

            // One deduplicated DXF in styles.bin, payload identical to xlspy.
            var dxfs = BinaryRecords(path, "xl/styles.bin", 0x1F9, 0x1FB, 0x1FA);
            Assert.Equal(
            [
                (0x1F9, "01000000"),
                (0x1FB, "008000000500000005000101000c0005ff0000ffc7ceff02000c0005ff0000ffc7ceff05000c0005ff00009c0006ff19000600bc02"),
                (0x1FA, ""),
            ], dxfs);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_ConditionalFormats_UnsupportedDxfFeature_ThrowsBeforeWritingAndStaysUsable()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "refused.xlsb");
            var gradientDxf = new DifferentialStyle(fill: new GradientFill("linear",
                stop: [new Stop(new Color(rgb: "FF0000"), 0), new Stop(new Color(rgb: "0000FF"), 1)]));
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                var ex = Assert.Throws<UnsupportedFeatureException>(() => writer.WriteSheet(
                    new object?[][] { ["a", 1] },
                    new SheetOptions
                    {
                        ConditionalFormats = [new CellIsRule("A1:A2", "greaterThan", ["5"], dxf: gradientDxf)],
                    }, headers: false));
                Assert.Contains("GradientFill", ex.Message);
                writer.WriteSheet(new object?[][] { ["a", 1] }, headers: false);
            }
            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            Assert.Equal(1L, reader.GetRowsOfSheet("Data").First()[1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_CellIsTextOperator_ThrowsAndPreservesTarget()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "cellis-text.xlsb");
            File.WriteAllText(path, "SENTINEL");
            Assert.Throws<UnsupportedFeatureException>(() =>
            {
                using var writer = new XlsbWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions
                {
                    ConditionalFormats = [new CellIsRule("B2:B50", "containsText", ["\"x\""])],
                }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_NoConditionalFormats_NoCfRecords()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "plain.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a", 1] }, headers: false);
            }
            Assert.Empty(BinaryRecords(path, "xl/worksheets/sheet1.bin", 0x1CD));
            Assert.Empty(BinaryRecords(path, "xl/styles.bin", 0x1FB));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_StreamedSheetModeWritesConditionalFormats()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "streamed.xlsx");
            using (var writer = new XlsxWriter(path, InMemoryMode: false))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["h", 1], ["a", 2] }, new SheetOptions
                {
                    ConditionalFormats =
                    [
                        new CellIsRule("B1:B2", "greaterThan", ["1"], dxf: RedDxf()),
                        new DataBarRule("B1:B2", null, null, "638EC6"),
                    ],
                });
            }
            string rawSheet = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<conditionalFormatting sqref=\"B1:B2\">", rawSheet);
            Assert.Contains("<dataBar>", rawSheet);
            string styles = ReadEntry(path, "xl/styles.xml");
            Assert.Contains("<dxfs count=\"1\">", styles);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}

internal static class ConditionalFormattingTestProbe
{
    public static string ValueTextProbe(this FormatObject value) => value.ValueText();
}
