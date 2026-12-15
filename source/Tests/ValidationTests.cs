using SpreadSheetTasks;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class ValidationTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-validation-" + Guid.NewGuid().ToString("N"));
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

    private static List<(int Id, string Hex)> ValidationRecords(string path)
    {
        byte[] sheet = ReadEntryBytes(path, "xl/worksheets/sheet1.bin");
        return ReadRecords(sheet)
            .Where(record => record.Id is 0x23D or 0x40 or 0x23E)
            .Select(record => (record.Id, Convert.ToHexString(sheet.AsSpan(record.Offset, record.Length)).ToLowerInvariant()))
            .ToList();
    }

    [Theory]
    [InlineData("list", "A1:A5", "\"New,Active,Closed\"", null, null, null)]
    [InlineData("list", "A1:A5", "OFFSET($B$2,0,0,COUNTA($B:$B)-1,1)", null, null, null)]
    [InlineData("list", "A1:A5", "'Lists, 2024'!$A$1:$A$5", null, null, null)]
    [InlineData("whole", "B1:B5", 1, 100, null, null)]
    [InlineData("decimal", "C1", 0.5, null, "greater_than", null)]
    [InlineData("date", "D1", "=DATE(2024,1,1)", null, "greater_than_or_equal", null)]
    [InlineData("text_length", "E1 E2:F4", 10, null, "less_than", null)]
    [InlineData("custom", "F1:F5", "=MOD(F1,2)=0", null, null, null)]
    public void DataValidation_AcceptsValidRules(string type, string sqref, object? f1, object? f2, string? op, string? _)
    {
        var rule = new DataValidation(type, sqref, formula1: f1, formula2: f2, operatorName: op);
        Assert.Equal(type, rule.Type);
        Assert.Equal(sqref, rule.Sqref);
        Assert.Equal(type == "text_length" ? "textLength" : type, rule.OoxmlType);
        Assert.NotNull(rule.Formula1);
    }

    [Theory]
    [InlineData("Yes,No")]
    [InlineData("$B$1:$B$2,$C$1")]
    [InlineData("OFFSET($B$1,0,0),X")]
    public void DataValidation_ListRejectsUnquotedCommaLists(string formula)
    {
        var ex = Assert.Throws<ArgumentException>(() => new DataValidation("list", "A1:A5", formula));
        Assert.Contains("double quotes", ex.Message);
    }

    [Fact]
    public void DataValidation_RejectsInvalidCombinations()
    {
        Assert.Throws<ArgumentException>(() => new DataValidation("nope", "A1", "1"));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, errorStyle: "nope"));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, operatorName: "nope"));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, operatorName: "greater_than"));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, operatorName: "between"));
        Assert.Throws<ArgumentException>(() => new DataValidation("list", "A1", "\"a\"", operatorName: "equal"));
        Assert.Throws<ArgumentException>(() => new DataValidation("list", "A1", "\"a\"", "b"));
        Assert.Throws<ArgumentException>(() => new DataValidation("list", "A1"));
        Assert.Throws<ArgumentException>(() => new DataValidation("list", "A1", "\"unterminated"));
        Assert.Throws<ArgumentException>(() => new DataValidation("list", "A1", "\"" + new string('a', 256) + "\""));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, showDropDown: false));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", true, 2));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", ""));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, prompt: "hi"));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, error: "bad", showErrorMessage: false));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, promptTitle: new string('a', 33)));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", 1, 2, error: new string('a', 256)));
        Assert.Throws<ArgumentException>(() => new DataValidation("list", "A1", "\"a\"", prompt: "hi"));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "not-a-range", 1, 2));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", new[] { "A1", "bad" }, 1, 2));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", Array.Empty<string>(), 1, 2));
        Assert.Throws<ArgumentException>(() => new DataValidation("whole", "A1", new object()));
    }

    [Fact]
    public void DataValidation_NormalizesOperands()
    {
        var whole = new DataValidation("whole", new[] { "A1", "B2:C3" }, 1, 100);
        Assert.Equal("A1 B2:C3", whole.Sqref);
        Assert.Equal("1", whole.Formula1);
        Assert.Equal("100", whole.Formula2);
        Assert.Equal("between", whole.Operator);
        Assert.True(whole.AllowBlank);
        Assert.True(whole.ShowDropDown);
        Assert.False(whole.ShowInputMessage);
        Assert.True(whole.ShowErrorMessage);
        Assert.Equal("stop", whole.ErrorStyle);

        var decimalRule = new DataValidation("decimal", "A1", 0.5, operatorName: "greater_than");
        Assert.Equal("0.5", decimalRule.Formula1);
        Assert.Null(decimalRule.Formula2);
        Assert.Equal("greaterThan", decimalRule.OoxmlOperator);

        Assert.Equal("1", new DataValidation("whole", "A1", new DateTime(1900, 1, 1), 2).Formula1);
        Assert.Equal("45292", new DataValidation("whole", "A1", new DateTime(2024, 1, 1), 2).Formula1!.Split('.')[0]);
        Assert.Equal("0.3333333333333333", new DataValidation("time", "A1", new TimeSpan(8, 0, 0), operatorName: "less_than_or_equal").Formula1);
        Assert.Equal("0.3333333333333333", new DataValidation("time", "A1", new TimeOnly(8, 0, 0), operatorName: "less_than_or_equal").Formula1);
        Assert.Equal("DATE(2024,1,1)", new DataValidation("date", "A1", "=DATE(2024,1,1)", 2).Formula1);

        var custom = new DataValidation("custom", "F1:F5", "=MOD(F1,2)=0");
        Assert.Equal("MOD(F1,2)=0", custom.Formula1);
        Assert.Null(custom.Operator);
        Assert.Null(custom.Formula2);
    }

    [Fact]
    public void XlsxWriter_WritesDataValidationXml()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "validation.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["a", "b", "c"],
                    [null, null, null],
                }, new SheetOptions
                {
                    DataValidations =
                    [
                        new DataValidation("list", "A2:A10", "\"New,Active,Closed\"",
                            promptTitle: "Status", prompt: "Choose", showInputMessage: true,
                            errorTitle: "Error", error: "Only from the list"),
                        new DataValidation("list", "B2:B10", "$H$2:$H$4", showDropDown: false, allowBlank: false),
                        new DataValidation("whole", "D2:D10", 1, 100, errorStyle: "warning"),
                        new DataValidation("decimal", "E2:E10", 0.5, operatorName: "greater_than", errorStyle: "information"),
                        new DataValidation("date", "F2:F10", new DateTime(2024, 1, 1), new DateTime(2024, 12, 31), operatorName: "not_between"),
                        new DataValidation("time", "G2", new TimeSpan(8, 0, 0), operatorName: "less_than_or_equal"),
                        new DataValidation("text_length", "I2:I10 K2:K3", 10, operatorName: "less_than", showErrorMessage: false),
                        new DataValidation("custom", "J2:J10", "MOD(J2,2)=0"),
                    ],
                }, headers: false);
            }

            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XElement validations = sheet.Root!.Element(ns + "dataValidations")!;
            Assert.Equal("8", validations.Attribute("count")!.Value);
            var rules = validations.Elements(ns + "dataValidation").ToList();
            Assert.Equal(8, rules.Count);

            XElement first = rules[0];
            Assert.Equal("list", first.Attribute("type")!.Value);
            Assert.Null(first.Attribute("errorStyle"));
            Assert.Null(first.Attribute("operator"));
            Assert.Equal("1", first.Attribute("allowBlank")!.Value);
            Assert.Equal("1", first.Attribute("showInputMessage")!.Value);
            Assert.Equal("1", first.Attribute("showErrorMessage")!.Value);
            Assert.Null(first.Attribute("showDropDown"));
            Assert.Equal("Status", first.Attribute("promptTitle")!.Value);
            Assert.Equal("Choose", first.Attribute("prompt")!.Value);
            Assert.Equal("Error", first.Attribute("errorTitle")!.Value);
            Assert.Equal("Only from the list", first.Attribute("error")!.Value);
            Assert.Equal("A2:A10", first.Attribute("sqref")!.Value);
            Assert.Equal("\"New,Active,Closed\"", first.Element(ns + "formula1")!.Value);

            XElement second = rules[1];
            Assert.Equal("1", second.Attribute("showDropDown")!.Value);
            Assert.Equal("0", second.Attribute("allowBlank")!.Value);
            Assert.Equal("$H$2:$H$4", second.Element(ns + "formula1")!.Value);

            XElement third = rules[2];
            Assert.Equal("whole", third.Attribute("type")!.Value);
            Assert.Equal("warning", third.Attribute("errorStyle")!.Value);
            Assert.Null(third.Attribute("operator"));
            Assert.Equal("1", third.Element(ns + "formula1")!.Value);
            Assert.Equal("100", third.Element(ns + "formula2")!.Value);

            Assert.Equal("notBetween", rules[4].Attribute("operator")!.Value);
            Assert.Equal("45292", rules[4].Element(ns + "formula1")!.Value.Split('.')[0]);
            Assert.Equal("lessThanOrEqual", rules[5].Attribute("operator")!.Value);
            Assert.Equal("textLength", rules[6].Attribute("type")!.Value);
            Assert.Equal("I2:I10 K2:K3", rules[6].Attribute("sqref")!.Value);
            Assert.Null(rules[6].Attribute("showErrorMessage"));
            Assert.Equal("custom", rules[7].Attribute("type")!.Value);
            Assert.Equal("J2:J10", rules[7].Attribute("sqref")!.Value);
            Assert.Equal("MOD(J2,2)=0", rules[7].Element(ns + "formula1")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_DataValidationAttributesAreEscapedAndPlacementIsSchemaOrder()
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
                    DataValidations =
                    [
                        new DataValidation("whole", "A1", 1, 2,
                            promptTitle: "T \"x\" & <y>\nline", prompt: "P&Q", showInputMessage: true,
                            errorTitle: "E\t1", error: "Bad <value> & more"),
                        new DataValidation("custom", "B1", "AND(B1<>\"\",B1<5)"),
                    ],
                    AutoFilter = true,
                }, headers: false);
            }

            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XElement root = sheet.Root!;
            var names = root.Elements().Select(e => e.Name.LocalName).ToList();
            Assert.True(names.IndexOf("mergeCells") < names.IndexOf("dataValidations"));
            Assert.True(names.IndexOf("dataValidations") < names.IndexOf("pageMargins"));

            XElement first = root.Element(ns + "dataValidations")!.Elements(ns + "dataValidation").First();
            Assert.Equal("T \"x\" & <y>\nline", first.Attribute("promptTitle")!.Value);
            Assert.Equal("P&Q", first.Attribute("prompt")!.Value);
            Assert.Equal("Bad <value> & more", first.Attribute("error")!.Value);
            XElement custom = root.Element(ns + "dataValidations")!.Elements(ns + "dataValidation").Last();
            Assert.Equal("AND(B1<>\"\",B1<5)", custom.Element(ns + "formula1")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_NoValidationsWritesNoElement()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "none.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a"] }, headers: false);
            }
            XDocument sheet = LoadXmlEntry(path, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            Assert.Null(sheet.Root!.Element(ns + "dataValidations"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_DataValidations_WriteRecordsMatchingXlspy()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "validations.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a", 1] }, new SheetOptions
                {
                    DataValidations =
                    [
                        new DataValidation("list", "A2:A50", "\"North,South,East\""),
                        new DataValidation("whole", "J2:J50", 1, 100),
                        new DataValidation("custom", "F1:F5", "MOD(F1,2)=0"),
                        new DataValidation("list", "G2:G10", "\"a,b\"", allowBlank: false, showDropDown: false,
                            showInputMessage: true, promptTitle: "Pick", prompt: "Choose one",
                            showErrorMessage: true, errorTitle: "Bad", error: "Not allowed", errorStyle: "warning"),
                    ],
                }, headers: false);
            }

            Assert.Equal(
            [
                (0x23D, "000000000000000000000000000004000000"),
                (0x40, "830108000100000001000000310000000000000000000000ffffffffffffffffffffffffffffffff230000001710004e006f007200740068002c0053006f007500740068002c004500610073007400000000000000000000000000"),
                (0x40, "010108000100000001000000310000000900000009000000ffffffffffffffffffffffffffffffff030000001e010000000000030000001e640000000000"),
                (0x40, "070108000100000000000000040000000500000005000000ffffffffffffffffffffffffffffffff110000004c0000000000c01e02004127001e00000b000000000000000000000000"),
                (0x40, "93020c000100000001000000090000000600000006000000030000004200610064000b0000004e006f007400200061006c006c006f00770065006400040000005000690063006b000a000000430068006f006f007300650020006f006e0065000900000017030061002c006200000000000000000000000000"),
                (0x23E, ""),
            ], ValidationRecords(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_DataValidationListRange_UsesExternalSheetReference()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "list-range.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions
                {
                    DataValidations = [new DataValidation("list", "B2:B50", "Lists!$A$2:$A$9")],
                }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { ["one"], ["two"] }, headers: false);
            }

            Assert.Equal(
            [
                (0x23D, "000000000000000000000000000001000000"),
                (0x40, "030108000100000001000000310000000100000001000000ffffffffffffffffffffffffffffffff0f0000003b0000010000000800000000000000000000000000000000000000"),
                (0x23E, ""),
            ], ValidationRecords(path));

            byte[] workbook = ReadEntryBytes(path, "xl/workbook.bin");
            var externals = Assert.Single(ReadRecords(workbook), r => r.Id == 0x16A);
            Assert.Equal(1u, BitConverter.ToUInt32(workbook, externals.Offset));
            Assert.Equal(1, BitConverter.ToInt32(workbook, externals.Offset + 8));
            Assert.Equal(1, BitConverter.ToInt32(workbook, externals.Offset + 12));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_NoDataValidations_NoValidationRecords()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "plain.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a", 1] }, new SheetOptions
                {
                    DataValidations = [],
                }, headers: false);
            }
            Assert.Empty(ValidationRecords(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_DataValidationUnknownSheet_ThrowsAtSaveAndPreservesTarget()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "unknown-sheet.xlsb");
            File.WriteAllText(path, "SENTINEL");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["a"] }, new SheetOptions
                {
                    DataValidations = [new DataValidation("list", "A2:A50", "Nope!$A$2:$A$9")],
                }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
