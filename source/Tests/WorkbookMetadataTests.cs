using SpreadSheetTasks;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class WorkbookMetadataTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-metadata-" + Guid.NewGuid().ToString("N"));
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

    [Fact]
    public void Protection_ValidatesInputsAndHashesPasswords()
    {
        Assert.Equal("CC1A", new SheetProtection(password: "abc").PasswordHash);
        Assert.Equal("CE4B", new SheetProtection(password: "").PasswordHash);
        Assert.Equal("CA9C", new SheetProtection(password: "12345").PasswordHash);
        Assert.Equal("ABCD", new SheetProtection(password: "ignored", hashedPassword: "ABCD").PasswordHash);
        Assert.Null(new SheetProtection().PasswordHash);
        Assert.Equal("CC1A", new WorkbookProtection(password: "abc").PasswordHash);
        Assert.Null(new WorkbookProtection().PasswordHash);
        Assert.Equal(new string('a', 15), new SheetProtection(password: new string('a', 15)).Password);

        Assert.Throws<ArgumentException>(() => new SheetProtection(password: new string('a', 16)));
        Assert.Throws<ArgumentException>(() => new SheetProtection(password: "ż"));
        Assert.Throws<ArgumentException>(() => new SheetProtection(hashedPassword: ""));
        Assert.Throws<ArgumentException>(() => new SheetProtection(hashedPassword: "12345"));
        Assert.Throws<ArgumentException>(() => new SheetProtection(hashedPassword: "12g4"));
        Assert.Throws<ArgumentException>(() => new SheetProtection(hashedPassword: " 12"));
        Assert.Throws<ArgumentException>(() => new WorkbookProtection(password: "ż"));
        Assert.Throws<ArgumentException>(() => new WorkbookProtection(password: new string('A', 16)));
    }

    [Fact]
    public void DefinedName_ValidatesAndSerializes()
    {
        var plain = new DefinedName("Rate", "=Data!$A$1", comment: "what it is: <a \"quoted\" & odd> name", hidden: true);
        Assert.Equal("Rate", plain.Name);
        Assert.Equal("Data!$A$1", plain.Formula);
        Assert.Equal(plain.Formula, plain.AttrText);
        Assert.True(plain.Hidden);
        Assert.Equal(
            "<definedName name=\"Rate\" hidden=\"1\" comment=\"what it is: &lt;a &quot;quoted&quot; &amp; odd&gt; name\">Data!$A$1</definedName>",
            plain.ToXml(["Data"]));

        var scoped = new DefinedName("Rates", "42", scope: "Data");
        Assert.Equal("Data", scoped.Scope);
        Assert.Contains("localSheetId=\"0\"", scoped.ToXml(["Data", "Other"]));
        Assert.Contains("localSheetId=\"1\"", scoped.ToXml(["Other", "Data"]));
        Assert.Throws<KeyNotFoundException>(() => scoped.ToXml(["Other"]));

        var indexed = new DefinedName("Indexed", "1", localSheetId: 1);
        Assert.Contains("localSheetId=\"1\"", indexed.ToXml(["A", "B"]));
        Assert.Contains("<definedName name=\"Indexed\" localSheetId=\"1\">1</definedName>", indexed.ToXml(["A", "B"]));
        Assert.DoesNotContain("comment=", new DefinedName("Empty", "1", comment: "").ToXml(["A"]));
        Assert.Equal("Stawka_ą", new DefinedName("Stawka_ą", "1").Name);
        Assert.Equal(@"\Test", new DefinedName(@"\Test", "1").Name);
        Assert.Equal("A1x", new DefinedName("A1x", "1").Name);

        foreach (string invalid in new[]
        {
            "A1", "R1C1", "C", "R", "_xlnm.Print_Area", "has space", "1name", new string('a', 256),
            "", "A1:B2", "$A$1", "1",
        })
        {
            Assert.Throws<ArgumentException>(() => new DefinedName(invalid, "0"));
        }
        Assert.Throws<ArgumentNullException>(() => new DefinedName(null!, "0"));
        Assert.Throws<ArgumentException>(() => new DefinedName("Good", ""));
        Assert.Throws<ArgumentException>(() => new DefinedName("Good", "="));
        Assert.Throws<ArgumentNullException>(() => new DefinedName("Good", null!));
        Assert.Throws<ArgumentException>(() => new DefinedName("Good", "bad\u0001formula"));
        Assert.Throws<ArgumentException>(() => new DefinedName("Good", "0", comment: "bad\u0002comment"));
        Assert.Throws<ArgumentOutOfRangeException>(() => new DefinedName("Good", "0", localSheetId: -1));
    }

    [Fact]
    public void XlsxWriter_WritesDefinedNamesProtectionAndOrdering()
    {
        string dir = NewTempDir();
        try
        {
            const string text = "what it is: <a \"quoted\" & odd> name";
            string path = Path.Combine(dir, "metadata.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.SetDefinedName(new DefinedName("Rates", "'Data'!$A$1"));
                writer.SetDefinedName(new DefinedName("Rates", "42", "Data"));
                writer.SetDefinedName(new DefinedName("Rate", "Data!$A$1", comment: text, hidden: true));
                writer.SetDefinedName(new DefinedName("Tmp", "1"));
                writer.SetDefinedName(new DefinedName("tmp", "2"));
                Assert.Equal(4, writer.GetDefinedNames().Count);
                Assert.Equal("tmp", writer.GetDefinedNames()[3].Name);
                Assert.Equal("2", writer.GetDefinedNames()[3].Formula);
                writer.SetWorkbookProtection(new WorkbookProtection(password: "abc"));
                writer.AddSheet("Data");
                writer.WriteSheet(
                    new object?[][] { ["name", 1], ["other", 2] },
                    new SheetOptions
                    {
                        AutoFilter = true,
                        Merges = ["A1:B1"],
                        SheetProtection = new SheetProtection(password: "abc", selectLockedCells: false),
                    },
                    headers: false);
            }

            string sheetXml = ReadEntryText(path, "xl/worksheets/sheet1.xml");
            Assert.Contains(
                "<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\" selectLockedCells=\"1\" selectUnlockedCells=\"0\" password=\"CC1A\"/>",
                sheetXml);
            int sheetDataEnd = sheetXml.IndexOf("</sheetData>", StringComparison.Ordinal);
            int protection = sheetXml.IndexOf("<sheetProtection ", StringComparison.Ordinal);
            int autoFilter = sheetXml.IndexOf("<autoFilter ", StringComparison.Ordinal);
            int mergeCells = sheetXml.IndexOf("<mergeCells ", StringComparison.Ordinal);
            Assert.True(sheetDataEnd >= 0 && protection > sheetDataEnd);
            Assert.True(autoFilter > protection);
            Assert.True(mergeCells > autoFilter);

            string workbookXml = ReadEntryText(path, "xl/workbook.xml");
            int workbookPr = workbookXml.IndexOf("<workbookPr ", StringComparison.Ordinal);
            int workbookProtection = workbookXml.IndexOf("<workbookProtection ", StringComparison.Ordinal);
            int bookViews = workbookXml.IndexOf("<bookViews>", StringComparison.Ordinal);
            Assert.True(workbookPr >= 0 && workbookProtection > workbookPr && bookViews > workbookProtection);
            Assert.Contains(
                "<workbookProtection lockStructure=\"1\" workbookPassword=\"CC1A\"/>",
                workbookXml);

            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XDocument workbook = LoadXmlEntry(path, "xl/workbook.xml");
            List<XElement> names = workbook.Root!.Element(ns + "definedNames")!.Elements(ns + "definedName").ToList();
            Assert.Equal(5, names.Count);
            Assert.Equal("_xlnm._FilterDatabase", names[0].Attribute("name")!.Value);
            Assert.Equal("Rates", names[1].Attribute("name")!.Value);
            Assert.Null(names[1].Attribute("localSheetId"));
            Assert.Equal("'Data'!$A$1", names[1].Value);
            Assert.Equal("Rates", names[2].Attribute("name")!.Value);
            Assert.Equal("0", names[2].Attribute("localSheetId")!.Value);
            Assert.Equal("42", names[2].Value);
            Assert.Equal("Rate", names[3].Attribute("name")!.Value);
            Assert.Equal("1", names[3].Attribute("hidden")!.Value);
            Assert.Equal(text, names[3].Attribute("comment")!.Value);
            Assert.Equal("Data!$A$1", names[3].Value);
            Assert.Equal("tmp", names[4].Attribute("name")!.Value);
            Assert.Equal("2", names[4].Value);
            Assert.Null(names[4].Attribute("hidden"));
            Assert.Null(names[4].Attribute("comment"));

            Assert.True(File.Exists(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_RemoveDefinedNameScopesAndDisabledProtection()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "removed.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.SetDefinedName(new DefinedName("Keep", "1"));
                writer.SetDefinedName(new DefinedName("Drop", "2"));
                writer.SetDefinedName(new DefinedName("Drop", "3", scope: "Data"));
                writer.SetDefinedName(new DefinedName("Scoped", "4", scope: "Data"));
                writer.RemoveDefinedName("DROP");
                Assert.Equal(3, writer.GetDefinedNames().Count);
                Assert.Equal("3", writer.GetDefinedNames().Single(n => n.Name == "Drop").Formula);
                Assert.Equal("Data", writer.GetDefinedNames().Single(n => n.Name == "Drop").Scope);
                writer.RemoveDefinedName("drop", "Data");
                writer.RemoveDefinedName("Scoped", "Other");
                writer.RemoveDefinedName("Missing");
                Assert.Equal(2, writer.GetDefinedNames().Count);
                Assert.Throws<ArgumentException>(() => writer.RemoveDefinedName("A1"));
                Assert.Throws<ArgumentNullException>(() => writer.RemoveDefinedName(null!));
                writer.SetWorkbookProtection(new WorkbookProtection(lockStructure: false));
                writer.AddSheet("Data");
                writer.WriteSheet(
                    new object?[][] { ["x"] },
                    new SheetOptions { SheetProtection = new SheetProtection(enabled: false) },
                    headers: false);
            }

            string sheetXml = ReadEntryText(path, "xl/worksheets/sheet1.xml");
            Assert.DoesNotContain("<sheetProtection", sheetXml);
            string workbookXml = ReadEntryText(path, "xl/workbook.xml");
            Assert.DoesNotContain("<workbookProtection", workbookXml);
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            List<XElement> names = LoadXmlEntry(path, "xl/workbook.xml").Root!
                .Element(ns + "definedNames")!.Elements(ns + "definedName").ToList();
            Assert.Equal(new[] { "Keep", "Scoped" }, names.Select(n => n.Attribute("name")!.Value).ToArray());
            Assert.Equal("4", names[1].Value);
            Assert.Equal("0", names[1].Attribute("localSheetId")!.Value);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_MissingDefinedNameScopeThrowsAtSaveAndPreservesTarget()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "broken.xlsx");
            File.WriteAllText(path, "SENTINEL");
            Assert.Throws<KeyNotFoundException>(() =>
            {
                using var writer = new XlsxWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
                writer.SetDefinedName(new DefinedName("Bad", "1", scope: "Nope"));
            });
            Assert.Equal("SENTINEL", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_WritesDefinedNamesAndProtectionRecords()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "protected.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.SetDefinedName(new DefinedName("Rate", "Data!$A$1", comment: "the rate", hidden: true));
                Assert.Single(writer.GetDefinedNames());
                writer.RemoveDefinedName("Rate");
                Assert.Empty(writer.GetDefinedNames());
                writer.SetDefinedName(new DefinedName("Rate", "Data!$A$1", comment: "the rate", hidden: true));
                writer.WriteSheet(
                    new object?[][] { ["x"] },
                    new SheetOptions
                    {
                        SheetProtection = new SheetProtection(
                            password: "abc",
                            selectLockedCells: false,
                            selectUnlockedCells: true),
                    },
                    headers: false);
                writer.SetWorkbookProtection(new WorkbookProtection(password: "abc"));
            }

            byte[] sheet = ReadEntry(path, "xl/worksheets/sheet1.bin");
            List<(int Id, int Offset, int Length)> sheetRecords = ReadRecords(sheet);
            var protection = Assert.Single(sheetRecords, r => r.Id == 0x217);
            Assert.Equal(66, protection.Length);
            Assert.Equal((ushort)0xCC1A, BinaryPrimitives.ReadUInt16LittleEndian(sheet.AsSpan(protection.Offset, 2)));
            Assert.Equal(1u, BinaryPrimitives.ReadUInt32LittleEndian(sheet.AsSpan(protection.Offset + 2, 4)));
            Assert.Equal(0u, BinaryPrimitives.ReadUInt32LittleEndian(sheet.AsSpan(protection.Offset + 2 + 11 * 4, 4)));
            Assert.Equal(1u, BinaryPrimitives.ReadUInt32LittleEndian(sheet.AsSpan(protection.Offset + 2 + 15 * 4, 4)));
            int endSheetData = sheetRecords.Single(r => r.Id == 0x92).Offset;
            Assert.True(protection.Offset > endSheetData);

            byte[] workbook = ReadEntry(path, "xl/workbook.bin");
            List<(int Id, int Offset, int Length)> workbookRecords = ReadRecords(workbook);
            var bookProtection = Assert.Single(workbookRecords, r => r.Id == 0x216);
            Assert.Equal(6, bookProtection.Length);
            Assert.Equal((ushort)0xCC1A, BinaryPrimitives.ReadUInt16LittleEndian(workbook.AsSpan(bookProtection.Offset, 2)));
            Assert.Equal((ushort)0, BinaryPrimitives.ReadUInt16LittleEndian(workbook.AsSpan(bookProtection.Offset + 2, 2)));
            Assert.Equal((ushort)1, BinaryPrimitives.ReadUInt16LittleEndian(workbook.AsSpan(bookProtection.Offset + 4, 2)));
            int bookViews = workbookRecords.Single(r => r.Id == 0x87).Offset;
            Assert.True(bookProtection.Offset < bookViews);

            // The defined name is a BrtName: hidden flag, global scope, and the
            // comment wide string after its parsed formula. The earlier
            // set/remove leaves a tombstone record in the first slot.
            var nameRecords = workbookRecords.Where(r => r.Id == 0x27).ToList();
            Assert.Equal(2, nameRecords.Count);
            static string PayloadName(byte[] workbookBytes, (int Id, int Offset, int Length) record)
            {
                uint length = BitConverter.ToUInt32(workbookBytes, record.Offset + 9);
                return Encoding.Unicode.GetString(workbookBytes, record.Offset + 13, (int)length * 2);
            }
            Assert.Equal("_xlspy_deleted_0_1", PayloadName(workbook, nameRecords[0]));
            var nameRecord = Assert.Single(nameRecords, r => PayloadName(workbook, r) == "Rate");
            byte[] namePayload = workbook[nameRecord.Offset..(nameRecord.Offset + nameRecord.Length)];
            Assert.Equal(1u, BitConverter.ToUInt32(namePayload, 0));
            Assert.Equal(0xFFFFFFFFu, BitConverter.ToUInt32(namePayload, 5));
            uint nameLength = BitConverter.ToUInt32(namePayload, 9);
            Assert.Equal("Rate", Encoding.Unicode.GetString(namePayload, 13, (int)nameLength * 2));
            int formulaOffset = 13 + (int)nameLength * 2;
            uint tokenLength = BitConverter.ToUInt32(namePayload, formulaOffset);
            Assert.Equal("3a0000000000000000", Convert.ToHexString(namePayload.AsSpan(formulaOffset + 4, (int)tokenLength)).ToLowerInvariant());
            int commentOffset = formulaOffset + 4 + (int)tokenLength + 4;
            uint commentLength = BitConverter.ToUInt32(namePayload, commentOffset);
            Assert.Equal("the rate", Encoding.Unicode.GetString(namePayload, commentOffset + 4, (int)commentLength * 2));

            // With a formula context the workbook asks Excel to recalculate.
            var calcProp = Assert.Single(workbookRecords, r => r.Id == 0x9D);
            Assert.Equal(26, calcProp.Length);
            Assert.Equal(0u, BitConverter.ToUInt32(workbook, calcProp.Offset));
            Assert.Equal(1u, BitConverter.ToUInt32(workbook, calcProp.Offset + 4));
            Assert.Equal((ushort)0x7B, BitConverter.ToUInt16(workbook, calcProp.Offset + 24));

            string disabled = Path.Combine(dir, "disabled.xlsb");
            using (var writer = new XlsbWriter(disabled))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                    new object?[][] { ["x"] },
                    new SheetOptions { SheetProtection = new SheetProtection(enabled: false) },
                    headers: false);
                writer.SetWorkbookProtection(new WorkbookProtection(lockStructure: false));
            }
            Assert.DoesNotContain(ReadRecords(ReadEntry(disabled, "xl/worksheets/sheet1.bin")), r => r.Id == 0x217);
            Assert.DoesNotContain(ReadRecords(ReadEntry(disabled, "xl/workbook.bin")), r => r.Id == 0x216);

            // No protection option keeps the template's default record.
            string plain = Path.Combine(dir, "plain.xlsb");
            using (var writer = new XlsbWriter(plain))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
            }
            Assert.Contains(ReadRecords(ReadEntry(plain, "xl/worksheets/sheet1.bin")), r => r.Id == 0x217);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
