using SpreadSheetTasks;
using System.IO.Compression;
using System.Text;

namespace Tests;

[Collection("Sequential")]
public class FormulaTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-formula-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static string ReadEntry(string path, string entryName)
    {
        using var archive = ZipFile.OpenRead(path);
        var entry = archive.GetEntry(entryName) ?? throw new InvalidOperationException(entryName + " missing");
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static object?[][] SampleRows() =>
    [
        ["x", 2, new Formula("B1*3", value: 6)],
        [new Formula("SUM(B1:B2)", value: 8), "=notformula", new Formula("XLOOKUP(\"a\",A1:A2,B1:B2)", value: 2)],
        [new ArrayFormula("A3:B3", "A1:B2*2"), 9, new Formula("LET(x,1,x+1)", value: 2)],
    ];

    [Fact]
    public void XlsxWriter_Formula_WritesFormulaAndCachedValue()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formulas.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleRows(), headers: false);
            }

            string xml = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<f>B1*3</f><v>6</v>", xml);
            Assert.Contains("<f>SUM(B1:B2)</f><v>8</v>", xml);
            Assert.Contains("<f>_xlfn.XLOOKUP(", xml);
            Assert.Contains("<f t=\"array\" ref=\"A3:B3\">A1:B2*2</f>", xml);
            Assert.Contains("<f>_xlfn.LET(_xlpm.x,1,_xlpm.x+1)</f><v>2</v>", xml);
            // A plain string starting with '=' stays text, never a formula.
            Assert.DoesNotContain("<f>notformula</f>", xml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxReader_CachedValues_ByDefault()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formulas.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleRows(), headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(6L, rows[0][2]);
            Assert.Equal(8L, rows[1][0]);
            Assert.Equal("=notformula", rows[1][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxReader_ReturnFormulas_ReturnsFormulaText()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formulas.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleRows(), headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true };
            reader.Open(path);
            reader.ActualSheetName = "Data";
            Assert.True(reader.Read());
            Assert.Equal(ExcelDataType.Formula, reader.GetExcelDataType(2));
            Assert.Equal("=B1*3", reader.GetString(2));
            Assert.Equal("=B1*3", reader.GetValue(2));

            using var reader2 = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true };
            reader2.Open(path);
            var rows = reader2.GetRowsOfSheet("Data").ToList();
            Assert.Equal("=SUM(B1:B2)", rows[1][0]);
            Assert.Equal("=_xlfn.XLOOKUP(\"a\",A1:A2,B1:B2)", rows[1][2]);
            Assert.Equal("=A1:B2*2", rows[2][0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_FormattedCellWithFormula_WritesFormulaWithFormatStyle()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formatted.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [2, new FormattedCell(new Formula("A1*2", value: 4), F.THOUSANDS_SEP)],
                }, headers: false);
            }

            string xml = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<f>A1*2</f><v>4</v>", xml);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_ArrayFormulaAwayFromAnchor_Throws()
    {
        using var stream = new MemoryStream();
        using var writer = new XlsxWriter(stream);
        writer.AddSheet("Data");
        Assert.Throws<ArgumentException>(() =>
            writer.WriteSheet(new object?[][] { [1, new ArrayFormula("A2:B2", "A1*2")] }, headers: false));
    }

    [Fact]
    public void XlsbWriter_Formula_WritesFormulaAndCachedValue()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formulas.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleRows(), headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(6L, rows[0][2]);
            Assert.Equal(8L, rows[1][0]);
            Assert.Equal("=notformula", rows[1][1]);
            Assert.Equal(2L, rows[1][2]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_DataTableFormula_ThrowsUnsupportedFeature()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "datatable.xlsb");
            File.WriteAllText(path, "SENTINEL");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                Assert.Throws<UnsupportedFeatureException>(() =>
                    writer.WriteSheet(new object?[][] { [new DataTableFormula("A1:B2")] }, headers: false));
            }
            Assert.Equal("SENTINEL", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbReader_ReturnFormulas_ReturnsFormulaText()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formulas.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleRows(), headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true };
            reader.Open(path);
            reader.ActualSheetName = "Data";
            Assert.True(reader.Read());
            Assert.Equal(ExcelDataType.Formula, reader.GetExcelDataType(2));
            Assert.Equal("=B1*3", reader.GetString(2));
            Assert.Equal("=B1*3", reader.GetValue(2));

            using var reader2 = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true };
            reader2.Open(path);
            var rows = reader2.GetRowsOfSheet("Data").ToList();
            Assert.Equal("=SUM(B1:B2)", rows[1][0]);
            Assert.Equal("=notformula", rows[1][1]);
            Assert.Equal("=_xlfn.XLOOKUP(\"a\",A1:A2,B1:B2)", rows[1][2]);
            // Array anchor carries the formula text; followers keep cached values.
            Assert.Equal("=A1:B2*2", rows[2][0]);
            Assert.Equal(9L, rows[2][1]);
            Assert.Equal("=_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", rows[2][2]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbReader_ReturnFormulas_SharedFormulasExpandPerCell()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "shared.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["h", "v"],
                    [10, 20],
                    [20, 40],
                }, headers: false);
            }
            MakeSharedFormulaFile(path);

            using var reader = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true };
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("=A2*2", rows[1][1]);
            Assert.Equal("=A3*2", rows[2][1]);

            using var cached = new XlsxOrXlsbReadOrEdit();
            cached.Open(path);
            var cachedRows = cached.GetRowsOfSheet("Data").ToList();
            Assert.Equal(20L, cachedRows[1][1]);
            Assert.Equal(40L, cachedRows[2][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    // Rewrites the B2/B3 cells of sheet1.bin as shared-formula members
    // (PtgExp pointing at B2) plus a BrtFmlaShared group holding A2*2 with
    // relative references, mirroring xlspy's shared-formula fixture.
    private static void MakeSharedFormulaFile(string path)
    {
        byte[] sheet;
        using (var archive = ZipFile.OpenRead(path))
        {
            using var stream = archive.GetEntry("xl/worksheets/sheet1.bin")!.Open();
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            sheet = memory.ToArray();
        }

        static int ReadVarint(byte[] data, ref int offset)
        {
            int value = 0;
            int shift = 0;
            while (true)
            {
                byte b = data[offset++];
                value |= (b & 0x7F) << shift;
                if ((b & 0x80) == 0)
                    return value;
                shift += 7;
            }
        }

        static byte[] Varint(uint value)
        {
            var bytes = new List<byte>();
            while (value >= 0x80)
            {
                bytes.Add((byte)((value & 0x7F) | 0x80));
                value >>= 7;
            }
            bytes.Add((byte)value);
            return bytes.ToArray();
        }

        static byte[] Record(uint id, byte[] payload)
            => Varint(id).Concat(Varint((uint)payload.Length)).Concat(payload).ToArray();

        static byte[] Parsed(byte[] tokens)
            => BitConverter.GetBytes((uint)tokens.Length).Concat(tokens)
                .Concat(BitConverter.GetBytes(0u)).ToArray();

        var sharedTokens = new byte[] { 0x4C }
            .Concat(BitConverter.GetBytes(0))
            .Concat(BitConverter.GetBytes((ushort)0xFFFF))
            .Concat(new byte[] { 0x1E, 0x02, 0x00, 0x05 })
            .ToArray();
        byte[] sharedGroupPayload = BitConverter.GetBytes(1u).Concat(BitConverter.GetBytes(2u))
            .Concat(BitConverter.GetBytes(1u)).Concat(BitConverter.GetBytes(1u))
            .Concat(Parsed(sharedTokens)).ToArray();

        using var output = new MemoryStream();
        int offset = 0;
        int row = -1;
        bool insertedGroup = false;
        while (offset < sheet.Length)
        {
            int headerStart = offset;
            int id = ReadVarint(sheet, ref offset);
            int length = ReadVarint(sheet, ref offset);
            int dataStart = offset;
            int dataEnd = dataStart + length;
            offset = dataEnd;

            if (id == 0x0000 && length >= 4)
            {
                row = BitConverter.ToInt32(sheet, dataStart);
                output.Write(sheet, headerStart, dataEnd - headerStart);
                continue;
            }

            int column = length >= 8 ? BitConverter.ToInt32(sheet, dataStart) : -1;
            if (id is 0x0002 or 0x0005 && column == 1 && row is 1 or 2)
            {
                int style = BitConverter.ToInt32(sheet, dataStart + 4);
                byte[] tokens = new byte[] { 0x01 }.Concat(BitConverter.GetBytes(1u)).ToArray();
                byte[] parsed = BitConverter.GetBytes(5u).Concat(tokens)
                    .Concat(BitConverter.GetBytes(4u)).Concat(BitConverter.GetBytes(1u)).ToArray();
                byte[] payload = BitConverter.GetBytes(1u).Concat(BitConverter.GetBytes(style))
                    .Concat(BitConverter.GetBytes(row == 1 ? 20d : 40d))
                    .Concat(new byte[] { 0x01, 0x00 }).Concat(parsed).ToArray();
                output.Write(Record(0x0009, payload));
                if (!insertedGroup)
                {
                    output.Write(Record(0x1AB, sharedGroupPayload));
                    insertedGroup = true;
                }
                continue;
            }

            output.Write(sheet, headerStart, dataEnd - headerStart);
        }
        Assert.True(insertedGroup);

        using var updateArchive = ZipFile.Open(path, ZipArchiveMode.Update);
        updateArchive.GetEntry("xl/worksheets/sheet1.bin")!.Delete();
        using var entryStream = updateArchive.CreateEntry("xl/worksheets/sheet1.bin").Open();
        byte[] updated = output.ToArray();
        entryStream.Write(updated, 0, updated.Length);
    }

    [Fact]
    public void XlsbReader_ReturnFormulas_DecodesNamesCrossSheetAndStructuredRefs()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "decoded.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.SetDefinedName(new DefinedName("Rate", "Data!$B$1"));
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", 2],
                    ["b", 3],
                    [new Formula("SUM(Tbl[Qty])", value: 5), new Formula("Rate*2", value: 4)],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                }, headers: false);
                writer.AddSheet("Calc");
                writer.WriteSheet(new object?[][] { [new Formula("SUM(Data!B2:B3)", value: 5)] }, headers: false);
            }

            using var reader = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true };
            reader.Open(path);
            var dataRows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("=SUM(Tbl[qty])", dataRows[3][0]);
            Assert.Equal("=Rate*2", dataRows[3][1]);
            var calcRows = reader.GetRowsOfSheet("Calc").ToList();
            Assert.Equal("=SUM('Data'!B2:B3)", calcRows[0][0]);

            // Cached values are unaffected without ReturnFormulas.
            using var cached = new XlsxOrXlsbReadOrEdit();
            cached.Open(path);
            var cachedRows = cached.GetRowsOfSheet("Data").ToList();
            Assert.Equal(5L, cachedRows[3][0]);
            Assert.Equal(4L, cachedRows[3][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void FormulaTextEncoder_InvalidFormula_Throws()
    {
        Assert.Throws<ArgumentException>(() => FormulaTextEncoder.Encode("SUM("));
        Assert.Throws<ArgumentException>(() => FormulaTextEncoder.Encode("="));
        Assert.Equal("SUM(A1:A2)", FormulaTextEncoder.Encode("=SUM(A1:A2)"));
        Assert.Equal("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)", FormulaTextEncoder.Encode("LET(x,1,x+1)"));
        Assert.Equal("_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)", FormulaTextEncoder.Encode("LAMBDA(x,x*2)"));
        // A closing parenthesis right after a quoted string is balanced.
        Assert.Equal("IF(A1>0,\"yes\",\"no\")", FormulaTextEncoder.Encode("IF(A1>0,\"yes\",\"no\")"));
        Assert.Equal("_xlfn.CONCAT(\"a\")", FormulaTextEncoder.Encode("CONCAT(\"a\")"));
    }

    [Fact]
    public void ReferenceShifter_ShiftsRelativeReferencesOnly()
    {
        string shifted = ReferenceShifter.Shift("A1+$B$2+C$3+$D4+LOG10(A1)+\"A1\"+Sheet2!A1+A:A+1:1+$A:$B+$1:$2", 1, 1);
        Assert.Equal("B2+$B$2+D$3+$D5+LOG10(B2)+\"A1\"+Sheet2!B2+B:B+2:2+$A:$B+$1:$2", shifted);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SharedFormulas_ExpandPerCell(bool disableFastReader)
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "shared.xlsx");
            CreateSharedFormulaPackage(path);

            using var reader = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true, _disableFastXlsxReader = disableFastReader };
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Sheet1").ToList();
            Assert.Equal("=A1*2", rows[0][1]);
            Assert.Equal("=A2*2", rows[1][1]);
            Assert.Equal("=A3*2", rows[2][1]);

            using var cached = new XlsxOrXlsbReadOrEdit { _disableFastXlsxReader = disableFastReader };
            cached.Open(path);
            var cachedRows = cached.GetRowsOfSheet("Sheet1").ToList();
            Assert.Equal(2L, cachedRows[0][1]);
            Assert.Equal(4L, cachedRows[1][1]);
            Assert.Equal(6L, cachedRows[2][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    private static void CreateSharedFormulaPackage(string path)
    {
        const string mainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        string sheetXml = $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{mainNs}" xmlns:r="{relNs}"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>6</v></c></row></sheetData></worksheet>""";

        using var file = File.Create(path);
        using var zip = new ZipArchive(file, ZipArchiveMode.Create);
        WriteEntry(zip, "[Content_Types].xml", $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>""");
        WriteEntry(zip, "_rels/.rels", """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>""");
        WriteEntry(zip, "xl/workbook.xml", $"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{mainNs}" xmlns:r="{relNs}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>""");
        WriteEntry(zip, "xl/_rels/workbook.xml.rels", """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>""");
        WriteEntry(zip, "xl/worksheets/sheet1.xml", sheetXml);
    }

    private static void WriteEntry(ZipArchive zip, string name, string content)
    {
        ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Fastest);
        using Stream stream = entry.Open();
        byte[] bytes = Encoding.UTF8.GetBytes(content);
        stream.Write(bytes, 0, bytes.Length);
    }
}
