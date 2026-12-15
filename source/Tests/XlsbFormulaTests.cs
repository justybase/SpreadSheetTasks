using SpreadSheetTasks;
using System.IO.Compression;
using System.Text;

namespace Tests;

/// <summary>
/// XLSB (BIFF12) formula writing: token streams are compared byte-for-byte
/// with xlspy's compiler output, and workbook name/external records are
/// checked against the layouts xlspy emits.
/// </summary>
[Collection("Sequential")]
public class XlsbFormulaTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-xlsb-formula-" + Guid.NewGuid().ToString("N"));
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

    private static string ReadWide(byte[] data, int offset, out int nextOffset)
    {
        uint length = BitConverter.ToUInt32(data, offset);
        if (length == 0xFFFFFFFF)
        {
            nextOffset = offset + 4;
            return null!;
        }
        string value = Encoding.Unicode.GetString(data, offset + 4, (int)length * 2);
        nextOffset = offset + 4 + (int)length * 2;
        return value;
    }

    private static string Hex(ReadOnlySpan<byte> bytes) => Convert.ToHexString(bytes).ToLowerInvariant();

    private static (string Tokens, byte[] Extra) SplitParsed(byte[] parsed)
    {
        uint tokenLength = BitConverter.ToUInt32(parsed, 0);
        return (Hex(parsed.AsSpan(4, (int)tokenLength)),
            parsed.AsSpan(8 + (int)tokenLength).ToArray());
    }

    private static (string Tokens, byte[] Extra) CompileCell(string formula, XlsbFormulaContext? context = null)
    {
        context ??= new XlsbFormulaContext(() => new[] { "Data" });
        byte[] parsed = XlsbFormulaCompiler.Compile(
            FormulaTextEncoder.Encode(formula), context, sheet: "Data");
        return SplitParsed(parsed);
    }

    private static XlsbFormulaContext TableContext()
        => new(() => new[] { "Data" },
            () => new[] { new XlsbTableInfo(1, "Tbl", new[] { "name", "qty" }, "Data") });

    [Theory]
    [InlineData("B1*3", "440000000001c01e030005")]
    [InlineData("SUM(B1:B2)", "25000000000100000001c001c042010400")]
    [InlineData("SUM(A:A)", "2500000000ffff0f000040004042010400")]
    [InlineData("SUM(1:3)", "2500000000020000000080ffbf42010400")]
    [InlineData("IF(A1>0,\"yes\",\"no\")", "440000000000c01e00000d19020d0017030079006500730019080e001702006e006f001908030042030100")]
    [InlineData("IFERROR(1/0,99)", "1e01001e000006198003001e63001908020041e001")]
    [InlineData("CHOOSE(2,\"a\",\"b\",\"c\")", "1e020019040300080011001a002300170100610019081500170100620019080c0017010063001908030042046400")]
    [InlineData("SUMIFS(C1:C3,A1:A3,\">0\",B1:B3,\"<10\")", "25000000000200000002c002c025000000000200000000c000c01702003e00300025000000000200000001c001c01703003c00310030004205e201")]
    [InlineData("COUNTIFS(A1:A3,\">0\",B1:B3,\"<10\")", "25000000000200000000c000c01702003e00300025000000000200000001c001c01703003c00310030004204e101")]
    [InlineData("AVERAGEIFS(C1:C3,A1:A3,\">0\")", "25000000000200000002c002c025000000000200000000c000c01702003e0030004203e401")]
    [InlineData("A1+$B2+C$3+$D$4", "440000000000c0440100000001800344020000000240034403000000030003")]
    [InlineData("-A1^2", "440000000000c0131e020007")]
    [InlineData("(A1+B1)*2", "440000000000c0440000000001c003151e020005")]
    [InlineData("A1&\"x\"", "440000000000c0170100780008")]
    [InlineData("SUM(A1,,B1)", "240000000000c016240000000001c042030400")]
    [InlineData("A1%", "440000000000c014")]
    [InlineData("TRUE", "1d01")]
    [InlineData("FALSE", "1d00")]
    [InlineData("1.25E3", "1ee204")]
    [InlineData("65535", "1effff")]
    [InlineData("65536", "1f000000000000f040")]
    [InlineData("\"x\"", "1701007800")]
    [InlineData("NOW()", "19010000414a00")]
    [InlineData("RAND()", "19010000413f00")]
    [InlineData("OFFSET(A1,1,1)", "19010000240000000000c01e01001e010042034e00")]
    [InlineData("SUM(OFFSET(A1,1,0))", "19010000240000000000c01e01001e000022034e0042010400")]
    [InlineData("SUM(A1:B2*2)", "45000000000100000000c001c01e02000542010400")]
    [InlineData("LAMBDA(x,x*2)(3)", "2301000000230200000043020000001e0200052203ff001e03004202ff00")]
    [InlineData("LET(x,1,x+1)", "230100000023020000001e010043020000001e0100034204ff00")]
    [InlineData("XLOOKUP(\"a\",A1:A2,B1:B2)", "2301000000170100610025000000000100000000c000c025000000000100000001c001c04204ff00")]
    [InlineData("BITAND(12,10)", "23010000001e0c001e0a004203ff00")]
    [InlineData("A1<>B1", "440000000000c0440000000001c00e")]
    [InlineData("2^3", "1e02001e030007")]
    [InlineData("#DIV/0!", "1c07")]
    [InlineData("#N/A", "1c2a")]
    public void Compiler_TokensMatchXlspy(string formula, string expectedTokens)
    {
        var (tokens, extra) = CompileCell(formula);
        Assert.Equal(expectedTokens, tokens);
        Assert.Empty(extra);
    }

    [Theory]
    [InlineData("Data!$B$1", "3a0000000000000100")]
    [InlineData("$A$1:$B$2", "25000000000100000000000100")]
    [InlineData("B2*2", "440100000001c01e020005")]
    [InlineData("'Data'!$A$1", "3a0000000000000000")]
    [InlineData("42", "1e2a00")]
    [InlineData("Data!$A$1:$B$3", "3b0000000000000200000000000100")]
    public void Compiler_NameFormulaTokensMatchXlspy(string formula, string expectedTokens)
    {
        var context = new XlsbFormulaContext(() => new[] { "Data" });
        byte[] parsed = XlsbFormulaCompiler.Compile(formula, context, sheet: null, nameFormula: true);
        var (tokens, extra) = SplitParsed(parsed);
        Assert.Equal(expectedTokens, tokens);
        Assert.Empty(extra);
    }

    [Theory]
    [InlineData("SUM(Tbl[Qty])", "181900000100010000000100010042010400")]
    [InlineData("SUM(Tbl)", "181900000000010000000000000042010400")]
    [InlineData("Tbl[@Qty]*2", "18190000410601000000010001001e020005")]
    [InlineData("SUM(Tbl[[#Totals],[Qty]])", "181900002100010000000100010042010400")]
    [InlineData("SUM(Tbl[[#Data],[name]:[Qty]])", "181900001200010000000000010042010400")]
    [InlineData("Tbl[#All]", "1819000004040100000000000000")]
    [InlineData("SUM(Tbl[qty])", "181900000100010000000100010042010400")]
    public void Compiler_StructuredReferenceTokensMatchXlspy(string formula, string expectedTokens)
    {
        var (tokens, _) = CompileCell(formula, TableContext());
        Assert.Equal(expectedTokens, tokens);
    }

    [Theory]
    [InlineData("1e999")]
    [InlineData("ABS(1,2)")]
    [InlineData("SUM(Tbl[Nope])")]
    [InlineData("SUM(Tbl[[#All],[#Data],[Qty]])")]
    public void Compiler_InvalidFormula_ThrowsArgumentException(string formula)
    {
        XlsbFormulaContext context = formula.Contains("Tbl") ? TableContext() : new(() => new[] { "Data" });
        Assert.Throws<ArgumentException>(() => CompileCell(formula, context));
    }

    [Theory]
    [InlineData("UnknownFunction(1)")]
    [InlineData("[other.xlsx]Data!A1")]
    [InlineData("{1,2}")]
    public void Compiler_UnsupportedSyntax_ThrowsUnsupportedFeature(string formula)
    {
        XlsbFormulaContext context = formula.Contains("Tbl") ? TableContext() : new(() => new[] { "Data" });
        Assert.Throws<UnsupportedFeatureException>(() => CompileCell(formula, context));
    }

    [Fact]
    public void Compiler_StringLiteralOver255Units_Throws()
    {
        string formula = "\"" + new string('x', 300) + "\"";
        Assert.Throws<ArgumentException>(() => CompileCell(formula));
    }

    [Fact]
    public void Compiler_TableReferenceInDefinedName_Throws()
    {
        var context = TableContext();
        Assert.Throws<UnsupportedFeatureException>(() =>
            XlsbFormulaCompiler.Compile("SUM(Tbl[Qty])", context, sheet: "Data", nameFormula: true));
    }

    [Fact]
    public void Compiler_UndefinedNamePayload_ThrowsUntilSet()
    {
        var context = new XlsbFormulaContext(() => new[] { "Data" });
        CompileCell("Nope*2", context);
        Assert.Throws<ArgumentException>(() => context.BuildNamePayloads());

        context.SetName(new DefinedName("Nope", "42"));
        var payloads = context.BuildNamePayloads();
        Assert.Single(payloads);
        Assert.Equal("1e2a00", Hex(payloads[0].AsSpan(9 + 4 + 8 + 4, 3)));
    }

    [Fact]
    public void Compiler_FutureAndLambdaNames_RegisteredInOrder()
    {
        var context = new XlsbFormulaContext(() => new[] { "Data" });
        CompileCell("LET(x,1,x+1)", context);
        CompileCell("LAMBDA(y,y)", context);
        Assert.Equal(["_xlfn.LET", "_xlpm.x", "_xlfn.LAMBDA", "_xlpm.y"],
            context.Names.Select(name => name.Name).ToArray());
    }

    // ---- sheet / workbook record helpers ---------------------------------

    private sealed record CellRecord(int Row, int Id, byte[] Payload);

    private static List<CellRecord> SheetCells(byte[] sheet)
    {
        var cells = new List<CellRecord>();
        int row = -1;
        foreach (var record in ReadRecords(sheet))
        {
            byte[] payload = sheet[record.Offset..(record.Offset + record.Length)];
            if (record.Id == 0)
            {
                row = BitConverter.ToInt32(payload, 0);
                continue;
            }
            if (record.Id is >= 1 and <= 11 or 0x1AA)
            {
                cells.Add(new CellRecord(row, record.Id, payload));
            }
        }
        return cells;
    }

    private static CellRecord FormulaAt(List<CellRecord> cells, int row, int column)
        => Assert.Single(cells, cell => cell.Row == row
            && cell.Id is >= 8 and <= 11
            && BitConverter.ToInt32(cell.Payload, 0) == column);

    private static int StyleOf(CellRecord cell) => BitConverter.ToInt32(cell.Payload, 4);

    private static double NumberCache(CellRecord cell) => BitConverter.ToDouble(cell.Payload, 8);

    private static (string Tokens, byte[] Extra) ParsedOf(CellRecord cell)
    {
        int offset = cell.Id switch
        {
            9 => 18,
            8 => 8 + 4 + (int)BitConverter.ToUInt32(cell.Payload, 8) * 2 + 2,
            _ => 11,
        };
        uint tokenLength = BitConverter.ToUInt32(cell.Payload, offset);
        string tokens = Hex(cell.Payload.AsSpan(offset + 4, (int)tokenLength));
        uint extraLength = BitConverter.ToUInt32(cell.Payload, offset + 4 + (int)tokenLength);
        byte[] extra = cell.Payload.AsSpan(offset + 8 + (int)tokenLength, (int)extraLength).ToArray();
        return (tokens, extra);
    }

    private sealed record NameRecord(uint Flags, uint Scope, string Name, string Tokens, byte[] Tail, string? Comment);

    private static List<NameRecord> WorkbookNames(byte[] workbook)
    {
        var result = new List<NameRecord>();
        foreach (var record in ReadRecords(workbook).Where(r => r.Id == 0x27))
        {
            byte[] payload = workbook[record.Offset..(record.Offset + record.Length)];
            uint flags = BitConverter.ToUInt32(payload, 0);
            uint scope = BitConverter.ToUInt32(payload, 5);
            string name = ReadWide(payload, 9, out int afterName);
            uint tokenLength = BitConverter.ToUInt32(payload, afterName);
            string tokens = Hex(payload.AsSpan(afterName + 4, (int)tokenLength));
            int afterTokens = afterName + 4 + (int)tokenLength;
            uint extraLength = BitConverter.ToUInt32(payload, afterTokens);
            byte[] tail = payload.AsSpan(afterTokens + 4 + (int)extraLength).ToArray();
            string? comment = tail.Length >= 4 && BitConverter.ToUInt32(tail, 0) != 0xFFFFFFFF
                ? ReadWide(tail, 0, out _)
                : null;
            result.Add(new NameRecord(flags, scope, name, tokens, tail, comment));
        }
        return result;
    }

    private static string SentinelFile(string dir, string name)
    {
        string path = Path.Combine(dir, name);
        File.WriteAllText(path, "SENTINEL");
        return path;
    }

    // ---- file-level tests -------------------------------------------------

    [Fact]
    public void XlsbWriter_SampleFormulasAndNamesMatchXlspy()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "sample.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["x", 2, new Formula("B1*3", value: 6)],
                    [new Formula("SUM(B1:B2)", value: 8), new Formula("XLOOKUP(\"a\",A1:A2,B1:B2)", value: 2), new Formula("LET(x,1,x+1)", value: 2)],
                    [new ArrayFormula("A3:B3", "A1:B2*2"), 9, new Formula("Rate*2", value: 4)],
                ], headers: false);
                // Defined after use, like xlspy's sample: the placeholder fills in.
                writer.SetDefinedName(new DefinedName("Rate", "Data!$B$1"));
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));

            var atC1 = FormulaAt(cells, 0, 2);
            Assert.Equal(9, atC1.Id);
            Assert.Equal(6d, NumberCache(atC1));
            Assert.Equal("440000000001c01e030005", ParsedOf(atC1).Tokens);

            var atA2 = FormulaAt(cells, 1, 0);
            Assert.Equal(8d, NumberCache(atA2));
            Assert.Equal("25000000000100000001c001c042010400", ParsedOf(atA2).Tokens);

            Assert.Equal("2301000000170100610025000000000100000000c000c025000000000100000001c001c04204ff00",
                ParsedOf(FormulaAt(cells, 1, 1)).Tokens);
            Assert.Equal("230200000023030000001e010043030000001e0100034204ff00",
                ParsedOf(FormulaAt(cells, 1, 2)).Tokens);

            var anchor = FormulaAt(cells, 2, 0);
            Assert.Equal(0d, NumberCache(anchor));
            var (anchorTokens, anchorExtra) = ParsedOf(anchor);
            Assert.Equal("0102000000", anchorTokens);
            Assert.Equal("00000000", Hex(anchorExtra));

            var group = Assert.Single(cells, cell => cell.Id == 0x1AA);
            Assert.Equal(new[] { 2, 2, 0, 1 }, group.Payload.Take(16).Chunk(4).Select(chunk => BitConverter.ToInt32(chunk.ToArray(), 0)).ToArray());
            Assert.Equal((byte)1, group.Payload[16]);
            uint groupTokenLength = BitConverter.ToUInt32(group.Payload, 17);
            Assert.Equal("45000000000100000000c001c01e020005",
                Hex(group.Payload.AsSpan(21, (int)groupTokenLength)));

            var follower = FormulaAt(cells, 2, 1);
            Assert.Equal(9d, NumberCache(follower));
            Assert.Equal("0102000000", ParsedOf(follower).Tokens);
            Assert.Equal("00000000", Hex(ParsedOf(follower).Extra));

            Assert.Equal("43040000001e020005", ParsedOf(FormulaAt(cells, 2, 2)).Tokens);

            byte[] workbook = ReadEntry(path, "xl/workbook.bin");
            var names = WorkbookNames(workbook);
            Assert.Equal(["_xlfn.XLOOKUP", "_xlfn.LET", "_xlpm.x", "Rate"], names.Select(n => n.Name).ToArray());
            Assert.Equal(0x2000Bu, names[0].Flags);
            Assert.Equal(0x2000Bu, names[1].Flags);
            Assert.Equal(0x20019u, names[2].Flags);
            Assert.Equal(20, names[0].Tail.Length);
            Assert.All(names[0].Tail, b => Assert.Equal((byte)0xFF, b));
            Assert.Equal("3a0000000000000100", names[3].Tokens);
            Assert.Equal(0xFFFFFFFFu, names[3].Scope);

            var externals = Assert.Single(ReadRecords(workbook), r => r.Id == 0x16A);
            Assert.Equal(1u, BitConverter.ToUInt32(workbook, externals.Offset));

            var calcProp = Assert.Single(ReadRecords(workbook), r => r.Id == 0x9D);
            Assert.Equal(0u, BitConverter.ToUInt32(workbook, calcProp.Offset));
            Assert.Equal(1u, BitConverter.ToUInt32(workbook, calcProp.Offset + 4));
            Assert.Equal((ushort)0x7B, BitConverter.ToUInt16(workbook, calcProp.Offset + 24));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_FormulaCachedValueKinds()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "caches.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    [new Formula("A1*2", value: "yes")],
                    [new Formula("TRUE", value: true)],
                    [new Formula("TODAY()", value: new DateTime(2020, 1, 1))],
                    [new Formula("A1*2")],
                ], headers: false);
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));

            var text = FormulaAt(cells, 0, 0);
            Assert.Equal(8, text.Id);
            Assert.Equal("yes", ReadWide(text.Payload, 8, out _));

            var boolean = FormulaAt(cells, 1, 0);
            Assert.Equal(10, boolean.Id);
            Assert.Equal((byte)1, boolean.Payload[8]);

            var date = FormulaAt(cells, 2, 0);
            Assert.Equal(9, date.Id);
            Assert.Equal(new DateTime(2020, 1, 1).ToOADate(), NumberCache(date));
            Assert.Equal(XlsbWriter.XfStyleDate, StyleOf(date));

            var missing = FormulaAt(cells, 3, 0);
            Assert.Equal(9, missing.Id);
            Assert.Equal(0d, NumberCache(missing));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_NonFiniteFormulaCache_ThrowsUnlessMappedToErrors()
    {
        string dir = NewTempDir();
        try
        {
            string path = SentinelFile(dir, "nan.xlsb");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Formula("1/0", value: double.NaN)] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(path));

            string mapped = Path.Combine(dir, "mapped.xlsb");
            using (var writer = new XlsbWriter(mapped) { NaNInfToErrors = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [new Formula("1/0", value: double.NaN)],
                    [new Formula("1/0", value: double.PositiveInfinity)],
                }, headers: false);
            }
            var cells = SheetCells(ReadEntry(mapped, "xl/worksheets/sheet1.bin"));
            var nanCell = FormulaAt(cells, 0, 0);
            Assert.Equal(11, nanCell.Id);
            Assert.Equal((byte)36, nanCell.Payload[8]);
            var infCell = FormulaAt(cells, 1, 0);
            Assert.Equal(11, infCell.Id);
            Assert.Equal((byte)7, infCell.Payload[8]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_ArrayFormulaPastData_WritesTrailingFollowers()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "array-past-data.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [null, new Formula("1", value: 1, arrayRef: "B1:C3")],
                }, headers: false);
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));
            var group = Assert.Single(cells, cell => cell.Id == 0x1AA);
            Assert.Equal(new[] { 0, 2, 1, 2 }, group.Payload.Take(16).Chunk(4).Select(chunk => BitConverter.ToInt32(chunk.ToArray(), 0)).ToArray());

            var anchor = FormulaAt(cells, 0, 1);
            Assert.Equal(1d, NumberCache(anchor));
            Assert.Equal("0100000000", ParsedOf(anchor).Tokens);
            Assert.Equal("01000000", Hex(ParsedOf(anchor).Extra));

            foreach (var (row, column) in new[] { (0, 2), (1, 1), (1, 2), (2, 1), (2, 2) })
            {
                var follower = FormulaAt(cells, row, column);
                Assert.Equal(0d, NumberCache(follower));
                Assert.Equal("0100000000", ParsedOf(follower).Tokens);
                Assert.Equal("01000000", Hex(ParsedOf(follower).Extra));
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_ArrayFormulaErrors()
    {
        string dir = NewTempDir();
        try
        {
            string away = SentinelFile(dir, "away.xlsb");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(away);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1, new ArrayFormula("A2:B2", "A1*2")] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(away));

            string overlap = SentinelFile(dir, "overlap.xlsb");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(overlap);
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    [new ArrayFormula("A1:B2", "A1*2"), 1],
                    [new ArrayFormula("A2:B2", "A1*2"), 2],
                ], headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(overlap));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_ArrayMemberDateCache()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "array-date.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [new Formula("C1:D1", arrayRef: "A1:B1"), new DateTime(2020, 1, 1)],
                }, headers: false);
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));
            Assert.Equal(43831d, NumberCache(FormulaAt(cells, 0, 1)));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_DefinedNames_SetBeforeUseScopedAndHidden()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "names.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.SetDefinedName(new DefinedName("Rate", "Data!$B$1", comment: "the rate", hidden: true));
                writer.SetDefinedName(new DefinedName("Local", "42", scope: "Data"));
                writer.WriteSheet(new object?[][]
                {
                    [new Formula("Rate*2", value: 4), new Formula("Local+1", value: 43)],
                }, headers: false);
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));
            Assert.Equal("43010000001e020005", ParsedOf(FormulaAt(cells, 0, 0)).Tokens);
            Assert.Equal("43020000001e010003", ParsedOf(FormulaAt(cells, 0, 1)).Tokens);

            var names = WorkbookNames(ReadEntry(path, "xl/workbook.bin"));
            Assert.Equal(["Rate", "Local"], names.Select(n => n.Name).ToArray());
            Assert.Equal(1u, names[0].Flags);
            Assert.Equal(0xFFFFFFFFu, names[0].Scope);
            Assert.Equal("3a0000000000000100", names[0].Tokens);
            Assert.Equal("the rate", names[0].Comment);
            Assert.Equal(0u, names[1].Flags);
            Assert.Equal(0u, names[1].Scope);
            Assert.Equal("1e2a00", names[1].Tokens);
            Assert.Equal(new byte[] { 0xFF, 0xFF, 0xFF, 0xFF }, names[1].Tail);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_SheetQualifiedNameDefinedAfterUse()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "qualified.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Formula("Data!Rate*2"), 3] }, headers: false);
                writer.SetDefinedName(new DefinedName("Rate", "Data!$B$1", "Data"));
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));
            Assert.Equal("43010000001e020005", ParsedOf(FormulaAt(cells, 0, 0)).Tokens);

            var names = WorkbookNames(ReadEntry(path, "xl/workbook.bin"));
            var rate = Assert.Single(names);
            Assert.Equal(0u, rate.Scope);
            Assert.Equal("3a0000000000000100", rate.Tokens);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_RemoveReferencedButUndefinedName_TombstonesSlot()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "tombstone.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Formula("Ghost+1", value: 2)] }, headers: false);
                writer.RemoveDefinedName("Ghost");
                Assert.Empty(writer.GetDefinedNames());
            }

            var names = WorkbookNames(ReadEntry(path, "xl/workbook.bin"));
            var tombstone = Assert.Single(names);
            Assert.Equal("_xlspy_deleted_0_1", tombstone.Name);
            Assert.Equal(1u, tombstone.Flags);
            Assert.Equal(0xFFFFFFFFu, tombstone.Scope);
            Assert.Equal("1c1d", tombstone.Tokens);
            Assert.Equal(new byte[] { 0xFF, 0xFF, 0xFF, 0xFF }, tombstone.Tail);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_UndefinedName_ThrowsAtSaveAndPreservesTarget()
    {
        string dir = NewTempDir();
        try
        {
            string path = SentinelFile(dir, "undefined.xlsb");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(path);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Formula("Nope*2")] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(path));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_DefinedNameScopeErrors_ThrowAtSave()
    {
        string dir = NewTempDir();
        try
        {
            string missing = SentinelFile(dir, "missing-scope.xlsb");
            Assert.Throws<KeyNotFoundException>(() =>
            {
                using var writer = new XlsbWriter(missing);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
                writer.SetDefinedName(new DefinedName("Bad", "1", scope: "Nope"));
            });
            Assert.Equal("SENTINEL", File.ReadAllText(missing));

            string mismatched = SentinelFile(dir, "mismatched.xlsb");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(mismatched);
                writer.AddSheet("Data");
                writer.AddSheet("Calc");
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
                writer.SetDefinedName(new DefinedName("Bad", "1", scope: "Data", localSheetId: 1));
            });
            Assert.Equal("SENTINEL", File.ReadAllText(mismatched));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_SetDefinedNameReplacesCaseInsensitive()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "replace.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.SetDefinedName(new DefinedName("Rate", "1"));
                writer.SetDefinedName(new DefinedName("rate", "2"));
                Assert.Single(writer.GetDefinedNames());
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
            }

            var names = WorkbookNames(ReadEntry(path, "xl/workbook.bin"));
            var rate = Assert.Single(names);
            Assert.Equal("rate", rate.Name);
            Assert.Equal("1e0200", rate.Tokens);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_CrossSheetReferenceToFutureSheet()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "future-sheet.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Formula("Calc!A1*2", value: 4)] }, headers: false);
                writer.AddSheet("Calc");
                writer.WriteSheet(new object?[][] { [3] }, headers: false);
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));
            Assert.Equal("5a00000000000000c01e020005", ParsedOf(FormulaAt(cells, 0, 0)).Tokens);

            byte[] workbook = ReadEntry(path, "xl/workbook.bin");
            var externals = Assert.Single(ReadRecords(workbook), r => r.Id == 0x16A);
            Assert.Equal(1u, BitConverter.ToUInt32(workbook, externals.Offset));
            Assert.Equal(0u, BitConverter.ToUInt32(workbook, externals.Offset + 4));
            Assert.Equal(1, BitConverter.ToInt32(workbook, externals.Offset + 8));
            Assert.Equal(1, BitConverter.ToInt32(workbook, externals.Offset + 12));

            string unknown = SentinelFile(dir, "unknown-sheet.xlsb");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(unknown);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Formula("Nope!A1")] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(unknown));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_StructuredReferences()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "structured.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", new Formula("Tbl[@Qty]*2", value: 4)],
                    ["b", 3],
                    [new Formula("SUM(Tbl[Qty])", value: 5), null],
                ], new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                }, headers: false);
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));
            Assert.Equal("18190000410601000000010001001e020005", ParsedOf(FormulaAt(cells, 1, 1)).Tokens);
            Assert.Equal("181900000100010000000100010042010400", ParsedOf(FormulaAt(cells, 3, 0)).Tokens);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_StructuredReferenceErrors()
    {
        string dir = NewTempDir();
        try
        {
            // The table lives on a sheet written later: not referable yet.
            string future = SentinelFile(dir, "future-table.xlsb");
            Assert.Throws<UnsupportedFeatureException>(() =>
            {
                using var writer = new XlsbWriter(future);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new Formula("SUM(Tbl[Qty])")] }, headers: false);
                writer.AddSheet("Calc");
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", 2],
                ], new SheetOptions { Tables = [new ExcelTable("Tbl", "A1:B2")] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(future));

            // Unknown column of an existing table.
            string column = SentinelFile(dir, "bad-column.xlsb");
            Assert.Throws<ArgumentException>(() =>
            {
                using var writer = new XlsbWriter(column);
                writer.AddSheet("Data");
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    [new Formula("SUM(Tbl[Nope])"), 2],
                ], new SheetOptions { Tables = [new ExcelTable("Tbl", "A1:B2")] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(column));

            // A defined name cannot hold a structured reference.
            string named = SentinelFile(dir, "named-table.xlsb");
            Assert.Throws<UnsupportedFeatureException>(() =>
            {
                using var writer = new XlsbWriter(named);
                writer.AddSheet("Data");
                writer.SetDefinedName(new DefinedName("X", "Tbl[Qty]"));
                writer.WriteSheet(
                [
                    ["name", "qty"],
                    ["a", 2],
                ], new SheetOptions { Tables = [new ExcelTable("Tbl", "A1:B2")] }, headers: false);
            });
            Assert.Equal("SENTINEL", File.ReadAllText(named));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_FilterAndPrintNamesShareFormulaXti()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "builtin-names.xlsb");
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
                writer.AddSheet("Calc");
                writer.WriteSheet(new object?[][] { [new Formula("SUM(Data!A1:A2)", value: 3)] }, headers: false);
            }

            byte[] workbook = ReadEntry(path, "xl/workbook.bin");
            var names = WorkbookNames(workbook);
            Assert.Equal(["_FilterDatabase", "Print_Area"], names.Select(n => n.Name).ToArray());
            Assert.Equal(0x21u, names[0].Flags);
            Assert.Equal(0x20u, names[1].Flags);
            Assert.Equal("3b0000000000000200000000000100", names[0].Tokens);
            Assert.Equal("3b0000000000000200000000000100", names[1].Tokens);

            var externals = Assert.Single(ReadRecords(workbook), r => r.Id == 0x16A);
            Assert.Equal(1u, BitConverter.ToUInt32(workbook, externals.Offset));
            Assert.Equal(0, BitConverter.ToInt32(workbook, externals.Offset + 8));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_SortAndFutureFunctionNames()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "future.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [new Formula("SORT(A1:A3)"), new Formula("XLOOKUP(1,A1:A3,B1:B3)")],
                }, headers: false);
            }

            var names = WorkbookNames(ReadEntry(path, "xl/workbook.bin"));
            Assert.Equal(["_xlfn._xlws.SORT", "_xlfn.XLOOKUP"], names.Select(n => n.Name).ToArray());
            Assert.All(names, name => Assert.Equal(0x2000Bu, name.Flags));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_FormattedFormula_KeepsFormatStyle()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formatted.xlsb");
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [new FormattedCell(new Formula("A1*2", value: 4), F.THOUSANDS_SEP)],
                }, headers: false);
            }

            var cells = SheetCells(ReadEntry(path, "xl/worksheets/sheet1.bin"));
            var cell = FormulaAt(cells, 0, 0);
            Assert.Equal(4d, NumberCache(cell));
            Assert.True(StyleOf(cell) != 0);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsbWriter_Stream_OutputReadsBack()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "stream.xlsb");
            using (var stream = new MemoryStream())
            {
                using (var writer = new XlsbWriter(stream))
                {
                    writer.AddSheet("Data");
                    writer.WriteSheet(new object?[][] { [2, new Formula("A1*2", value: 4)] }, headers: false);
                }
                File.WriteAllBytes(path, stream.ToArray());
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(4L, rows[0][1]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
