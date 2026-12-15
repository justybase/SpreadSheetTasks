using SpreadSheetTasks;
using System.Data;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class CoercionTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-coerce-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static string ReadEntryText(string path, string entryName)
    {
        using var archive = ZipFile.OpenRead(path);
        var entry = archive.GetEntry(entryName) ?? throw new InvalidOperationException(entryName + " missing");
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static List<object[]> ReadAll(string path, bool formulas = false)
    {
        using var reader = new XlsxOrXlsbReadOrEdit { ReturnFormulas = formulas };
        reader.Open(path);
        return reader.GetRowsOfSheet("Data").ToList();
    }

    [Fact]
    public void Defaults_StringStaysText()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "plain.xlsx");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["42", "=SUM(A1)", "https://example.com"] }, headers: false);
            }

            var rows = ReadAll(path);
            Assert.Equal("42", rows[0][0]);
            Assert.Equal("=SUM(A1)", rows[0][1]);
            Assert.Equal("https://example.com", rows[0][2]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void StringsToNumbers_PlainDecimalsBecomeNumbersOthersStayText()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "numbers.xlsx");
            using (var writer = new XlsxWriter(path) { StringsToNumbers = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["42", "-1.5e3", "nan", "0x10", "1_000", " 42", "12a"] }, headers: false);
            }

            var rows = ReadAll(path);
            Assert.Equal(42L, rows[0][0]);
            Assert.Equal(-1500L, rows[0][1]);
            Assert.Equal("nan", rows[0][2]);
            Assert.Equal("0x10", rows[0][3]);
            Assert.Equal("1_000", rows[0][4]);
            Assert.Equal(" 42", rows[0][5]);
            Assert.Equal("12a", rows[0][6]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void StringsToFormulas_BecomesFormula()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formulas.xlsx");
            using (var writer = new XlsxWriter(path) { StringsToFormulas = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [2, "=A1*2"] }, headers: false);
            }

            Assert.Contains("<f>A1*2</f>", ReadEntryText(path, "xl/worksheets/sheet1.xml"));
            var rows = ReadAll(path, formulas: true);
            Assert.Equal("=A1*2", rows[0][1]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void StringsToUrls_BecomesHyperlink()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "urls.xlsx");
            using (var writer = new XlsxWriter(path) { StringsToUrls = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["https://example.com/x", "not a url"] }, headers: false);
            }

            string xml = ReadEntryText(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<hyperlink ref=\"A1\" r:id=\"rId1\"/>", xml);
            Assert.DoesNotContain("<hyperlink ref=\"B1\"", xml);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void FormattedCell_StringNumberCoercion_KeepsFormatPath()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "formatted.xlsx");
            using (var writer = new XlsxWriter(path) { StringsToNumbers = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [new FormattedCell("42", F.THOUSANDS_SEP)] }, headers: false);
            }

            var rows = ReadAll(path);
            Assert.Equal(42L, rows[0][0]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void NonFinite_DefaultThrows(string extension)
    {
        using var stream = new MemoryStream();
        using var writer = extension == ".xlsx" ? (ExcelWriter)new XlsxWriter(stream) : new XlsbWriter(stream);
        writer.AddSheet("Data");
        Assert.Throws<ArgumentException>(() =>
            writer.WriteSheet(new object?[][] { [double.NaN] }, headers: false));
    }

    [Fact]
    public void NaNInfToErrors_XlsxWritesErrorCells()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "errors.xlsx");
            using (var writer = new XlsxWriter(path) { NaNInfToErrors = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [double.NaN, double.PositiveInfinity, double.NegativeInfinity] }, headers: false);
            }

            string xml = ReadEntryText(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("t=\"e\"><v>#NUM!</v>", xml);
            Assert.Equal(2, xml.Split("#DIV/0!").Length - 1);

            var rows = ReadAll(path);
            Assert.Equal("error in cell", rows[0][0]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void NaNInfToErrors_TypedDoubleColumn_XlsxWritesErrorCells()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "typed.xlsx");
            var dt = new DataTable();
            dt.Columns.Add("V", typeof(double));
            dt.Rows.Add(double.NaN);
            dt.Rows.Add(double.PositiveInfinity);
            using (var writer = new XlsxWriter(path) { NaNInfToErrors = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(dt.CreateDataReader(), headers: false);
            }

            string xml = ReadEntryText(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("#NUM!", xml);
            Assert.Contains("#DIV/0!", xml);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void NaNInfToErrors_XlsbWritesReadableFile()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "errors.xlsb");
            using (var writer = new XlsbWriter(path) { NaNInfToErrors = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [double.NaN, 1.5] }, headers: false);
            }

            var rows = ReadAll(path);
            Assert.Equal(DBNull.Value, rows[0][0]);
            Assert.Equal(1.5d, rows[0][1]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void OverlongCellText_ThrowsWhenEnforced(string extension)
    {
        string longText = new string('a', 32_768);
        using var stream = new MemoryStream();
        using var writer = extension == ".xlsx" ? (ExcelWriter)new XlsxWriter(stream) : new XlsbWriter(stream);
        writer.EnforceMaxCellTextLength = true;
        writer.AddSheet("Data");
        Assert.Throws<ArgumentException>(() =>
            writer.WriteSheet(new object?[][] { [longText] }, headers: false));
    }

    [Fact]
    public void MaxCellText_WritesAndReadsBack()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "max.xlsx");
            string maxText = new string('b', 32_767);
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [maxText] }, headers: false);
            }

            Assert.Equal(maxText, ReadAll(path)[0][0]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void XlsbStringsToFormulas_WritesFormula()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "strings-formulas.xlsb");
            using (var writer = new XlsbWriter(path) { StringsToFormulas = true })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [2, "=A1*2"] }, headers: false);
            }

            // A formula string becomes a BrtFmlaNumber with a zero cache,
            // because the string carries no cached value.
            var rows = ReadAll(path);
            Assert.Equal(2L, rows[0][0]);
            Assert.Equal(0L, rows[0][1]);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }
}
