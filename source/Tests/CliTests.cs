using SpreadSheetTasks;
using SpreadSheetTasks.Cli;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class CliTests
{
    private static (int Code, string Out, string Error) Run(params string[] args)
    {
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();
        int code = Program.Run(args, stdout, stderr);
        return (code, stdout.ToString(), stderr.ToString());
    }

    private static string CreateWorkbook(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        using (var writer = ExcelWriter.CreateWriter(path))
        {
            writer.AddSheet("Data");
            writer.WriteSheet(new object?[][]
            {
                ["Month", "Sales"],
                ["Jan", 12],
                ["Feb", 15],
            }, headers: false);
            writer.AddSheet("Lists");
            writer.WriteSheet(new object?[][] { [1], [2] }, headers: false);
        }
        return path;
    }

    [Fact]
    public void SheetsAndInspect_YieldNamesAndCounts()
    {
        string path = CreateWorkbook(".xlsx");
        try
        {
            var (code, output, _) = Run("sheets", path);
            Assert.Equal(0, code);
            Assert.Equal("Data\nLists\n", output.Replace("\r\n", "\n", StringComparison.Ordinal));

            var (inspectCode, inspectOutput, _) = Run("inspect", path);
            Assert.Equal(0, inspectCode);
            Assert.Contains("Sheets: 2", inspectOutput);
            Assert.Contains("Data (3x2)", inspectOutput);

            var (jsonCode, jsonOutput, _) = Run("inspect", path, "--json");
            Assert.Equal(0, jsonCode);
            Assert.Contains("\"max_row\": 3", jsonOutput);
            Assert.Contains("\"name\": \"Lists\"", jsonOutput);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Extract_WritesCsvAndJson()
    {
        string path = CreateWorkbook(".xlsb");
        try
        {
            var (code, output, _) = Run("extract", path, "--sheet", "Data");
            Assert.Equal(0, code);
            Assert.Contains("Month,Sales", output);
            Assert.Contains("Jan,12", output);

            var (jsonCode, jsonOutput, _) = Run("extract", path, "--sheet", "Data", "--format", "json");
            Assert.Equal(0, jsonCode);
            Assert.Contains("\"Month\":\"Jan\"", jsonOutput);
            Assert.Contains("\"Sales\":15", jsonOutput);

            var (limitCode, limitOutput, _) = Run("extract", path, "--sheet", "Data", "--limit", "1");
            Assert.Equal(0, limitCode);
            Assert.DoesNotContain("Feb", limitOutput);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Diff_ReportsDifferencesWithExitOne()
    {
        string left = CreateWorkbook(".xlsx");
        string right = CreateWorkbook(".xlsx");
        try
        {
            var (sameCode, sameOutput, _) = Run("diff", left, left);
            Assert.Equal(0, sameCode);
            Assert.Contains("0 difference(s)", sameOutput);

            using (var updater = new XlsxUpdater(right))
            {
                updater.UpdateCells("Data", new Dictionary<string, object?> { ["B2"] = 99 });
                updater.Save();
            }

            var (code, output, _) = Run("diff", left, right);
            Assert.Equal(1, code);
            Assert.Contains("Data!B2: 12 != 99", output);
        }
        finally
        {
            File.Delete(left);
            File.Delete(right);
        }
    }

    [Fact]
    public void Replace_FromCsvWithCoercion()
    {
        string path = CreateWorkbook(".xlsx");
        string input = SylvanInteropTestHelpers.CreateTempExcelPath(".csv");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            File.WriteAllText(input, "Name,Score,Flag\nAlpha,42,true\nBeta,3.5,false\n");
            var (code, _, error) = Run("replace", path, "--sheet", "Data", "--from", input,
                "--coerce", "-o", output);
            Assert.Equal(0, code);
            Assert.Contains("3 rows", error);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(3, rows.Count);
            Assert.Equal("Alpha", rows[1][0]);
            Assert.Equal(42L, rows[1][1]);
            Assert.Equal(true, rows[1][2]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(input);
            File.Delete(output);
        }
    }

    [Fact]
    public void Convert_ValuesOnly_RoundTrips()
    {
        string source = CreateWorkbook(".xlsx");
        string destination = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            var (code, output, _) = Run("convert", source, destination, "--values-only");
            Assert.Equal(0, code);
            Assert.Contains("(values only)", output);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(destination);
            Assert.Equal(["Data", "Lists"], reader.GetSheetNames());
            Assert.Equal("Feb", reader.GetRowsOfSheet("Data").ElementAt(2)[0]);

            var (fullCode, fullOutput, _) = Run("convert", source, destination + ".again.xlsx");
            Assert.Equal(0, fullCode);
            Assert.Contains("Converted", fullOutput);
            Assert.DoesNotContain("(values only)", fullOutput);
        }
        finally
        {
            File.Delete(source);
            File.Delete(destination);
        }
    }

    [Fact]
    public void Convert_FullFidelitySameFormat_PreservesTablePart()
    {
        string source = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string destination = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(source))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "Sales"],
                    ["North", 120],
                }, new SheetOptions
                {
                    Tables = [new ExcelTable("SalesTable", "A1:B2")],
                }, headers: false);
            }

            var (code, output, _) = Run("convert", source, destination);
            Assert.Equal(0, code);
            Assert.Contains("Converted", output);

            using var archive = ZipFile.OpenRead(destination);
            Assert.Contains(archive.Entries, entry => entry.FullName == "xl/tables/table1.xml");

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(destination);
            Assert.Equal("North", reader.GetRowsOfSheet("Data").ElementAt(1)[0]);
        }
        finally
        {
            File.Delete(source);
            File.Delete(destination);
        }
    }
}
