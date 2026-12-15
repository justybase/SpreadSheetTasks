using SpreadSheetTasks;
using System.IO.Compression;
using System.Text;

namespace Tests;

[Collection("Sequential")]
public class StrictReadTests
{
    private static string MakeStrict(string sourcePath)
    {
        string strictPath = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        using (var input = ZipFile.OpenRead(sourcePath))
        using (var output = ZipFile.Open(strictPath, ZipArchiveMode.Create))
        {
            foreach (ZipArchiveEntry entry in input.Entries)
            {
                using var entryStream = entry.Open();
                using var memory = new MemoryStream();
                entryStream.CopyTo(memory);
                byte[] data = memory.ToArray();
                if (entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                    || entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)
                    || entry.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase))
                {
                    string text = Encoding.UTF8.GetString(data);
                    text = text
                        .Replace("http://schemas.openxmlformats.org/spreadsheetml/2006/main",
                            "http://purl.oclc.org/ooxml/spreadsheetml/main", StringComparison.Ordinal)
                        .Replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                            "http://purl.oclc.org/ooxml/officeDocument/relationships", StringComparison.Ordinal)
                        .Replace("http://schemas.openxmlformats.org/drawingml/2006/main",
                            "http://purl.oclc.org/ooxml/drawingml/main", StringComparison.Ordinal)
                        .Replace("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
                            "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing", StringComparison.Ordinal);
                    data = Encoding.UTF8.GetBytes(text);
                }
                using var entryOutStream = output.CreateEntry(entry.FullName, CompressionLevel.Optimal).Open();
                entryOutStream.Write(data, 0, data.Length);
            }
        }
        return strictPath;
    }

    [Fact]
    public void Reader_ReadsStrictOpenXml()
    {
        string sourcePath = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string? strictPath = null;
        try
        {
            using (var writer = new XlsxWriter(sourcePath))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "When", "Sales"],
                    ["North", new DateTime(2024, 1, 2), 1300],
                    ["South", new DateTime(2024, 2, 3), 1600],
                }, headers: false);
            }
            strictPath = MakeStrict(sourcePath);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(strictPath);
            Assert.Equal(["Data"], reader.GetSheetNames());
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(3, rows.Count);
            Assert.Equal("Region", rows[0][0]);
            Assert.Equal(new DateTime(2024, 1, 2), rows[1][1]);
            Assert.Equal(1600L, rows[2][2]);
        }
        finally
        {
            File.Delete(sourcePath);
            if (strictPath is not null)
                File.Delete(strictPath);
        }
    }
}
