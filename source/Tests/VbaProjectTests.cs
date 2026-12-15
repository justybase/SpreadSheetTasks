using SpreadSheetTasks;
using System.IO.Compression;
using System.Text;

namespace Tests;

[Collection("Sequential")]
public class VbaProjectTests
{
    private static readonly byte[] FakeVba = Encoding.UTF8.GetBytes("FAKE-VBA-PROJECT-BYTES").Concat(new byte[] { 0, 1, 2, 3 }).ToArray();

    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-vba-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static byte[] ReadPart(string path, string partName)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(partName)!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    private static string ReadPartText(string path, string partName)
        => Encoding.UTF8.GetString(ReadPart(path, partName));

    [Fact]
    public void XlsxWriter_AddVbaProject_EmbedsMacroEnabledPackage()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "macro.xlsm");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [10, 20] }, headers: false);
                writer.AddVbaProject(FakeVba);
                writer.SetVbaName("MyProject");
            }

            Assert.Equal(FakeVba, ReadPart(path, "xl/vbaProject.bin"));

            string types = ReadPartText(path, "[Content_Types].xml");
            Assert.Contains("<Default Extension=\"bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/>", types);
            Assert.Contains(
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.ms-excel.sheet.macroEnabled.main+xml\"/>",
                types);
            Assert.DoesNotContain("spreadsheetml.sheet.main+xml", types);

            string workbookXml = ReadPartText(path, "xl/workbook.xml");
            // uuid5(NAMESPACE_URL, "xlspy:vba:MyProject"), as xlspy writes it.
            Assert.Contains("codeName=\"{0C0C94EC-866C-5004-A0A5-56777660FEC1}\"", workbookXml);
            Assert.Contains("<workbookPr codeName=\"MyProject\" defaultThemeVersion=\"124226\"/>", workbookXml);

            string rels = ReadPartText(path, "xl/_rels/workbook.xml.rels");
            Assert.Contains("relationships/vbaProject\" Target=\"vbaProject.bin\"", rels);

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            Assert.Equal(10L, reader.GetRowsOfSheet("Data").First()[0]);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_AddVbaProjectWithoutName_UsesThisWorkbookCodeName()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "macro.xlsm");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1] }, headers: false);
                writer.AddVbaProject(new MemoryStream(FakeVba));
            }

            string workbookXml = ReadPartText(path, "xl/workbook.xml");
            // uuid5(NAMESPACE_URL, "xlspy:vba:ThisWorkbook").
            Assert.Contains("codeName=\"{0B6BEA46-F003-5826-9F2F-0C889590605E}\"", workbookXml);
            Assert.Contains("<workbookPr defaultThemeVersion=\"124226\"/>", workbookXml);
            Assert.Equal(FakeVba, ReadPart(path, "xl/vbaProject.bin"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_AddVbaProject_MemoryAndReplace()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "macro.xlsm");
            byte[] replacement = Encoding.UTF8.GetBytes("SECOND-PROJECT");
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1] }, headers: false);
                writer.AddVbaProject(FakeVba.AsMemory());
                writer.AddVbaProject(replacement);
            }
            Assert.Equal(replacement, ReadPart(path, "xl/vbaProject.bin"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_AddVbaProject_ValidatesInputs()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "macro.xlsm");
            using var writer = new XlsxWriter(path);
            writer.AddSheet("Data");

            Assert.Throws<ArgumentException>(() => writer.AddVbaProject(Array.Empty<byte>()));
            Assert.Throws<ArgumentNullException>(() => writer.AddVbaProject((byte[])null!));
            Assert.Throws<ArgumentNullException>(() => writer.AddVbaProject((Stream)null!));
            Assert.Throws<ArgumentException>(() => writer.AddVbaProject(new MemoryStream()));
            Assert.Throws<FileNotFoundException>(() => writer.AddVbaProject(Path.Combine(dir, "missing.bin")));

            Assert.Throws<ArgumentNullException>(() => writer.SetVbaName(null!));
            var empty = Assert.Throws<ArgumentException>(() => writer.SetVbaName(string.Empty));
            Assert.Contains("must not be empty", empty.Message);
            var control = Assert.Throws<ArgumentException>(() => writer.SetVbaName("bad\tname"));
            Assert.Contains("control characters", control.Message);
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void XlsxWriter_AddVbaProject_AfterDispose_Throws()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "macro.xlsm");
            var writer = new XlsxWriter(path);
            writer.AddSheet("Data");
            writer.WriteSheet(new object?[][] { [1] }, headers: false);
            writer.Dispose();

            Assert.Throws<ObjectDisposedException>(() => writer.AddVbaProject(FakeVba));
            Assert.Throws<ObjectDisposedException>(() => writer.SetVbaName("Late"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
