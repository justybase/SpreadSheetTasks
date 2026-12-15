using SpreadSheetTasks;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class DocumentPropertiesTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-docprops-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static string? ReadEntry(string path, string entryName)
    {
        using var archive = ZipFile.OpenRead(path);
        var entry = archive.GetEntry(entryName);
        if (entry is null) return null;
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static DocumentProperties FullProperties() => new()
    {
        Title = "Sales & <Q3>",
        Subject = "Sales",
        Author = "Finance team",
        Manager = "CFO",
        Company = "ACME",
        Category = "Reports",
        Keywords = "sales, q3",
        Comments = "Generated nightly",
        Status = "Final",
        Created = new DateTime(2024, 10, 1, 12, 0, 0, DateTimeKind.Utc),
        Custom = new Dictionary<string, object?>
        {
            ["Project"] = "Alpha",
            ["Revision"] = 3,
            ["Approved"] = true,
            ["Rate"] = 1.5,
            ["Reviewed"] = new DateTime(2024, 10, 2, 8, 30, 0, DateTimeKind.Utc),
        },
    };

    private static void AssertFullProperties(string path)
    {
        string core = ReadEntry(path, "docProps/core.xml")!;
        Assert.Contains("<dc:title>Sales &amp; &lt;Q3&gt;</dc:title>", core);
        Assert.Contains("<dc:subject>Sales</dc:subject>", core);
        Assert.Contains("<dc:creator>Finance team</dc:creator>", core);
        Assert.Contains("<cp:keywords>sales, q3</cp:keywords>", core);
        Assert.Contains("<dc:description>Generated nightly</dc:description>", core);
        Assert.Contains("<cp:category>Reports</cp:category>", core);
        Assert.Contains("<cp:contentStatus>Final</cp:contentStatus>", core);
        Assert.Contains("<dcterms:created xsi:type=\"dcterms:W3CDTF\">2024-10-01T12:00:00Z</dcterms:created>", core);
        Assert.Contains("<dcterms:modified xsi:type=\"dcterms:W3CDTF\">2024-10-01T12:00:00Z</dcterms:modified>", core);

        string app = ReadEntry(path, "docProps/app.xml")!;
        Assert.Contains("<Manager>CFO</Manager>", app);
        Assert.Contains("<Company>ACME</Company>", app);

        string custom = ReadEntry(path, "docProps/custom.xml")!;
        Assert.Contains("name=\"Project\"", custom);
        Assert.Contains("<vt:lpwstr>Alpha</vt:lpwstr>", custom);
        Assert.Contains("<vt:i4>3</vt:i4>", custom);
        Assert.Contains("<vt:bool>true</vt:bool>", custom);
        Assert.Contains("<vt:r8>1.5</vt:r8>", custom);
        Assert.Contains("<vt:filetime>2024-10-02T08:30:00Z</vt:filetime>", custom);

        string rels = ReadEntry(path, "_rels/.rels")!;
        Assert.Contains("Target=\"docProps/custom.xml\"", rels);
        string contentTypes = ReadEntry(path, "[Content_Types].xml")!;
        Assert.Contains("PartName=\"/docProps/custom.xml\"", contentTypes);
    }

    [Fact]
    public void XlsxWriter_WritesFullDocumentProperties()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "props.xlsx");
            using (var writer = new XlsxWriter(path) { DocumentProperties = FullProperties() })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1] }, headers: false);
            }

            AssertFullProperties(path);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void XlsbWriter_WritesFullDocumentProperties()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "props.xlsb");
            using (var writer = new XlsbWriter(path) { DocumentProperties = FullProperties() })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1] }, headers: false);
            }

            AssertFullProperties(path);
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void LegacyProgramName_StillWritesMinimalPartsWithoutCustom()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "legacy.xlsx");
            using (var writer = new XlsxWriter(path) { DocPropertyProgramName = "MyApp" })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1] }, headers: false);
            }

            string core = ReadEntry(path, "docProps/core.xml")!;
            Assert.Contains("<dc:creator>MyApp</dc:creator>", core);
            Assert.Null(ReadEntry(path, "docProps/custom.xml"));
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Fact]
    public void DocumentPropertiesApplication_WinsOverLegacyProgramName()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "both.xlsx");
            using (var writer = new XlsxWriter(path)
            {
                DocPropertyProgramName = "LegacyApp",
                DocumentProperties = new DocumentProperties { Application = "NewApp", Title = "T" },
            })
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1] }, headers: false);
            }

            Assert.Contains("<Application>NewApp</Application>", ReadEntry(path, "docProps/app.xml"));
            Assert.Contains("<dc:creator>NewApp</dc:creator>", ReadEntry(path, "docProps/core.xml"));
            Assert.DoesNotContain("<dc:creator>LegacyApp</dc:creator>", ReadEntry(path, "docProps/core.xml"));
        }
        finally { Directory.Delete(dir, recursive: true); }
    }

    [Theory]
    [InlineData("bad[name]", "x")]
    [InlineData(" name", "x")]
    [InlineData("name", null)]
    public void InvalidCustomProperty_ThrowsAtAssignment(string name, object? value)
    {
        using var stream = new MemoryStream();
        Assert.Throws<ArgumentException>(() =>
        {
            using var writer = new XlsxWriter(stream)
            {
                DocumentProperties = new DocumentProperties
                {
                    Custom = new Dictionary<string, object?> { [name] = value },
                },
            };
        });
    }

    [Fact]
    public void UnsupportedCustomPropertyType_ThrowsAtAssignment()
    {
        using var stream = new MemoryStream();
        Assert.Throws<ArgumentException>(() =>
        {
            using var writer = new XlsxWriter(stream)
            {
                DocumentProperties = new DocumentProperties
                {
                    Custom = new Dictionary<string, object?> { ["Obj"] = new object() },
                },
            };
        });
    }
}
