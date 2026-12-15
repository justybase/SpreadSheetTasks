using SpreadSheetTasks;
using System.IO.Compression;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class NamedStyleTests
{
    private static NamedStyle Title() => new("Title",
        new Font(bold: true, color: new Color(rgb: "FFFFFF")),
        new PatternFill("solid", new Color(rgb: "008000")),
        null, null, null, null);

    private static string ReadEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static List<(int Id, byte[] Payload)> ReadBiffRecords(byte[] data)
    {
        var result = new List<(int, byte[])>();
        int i = 0;
        while (i < data.Length)
        {
            int id = ReadVarint(data, ref i);
            int length = ReadVarint(data, ref i);
            result.Add((id, data[i..(i + length)]));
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
                return value;
            shift += 7;
        }
    }

    [Fact]
    public void XlsxWriter_AddNamedStyle_WritesCellStyleDefinitions()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            NamedStyle title = Title();
            using (var writer = new XlsxWriter(path))
            {
                writer.AddNamedStyle(title);
                writer.AddNamedStyle(title); // replace, not duplicate
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [new StyledCell("Hello", title.ToCellStyle())],
                }, headers: false);
            }

            XDocument styles = XDocument.Parse(ReadEntry(path, "xl/styles.xml"));
            XNamespace ns = styles.Root!.Name.Namespace;
            XElement cellStyleXfs = styles.Root.Element(ns + "cellStyleXfs")!;
            Assert.Equal("2", cellStyleXfs.Attribute("count")?.Value);
            XElement cellStyles = styles.Root.Element(ns + "cellStyles")!;
            Assert.Equal("2", cellStyles.Attribute("count")?.Value);
            Assert.Contains(cellStyles.Elements(ns + "cellStyle"),
                e => e.Attribute("name")?.Value == "Title" && e.Attribute("xfId")?.Value == "1");
            Assert.Contains("Hello", ReadEntry(path, "xl/sharedStrings.xml"));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_AddNamedStyle_WritesCellStyleRecords()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            NamedStyle title = Title();
            using (var writer = new XlsbWriter(path))
            {
                writer.AddNamedStyle(title);
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    [new StyledCell("Hello", title.ToCellStyle())],
                }, headers: false);
            }

            using var archive = ZipFile.OpenRead(path);
            using var stream = archive.GetEntry("xl/styles.bin")!.Open();
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            var records = ReadBiffRecords(memory.ToArray());

            var beginStyleXfs = Assert.Single(records, r => r.Id == 0x272);
            Assert.Equal(2u, BitConverter.ToUInt32(beginStyleXfs.Payload, 0));

            var beginCellStyles = Assert.Single(records, r => r.Id == 0x26B);
            Assert.Equal(2u, BitConverter.ToUInt32(beginCellStyles.Payload, 0));

            var styleRecords = records.Where(r => r.Id == 0x30).ToList();
            Assert.Equal(2, styleRecords.Count);
            string[] names = styleRecords
                .Select(r => System.Text.Encoding.Unicode.GetString(r.Payload, 12, r.Payload.Length - 12))
                .ToArray();
            Assert.Equal(["Normal", "Title"], names);
            // The Title style XF's parent is 0xFFFF (a style XF, not a cell XF).
            int styleXfBlock = records.FindIndex(r => r.Id == 0x272);
            byte[] titleXf = records[styleXfBlock + 2].Payload;
            Assert.Equal(0xFF, titleXf[0]);
            Assert.Equal(0xFF, titleXf[1]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_CreateWithNamedStyle_RoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Create())
            {
                workbook.AddNamedStyle(Title());
                Worksheet data = workbook.AddSheet("Data");
                data["A1"] = "Hello";
                data.SetCellStyleName("A1", "Title");
                workbook.Save(path);
            }

            using var loaded = Workbook.Load(path);
            Assert.Contains("Title", loaded.NamedStyles.Select(s => s.Name));
            Assert.Equal("Hello", loaded["Data"]["A1"]);
            if (extension == ".xlsx")
            {
                NamedStyle title = Assert.Single(loaded.NamedStyles, s => s.Name == "Title");
                Assert.Equal(true, title.Font?.Bold);
                Assert.IsType<PatternFill>(title.Fill);
            }
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_Loaded_AddNamedStyle_SaveRoundTrips(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
            }
            using (var workbook = Workbook.Load(path))
            {
                workbook.AddNamedStyle(Title());
                workbook["Data"]["A1"] = "changed";
                workbook.Save(output);
                // Definition is persisted now: a second save must not re-add it.
                workbook.Save(output);
            }

            using var loaded = Workbook.Load(output);
            Assert.Contains("Title", loaded.NamedStyles.Select(s => s.Name));
            Assert.Equal(2, loaded.NamedStyles.Count); // built-in Normal (template-localized name in XLSB) + Title
            Assert.Equal("changed", loaded["Data"]["A1"]);

            using var source = Workbook.Load(path);
            Assert.DoesNotContain("Title", source.NamedStyles.Select(s => s.Name));
            Assert.Equal("x", source["Data"]["A1"]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_Loaded_CellStyleAssignment_AppliesOnSave(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
            }
            using (var workbook = Workbook.Load(path))
            {
                workbook.AddNamedStyle(Title());
                workbook["Data"].SetCellStyleName("A1", "Title");
                workbook.Save(output);
                // Second save: registrations are deduplicated, still succeeds.
                workbook.Save(output);
            }

            using (var loaded = Workbook.Load(output))
            {
                Assert.Equal("x", loaded["Data"]["A1"]);
                Assert.Contains("Title", loaded.NamedStyles.Select(s => s.Name));
            }

            if (extension == ".xlsx")
            {
                XDocument sheet = XDocument.Parse(ReadEntry(output, "xl/worksheets/sheet1.xml"));
                XNamespace ns = sheet.Root!.Name.Namespace;
                string styleIndex = sheet.Descendants(ns + "c").First().Attribute("s")!.Value;
                XDocument styles = XDocument.Parse(ReadEntry(output, "xl/styles.xml"));
                XElement xf = styles.Root!.Element(ns + "cellXfs")!.Elements(ns + "xf").ElementAt(int.Parse(styleIndex));
                string fontId = xf.Attribute("fontId")!.Value;
                XElement font = styles.Root.Element(ns + "fonts")!.Elements(ns + "font").ElementAt(int.Parse(fontId));
                Assert.NotNull(font.Element(ns + "b"));
            }
            else
            {
                using var archive = ZipFile.OpenRead(output);
                using var stream = archive.GetEntry("xl/styles.bin")!.Open();
                using var memory = new MemoryStream();
                stream.CopyTo(memory);
                var records = ReadBiffRecords(memory.ToArray());
                var fonts = records.Where(r => r.Id == 0x2B).Select(r => r.Payload).ToList();
                bool inCellXfs = false;
                bool foundBoldXf = false;
                foreach (var record in records)
                {
                    if (record.Id == 0x269) { inCellXfs = true; continue; }
                    if (record.Id == 0x26A) { inCellXfs = false; continue; }
                    if (inCellXfs && record.Id == 0x2F)
                    {
                        int fontId = BitConverter.ToUInt16(record.Payload, 4);
                        ushort flags = BitConverter.ToUInt16(fonts[fontId], 2);
                        if ((flags & 0x01) != 0)
                            foundBoldXf = true;
                    }
                }
                Assert.True(foundBoldXf);
            }
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Fact]
    public void XlsxUpdater_AddNamedStyle_DuplicateThrowsAndReturnsIndex()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
            }
            using (var updater = new XlsxUpdater(path))
            {
                Assert.Equal(1, updater.AddNamedStyle(Title()));
                Assert.Throws<ArgumentException>(() => updater.AddNamedStyle(Title()));
                updater.Save(output);
            }
            using var loaded = Workbook.Load(output);
            Assert.Contains("Title", loaded.NamedStyles.Select(s => s.Name));
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Fact]
    public void Workbook_Create_UnknownStyleAssignment_ThrowsBeforeWriting()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using var workbook = Workbook.Create();
            Worksheet data = workbook.AddSheet("Data");
            data["A1"] = "Hello";
            data.SetCellStyleName("A1", "Missing");
            Assert.Throws<ArgumentException>(() => workbook.Save(path));
            Assert.False(File.Exists(path));
        }
        finally
        {
            File.Delete(path);
        }
    }
}
