using SpreadSheetTasks;
using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace Tests;

[Collection("Sequential")]
public class ImageTests
{
    private static string NewTempDir()
    {
        string dir = Path.Combine(Path.GetTempPath(), "sst-images-" + Guid.NewGuid().ToString("N"));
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

    private static List<string> ZipNames(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        return archive.Entries.Select(entry => entry.FullName).ToList();
    }

    private static byte[] PngHeader(int width, int height)
    {
        var data = new byte[24];
        new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }.CopyTo(data, 0);
        data[11] = 13;
        Encoding.ASCII.GetBytes("IHDR").CopyTo(data, 12);
        BinaryPrimitives.WriteUInt32BigEndian(data.AsSpan(16, 4), (uint)width);
        BinaryPrimitives.WriteUInt32BigEndian(data.AsSpan(20, 4), (uint)height);
        return data;
    }

    private static byte[] JpegHeader(int width, int height)
    {
        var data = new List<byte> { 0xFF, 0xD8 };
        data.AddRange(new byte[] { 0xFF, 0xE0, 0x00, 0x10 });
        data.AddRange(Encoding.ASCII.GetBytes("JFIF\0"));
        data.AddRange(new byte[] { 0x01, 0x01, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00 });
        data.AddRange(new byte[] { 0xFF, 0xC0, 0x00, 0x11, 0x08 });
        data.Add((byte)(height >> 8));
        data.Add((byte)height);
        data.Add((byte)(width >> 8));
        data.Add((byte)width);
        data.AddRange(new byte[] { 0x03, 0x01, 0x11, 0x00, 0x02, 0x11, 0x00, 0x03, 0x11, 0x00 });
        data.AddRange(new byte[] { 0xFF, 0xD9 });
        return data.ToArray();
    }

    private static readonly byte[] Gif1X1 =
    [
        0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x01, 0x00, 0x01, 0x00, 0x80, 0x00, 0x00,
        0xFF, 0x00, 0x00, 0x00, 0x00, 0x00, 0x21, 0xF9, 0x04, 0x00, 0x00, 0x00, 0x00,
        0x00, 0x2C, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00, 0x00, 0x02, 0x02,
        0x44, 0x01, 0x00, 0x3B,
    ];

    private static byte[] BmpBytes(int width, int height)
    {
        int rowLength = width * 3;
        int padding = (4 - (rowLength % 4)) % 4;
        int pixelBytes = (rowLength + padding) * height;
        byte[] data = new byte[54 + pixelBytes];
        data[0] = (byte)'B';
        data[1] = (byte)'M';
        BinaryPrimitives.WriteInt32LittleEndian(data.AsSpan(2, 4), data.Length);
        BinaryPrimitives.WriteInt32LittleEndian(data.AsSpan(10, 4), 54);
        BinaryPrimitives.WriteInt32LittleEndian(data.AsSpan(14, 4), 40);
        BinaryPrimitives.WriteInt32LittleEndian(data.AsSpan(18, 4), width);
        BinaryPrimitives.WriteInt32LittleEndian(data.AsSpan(22, 4), height);
        BinaryPrimitives.WriteUInt16LittleEndian(data.AsSpan(26, 2), 1);
        BinaryPrimitives.WriteUInt16LittleEndian(data.AsSpan(28, 2), 24);
        BinaryPrimitives.WriteInt32LittleEndian(data.AsSpan(34, 4), pixelBytes);
        for (int i = 54; i < data.Length; i += 3)
        {
            data[i] = 0xFF;
            data[i + 1] = 0x00;
            data[i + 2] = 0x00;
        }
        return data;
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
    public void Image_IdentifiesFormatsAndComputesDimensions()
    {
        byte[] png = PngHeader(40, 20);
        var natural = new Image(png);
        Assert.Equal("png", natural.Extension);
        Assert.Equal("A1", natural.Anchor);
        Assert.Null(natural.Width);
        Assert.Null(natural.Height);
        Assert.Equal(40, natural.PixelWidth);
        Assert.Equal(20, natural.PixelHeight);
        Assert.Equal(64, natural.Digest.Length);
        Assert.Equal(natural.Digest.ToLowerInvariant(), natural.Digest);
        Assert.Equal(png, natural.Data);

        var byWidth = new Image(png, anchor: "B2", width: 80);
        Assert.Equal(80, byWidth.Width);
        Assert.Null(byWidth.Height);
        Assert.Equal(80, byWidth.PixelWidth);
        Assert.Equal(40, byWidth.PixelHeight);

        var byHeight = new Image(png, width: null, height: 10);
        Assert.Equal(20, byHeight.PixelWidth);
        Assert.Equal(10, byHeight.PixelHeight);

        var both = new Image(png, width: 180, height: 60);
        Assert.Equal(180, both.PixelWidth);
        Assert.Equal(60, both.PixelHeight);

        var jpg = new Image(JpegHeader(300, 150));
        Assert.Equal("jpeg", jpg.Extension);
        Assert.Equal(300, jpg.PixelWidth);
        Assert.Equal(150, jpg.PixelHeight);

        var gif = new Image(Gif1X1, width: 30);
        Assert.Equal("gif", gif.Extension);
        Assert.Equal(30, gif.PixelWidth);
        Assert.Equal(30, gif.PixelHeight);

        var bmp = new Image(BmpBytes(6, 3));
        Assert.Equal("bmp", bmp.Extension);
        Assert.Equal(6, bmp.PixelWidth);
        Assert.Equal(3, bmp.PixelHeight);

        var fromMemory = new Image(new ReadOnlyMemory<byte>(png), anchor: "C3");
        Assert.Equal("C3", fromMemory.Anchor);
        Assert.Equal(natural.Digest, fromMemory.Digest);

        using var stream = new MemoryStream(png);
        var fromStream = new Image(stream, description: "Logo \U0001F600");
        Assert.Equal(40, fromStream.PixelWidth);
        Assert.Equal("Logo \U0001F600", fromStream.Description);
        Assert.Equal(stream.Length, stream.Position);
    }

    [Fact]
    public void Image_ReadsFilesAndValidatesInputs()
    {
        string dir = NewTempDir();
        try
        {
            string path = Path.Combine(dir, "logo.png");
            byte[] png = PngHeader(64, 32);
            File.WriteAllBytes(path, png);
            var image = new Image(path);
            Assert.Equal(64, image.PixelWidth);
            Assert.Equal(32, image.PixelHeight);
            Assert.Equal(png, image.Data);

            Assert.Throws<ArgumentException>(() => new Image(new byte[] { (byte)'I', (byte)'I', 0x2A, 0x00, 0, 0, 0, 0 }, "x.tif"));
            Assert.Throws<ArgumentException>(() => new Image(new byte[] { 0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0, 0, 0, 0, 0 }, "x.gif"));
            Assert.Throws<ArgumentException>(() => new Image(
                new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 0 }, "x.png"));
            Assert.Throws<ArgumentException>(() => new Image(new byte[] { 0xFF, 0xD8, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 }, "x.jpg"));
            Assert.Throws<ArgumentException>(() => new Image(png, anchor: "A1:B2"));
            Assert.Throws<ArgumentException>(() => new Image(png, anchor: "bad"));
            Assert.Throws<ArgumentException>(() => new Image(png, width: 0));
            Assert.Throws<ArgumentException>(() => new Image(png, width: 16385));
            Assert.Throws<ArgumentException>(() => new Image(png, height: -1));
            Assert.Throws<ArgumentException>(() => new Image(png, description: "bad\u0001text"));
            Assert.Throws<ArgumentNullException>(() => new Image((byte[])null!));
            Assert.Throws<ArgumentNullException>(() => new Image((Stream)null!));
            Assert.Throws<ArgumentNullException>(() => new Image((string)null!));
            Assert.Throws<ArgumentException>(() => new Image(png, description: "bad\uFFFE"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ImagesShareMediaAndMatchDrawingParts()
    {
        string dir = NewTempDir();
        try
        {
            byte[] png = PngHeader(40, 20);
            byte[] jpg = JpegHeader(300, 150);
            string xlsx = Path.Combine(dir, "pictures.xlsx");
            string xlsb = Path.Combine(dir, "pictures.xlsb");

            foreach (string path in new[] { xlsx, xlsb })
            {
                using ExcelWriter writer = ExcelWriter.CreateWriter(path);
                writer.AddSheet("Logo");
                writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    Images =
                    [
                        new Image(png, anchor: "B2"),
                        new Image(png, anchor: "D2", width: 80),
                        new Image(jpg, anchor: "F2", description: "Company\nlogo"),
                    ],
                });
                writer.AddSheet("Again");
                writer.WriteSheet(new object?[][] { ["y"] }, new SheetOptions
                {
                    Images = [new Image(png, anchor: "A3", description: "Company logo")],
                });
            }

            foreach (string path in new[] { xlsx, xlsb })
            {
                List<string> names = ZipNames(path);
                Assert.Equal(new[] { "xl/media/image1.png", "xl/media/image2.jpeg" },
                    names.Where(name => name.StartsWith("xl/media/", StringComparison.Ordinal)).OrderBy(n => n));
                Assert.Equal(png, ReadEntry(path, "xl/media/image1.png"));
                Assert.Equal(jpg, ReadEntry(path, "xl/media/image2.jpeg"));
                Assert.Contains("xl/theme/theme1.xml", names);

                string drawing1 = ReadEntryText(path, "xl/drawings/drawing1.xml");
                Assert.Equal(3, drawing1.Split("</pic>").Length - 1);
                Assert.Contains("<col>1</col><colOff>0</colOff><row>1</row><rowOff>0</rowOff>", drawing1);
                Assert.Contains("<col>3</col>", drawing1);
                Assert.Contains("<col>5</col>", drawing1);
                Assert.Contains("<ext cx=\"381000\" cy=\"190500\"/>", drawing1);
                Assert.Contains("<ext cx=\"762000\" cy=\"381000\"/>", drawing1);
                Assert.Contains("<ext cx=\"2857500\" cy=\"1428750\"/>", drawing1);
                Assert.Contains("descr=\"Company&#10;logo\"", drawing1);

                string drawing2 = ReadEntryText(path, "xl/drawings/drawing2.xml");
                Assert.Equal(2, drawing2.Split("</pic>").Length);
                Assert.Contains("<col>0</col><colOff>0</colOff><row>2</row><rowOff>0</rowOff>", drawing2);
                Assert.Contains("descr=\"Company logo\"", drawing2);

                string rels1 = ReadEntryText(path, "xl/drawings/_rels/drawing1.xml.rels");
                Assert.Equal(3, rels1.Split("<Relationship ").Length - 1);
                Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image1.png\"", rels1);
                Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image1.png\"", rels1);
                Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image2.jpeg\"", rels1);
                string rels2 = ReadEntryText(path, "xl/drawings/_rels/drawing2.xml.rels");
                Assert.Equal(1, rels2.Split("<Relationship ").Length - 1);
                Assert.Contains("Target=\"../media/image1.png\"", rels2);

                string linkTypes = ReadEntryText(path, "[Content_Types].xml");
                Assert.Contains("<Default Extension=\"png\" ContentType=\"image/png\"/>", linkTypes);
                Assert.Contains("<Default Extension=\"jpeg\" ContentType=\"image/jpeg\"/>", linkTypes);
                Assert.Equal(2, linkTypes.Split("application/vnd.openxmlformats-officedocument.drawing+xml").Length - 1);
                Assert.Contains("/xl/theme/theme1.xml", linkTypes);
            }

            XDocument sheetXlsx = LoadXmlEntry(xlsx, "xl/worksheets/sheet1.xml");
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            XElement drawingElement = sheetXlsx.Root!.Element(ns + "drawing")!;
            Assert.Equal("rId1", drawingElement.Attribute(relNs + "id")!.Value);
            string sheetRelsXlsx = ReadEntryText(xlsx, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", sheetRelsXlsx);
            string workbookRelsXlsx = ReadEntryText(xlsx, "xl/_rels/workbook.xml.rels");
            Assert.Contains("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"", workbookRelsXlsx);

            byte[] sheetBin = ReadEntry(xlsb, "xl/worksheets/sheet1.bin");
            var records = ReadRecords(sheetBin);
            var drawingRecord = records.Where(r => r.Id == 0x226).Select(r => r.Offset).ToList();
            Assert.Single(drawingRecord);
            int payloadOffset = drawingRecord[0];
            int charCount = BitConverter.ToInt32(sheetBin, payloadOffset);
            Assert.Equal(4, charCount);
            Assert.Equal("rId2", Encoding.Unicode.GetString(sheetBin, payloadOffset + 4, charCount * 2));
            string sheetRelsXlsb = ReadEntryText(xlsb, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", sheetRelsXlsb);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", sheetRelsXlsb);

            Assert.Equal(ReadEntryText(xlsx, "xl/drawings/drawing1.xml"), ReadEntryText(xlsb, "xl/drawings/drawing1.xml"));
            Assert.Equal(ReadEntryText(xlsx, "xl/drawings/_rels/drawing1.xml.rels"), ReadEntryText(xlsb, "xl/drawings/_rels/drawing1.xml.rels"));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_ImagesFromMemoryGifAndBmpStoreEachFormatOnce()
    {
        string dir = NewTempDir();
        try
        {
            byte[] png = PngHeader(20, 10);
            byte[] bmp = BmpBytes(6, 3);
            Image[] images =
            [
                new Image(png, anchor: "A1"),
                new Image(new ReadOnlyMemory<byte>(png), anchor: "A5", width: 40),
                new Image(png, anchor: "A10"),
                new Image(Gif1X1, anchor: "C1", width: 30),
                new Image(bmp, anchor: "C5"),
            ];
            Assert.Equal(
                new[]
                {
                    ("png", 20, 10),
                    ("png", 40, 20),
                    ("png", 20, 10),
                    ("gif", 30, 30),
                    ("bmp", 6, 3),
                },
                images.Select(image => (image.Extension, image.PixelWidth, image.PixelHeight)).ToArray());

            foreach (string extension in new[] { "xlsx", "xlsb" })
            {
                string path = Path.Combine(dir, "memory_images." + extension);
                using (ExcelWriter writer = ExcelWriter.CreateWriter(path))
                {
                    writer.AddSheet("Pictures");
                    writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions { Images = images });
                }
                List<string> names = ZipNames(path);
                Assert.Equal(
                    new[] { "xl/media/image1.png", "xl/media/image2.gif", "xl/media/image3.bmp" },
                    names.Where(name => name.StartsWith("xl/media/", StringComparison.Ordinal)).OrderBy(name => name).ToArray());
                string types = ReadEntryText(path, "[Content_Types].xml");
                Assert.Contains("<Default Extension=\"gif\" ContentType=\"image/gif\"/>", types);
                Assert.Contains("<Default Extension=\"bmp\" ContentType=\"image/bmp\"/>", types);
                string drawing = ReadEntryText(path, "xl/drawings/drawing1.xml");
                Assert.Equal(5, drawing.Split("</pic>").Length - 1);
                string rels = ReadEntryText(path, "xl/drawings/_rels/drawing1.xml.rels");
                Assert.Equal(5, rels.Split("<Relationship ").Length - 1);
                Assert.Equal(3, rels.Split("Target=\"../media/image1.png\"").Length - 1);
                Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image2.gif\"", rels);
                Assert.Contains("Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image3.bmp\"", rels);
            }
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_DrawingRelationshipFollowsTablesAndHyperlinksAndSchemaOrder()
    {
        string dir = NewTempDir();
        try
        {
            byte[] png = PngHeader(20, 10);
            string xlsx = Path.Combine(dir, "mixed.xlsx");
            using (var writer = new XlsxWriter(xlsx))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["name", "qty", "link"],
                    ["a", 1, new Hyperlink("https://example.com/a", text: "a")],
                    ["b", 2, new Hyperlink("https://example.com/b", text: "b")],
                }, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                    Images = [new Image(png, anchor: "E2")],
                    PrintSettings = new PrintSettings(printArea: "A1:B3"),
                    AutoFilter = true,
                }, headers: false);
            }
            string sheetXml = ReadEntryText(xlsx, "xl/worksheets/sheet1.xml");
            string sheetRels = ReadEntryText(xlsx, "xl/worksheets/_rels/sheet1.xml.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\"", sheetRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/a\" TargetMode=\"External\"", sheetRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://example.com/b\" TargetMode=\"External\"", sheetRels);
            Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", sheetRels);
            Assert.Contains("<drawing r:id=\"rId4\"/>", sheetXml);
            Assert.True(sheetXml.IndexOf("<drawing ", StringComparison.Ordinal)
                < sheetXml.IndexOf("<tableParts ", StringComparison.Ordinal));
            Assert.True(sheetXml.IndexOf("</pageSetup>", StringComparison.Ordinal)
                < sheetXml.IndexOf("<drawing ", StringComparison.Ordinal));

            string xlsb = Path.Combine(dir, "mixed.xlsb");
            using (var writer = new XlsbWriter(xlsb))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["name", "qty"],
                    ["a", 1],
                    ["b", 2],
                }, new SheetOptions
                {
                    Tables = [new ExcelTable("Tbl", "A1:B3")],
                    Images = [new Image(png, anchor: "E2")],
                    PrintSettings = new PrintSettings(printArea: "A1:B3"),
                }, headers: false);
            }
            string xlsbRels = ReadEntryText(xlsb, "xl/worksheets/_rels/sheet1.bin.rels");
            Assert.Contains("Id=\"rId1\" Type=\"http://schemas.microsoft.com/office/2006/relationships/xlBinaryIndex\"", xlsbRels);
            Assert.Contains("Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\"", xlsbRels);
            Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"", xlsbRels);
            byte[] sheetBin = ReadEntry(xlsb, "xl/worksheets/sheet1.bin");
            int offset = ReadRecords(sheetBin).First(r => r.Id == 0x226).Offset;
            int count = BitConverter.ToInt32(sheetBin, offset);
            Assert.Equal("rId3", Encoding.Unicode.GetString(sheetBin, offset + 4, count * 2));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }

    [Fact]
    public void Writers_StreamedXlsxImagesAndInvalidImageListLeavesWriterUsable()
    {
        string dir = NewTempDir();
        try
        {
            byte[] png = PngHeader(10, 10);
            string xlsx = Path.Combine(dir, "streamed.xlsx");
            using (var writer = new XlsxWriter(xlsx, InMemoryMode: false))
            {
                writer.AddSheet("Data");
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    Images = new Image[] { null! },
                }));
                writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    Images = [new Image(png, anchor: "B2")],
                });
            }
            Assert.Contains("<pic>", ReadEntryText(xlsx, "xl/drawings/drawing1.xml"));
            Assert.Contains("xl/media/image1.png", ZipNames(xlsx));

            string xlsb = Path.Combine(dir, "invalid.xlsb");
            using (var writer = new XlsbWriter(xlsb))
            {
                writer.AddSheet("Data");
                Assert.Throws<ArgumentException>(() => writer.WriteSheet(new object?[][] { ["x"] }, new SheetOptions
                {
                    Images = new Image[] { null! },
                }));
                writer.WriteSheet(new object?[][] { ["x"] });
            }
            Assert.DoesNotContain(ZipNames(xlsb), name => name.StartsWith("xl/drawings/", StringComparison.Ordinal));
        }
        finally
        {
            Directory.Delete(dir, recursive: true);
        }
    }
}
