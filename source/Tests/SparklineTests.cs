using SpreadSheetTasks;
using System.Buffers.Binary;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class SparklineTests
{
    private static string ReadEntry(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static byte[] ReadEntryBytes(string path, string name)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(name)!.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    private static List<(int Id, byte[] Payload)> ReadRecords(byte[] data)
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

    private static SparklineGroup[] SampleGroups() =>
    [
        new SparklineGroup("B2:B4", "C2:C4", kind: "line", markers: true, lastPoint: true),
        new SparklineGroup("B5:E5", "B6:E6", kind: "win_loss", emptyCells: "zero",
            lineWidth: 2.25, axisMin: "group", axisMax: 100.0, negativePoints: true),
        new SparklineGroup("Lists!A1:A3", "D2", kind: "column", color: "#00FF00"),
    ];

    private static object?[][] SampleRows() =>
    [
        ["Month", "Sales", "Trend", null],
        ["Jan", 12, null, null],
        ["Feb", 15, null, null],
        ["Mar", 11, null, null],
        ["W/L", 1, -2, 3],
        [null, null, null, null],
    ];

    [Fact]
    public void SparklineGroup_ValidatesArguments()
    {
        Assert.Throws<ArgumentException>(() => new SparklineGroup("A1:A2", "B1", kind: "pie"));
        Assert.Throws<ArgumentException>(() => new SparklineGroup("A1:A2", "B1", emptyCells: "hide"));
        Assert.Throws<ArgumentException>(() => new SparklineGroup("A1:A2", "B1", color: "red"));
        Assert.Throws<ArgumentException>(() => new SparklineGroup("A1:A2", "B1", lineWidth: 0));
        Assert.Throws<ArgumentException>(() => new SparklineGroup("A1:A2", "B1", axisMin: "shared"));
        Assert.Throws<ArgumentNullException>(() => new SparklineGroup(null!, "B1"));
    }

    [Fact]
    public void XlsxWriter_Sparklines_EmitExtLst()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using (var writer = new XlsxWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleRows(), new SheetOptions { Sparklines = SampleGroups() }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { [1], [2], [3] }, headers: false);
            }

            string sheet = ReadEntry(path, "xl/worksheets/sheet1.xml");
            Assert.Contains("<extLst><ext uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\"", sheet);
            Assert.Contains("displayEmptyCellsAs=\"gap\"", sheet);
            Assert.Contains("type=\"stacked\"", sheet);
            Assert.Contains("displayEmptyCellsAs=\"zero\"", sheet);
            Assert.Contains("negative=\"1\"", sheet);
            Assert.Contains("markers=\"1\"", sheet);
            Assert.Contains("last=\"1\"", sheet);
            Assert.Contains("lineWeight=\"2.25\"", sheet);
            Assert.Contains("minAxisType=\"group\"", sheet);
            Assert.Contains("maxAxisType=\"custom\"", sheet);
            Assert.Contains("manualMax=\"100\"", sheet);
            Assert.Contains("<x14:colorSeries rgb=\"FF376092\"/>", sheet);
            Assert.Contains("<x14:colorSeries rgb=\"FF00FF00\"/>", sheet);
            // Expanded per location cell, qualified with the sheet name.
            Assert.Contains("<xm:f>'Data'!B2:B2</xm:f><xm:sqref>C2</xm:sqref>", sheet);
            Assert.Contains("<xm:f>'Data'!B3:B3</xm:f><xm:sqref>C3</xm:sqref>", sheet);
            Assert.Contains("<xm:f>Lists!A1:A3</xm:f><xm:sqref>D2</xm:sqref>", sheet);
            // The extLst is the sheet's last child.
            Assert.True(sheet.TrimEnd().EndsWith("</sparklineGroup></x14:sparklines></extLst></worksheet>", StringComparison.Ordinal)
                || sheet.Contains("</extLst></worksheet>"));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsbWriter_Sparklines_EmitFrtBlock()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(SampleRows(), new SheetOptions { Sparklines = SampleGroups() }, headers: false);
                writer.AddSheet("Lists");
                writer.WriteSheet(new object?[][] { [1], [2], [3] }, headers: false);
            }

            byte[] sheet = ReadEntryBytes(path, "xl/worksheets/sheet1.bin");
            var records = ReadRecords(sheet);
            Assert.Contains(records, record => record.Id == 0x23
                && BinaryPrimitives.ReadUInt32LittleEndian(record.Payload) == 0x0E02);
            Assert.Single(records, record => record.Id == 0x422);
            Assert.Single(records, record => record.Id == 0x423);
            Assert.Equal(3, records.Count(record => record.Id == 0x411));
            Assert.Equal(3, records.Count(record => record.Id == 0x420));
            Assert.Equal(3, records.Count(record => record.Id == 0x421));
            Assert.Equal(3, records.Count(record => record.Id == 0x412));
            // 3 (line column) + 4 (win/loss row) + 1 (single cell) sparklines.
            Assert.Equal(8, records.Count(record => record.Id == 0x413));
            foreach ((int id, byte[] payload) in records.Where(record => record.Id == 0x411))
                Assert.Equal(98, payload.Length);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void WriteSheet_SparklineShapeMismatch_Throws()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx");
        try
        {
            using var writer = new XlsxWriter(path);
            writer.AddSheet("Data");
            Assert.Throws<ArgumentException>(() => writer.WriteSheet(
                SampleRows(),
                new SheetOptions
                {
                    Sparklines = [new SparklineGroup("B2:B3", "C2:C4")],
                },
                headers: false));
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }
}
