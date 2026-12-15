using SpreadSheetTasks;
using System.Buffers.Binary;
using System.IO.Compression;

namespace Tests;

[Collection("Sequential")]
public class XlsbSheetViewTests
{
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

    private static uint U32(byte[] payload, int offset)
        => BinaryPrimitives.ReadUInt32LittleEndian(payload.AsSpan(offset, 4));

    [Fact]
    public void XlsbWriter_SheetViewOptions_EmitRecords()
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(".xlsb");
        try
        {
            using (var writer = new XlsbWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { [1, 2], [3, 4] }, new SheetOptions
                {
                    Merges = ["A3:B3"],
                    FreezePanes = "C3",
                    TabColor = "#FF0000",
                    Zoom = 150,
                    ShowGridLines = false,
                    ShowRowColHeaders = false,
                    ShowZeroValues = false,
                    RightToLeft = true,
                }, headers: false);
            }

            byte[] sheet = ReadEntryBytes(path, "xl/worksheets/sheet1.bin");
            var records = ReadRecords(sheet);

            // Head patches land at the template offsets of the sheet part.
            Assert.Equal(new byte[] { 0x05, 0, 0, 0, 0xFF, 0, 0, 0xFF }, sheet.AsSpan(9, 8).ToArray());
            Assert.Equal(0, sheet[54] & 0x04);
            Assert.Equal(0, sheet[54] & 0x08);
            Assert.Equal(0, sheet[54] & 0x10);
            Assert.NotEqual(0, sheet[54] & 0x20);
            Assert.Equal(150, BinaryPrimitives.ReadUInt16LittleEndian(sheet.AsSpan(72, 2)));
            Assert.Equal(150, BinaryPrimitives.ReadUInt16LittleEndian(sheet.AsSpan(74, 2)));

            // Freeze at C3: split 2x2, active bottomLeft pane, frozen flags.
            var pane = Assert.Single(records, record => record.Id == 0x97);
            Assert.Equal(2.0, BinaryPrimitives.ReadDoubleLittleEndian(pane.Payload.AsSpan(0, 8)));
            Assert.Equal(2.0, BinaryPrimitives.ReadDoubleLittleEndian(pane.Payload.AsSpan(8, 8)));
            Assert.Equal(2u, U32(pane.Payload, 16));
            Assert.Equal(2u, U32(pane.Payload, 20));
            Assert.Equal(2u, U32(pane.Payload, 24));
            Assert.Equal(0x03, pane.Payload[28]);

            // Selection in the bottom-right pane at the first unfrozen cell.
            var selections = records.Where(record => record.Id == 0x98).ToList();
            var selection = selections[^1];
            Assert.Equal(0u, U32(selection.Payload, 0));
            Assert.Equal(2u, U32(selection.Payload, 4));
            Assert.Equal(2u, U32(selection.Payload, 8));
            Assert.Equal(1u, U32(selection.Payload, 16));
            Assert.Equal(2u, U32(selection.Payload, 20));
            Assert.Equal(2u, U32(selection.Payload, 28));

            // Merged range records.
            var beginMerges = Assert.Single(records, record => record.Id == 0xB1);
            Assert.Equal(1u, U32(beginMerges.Payload, 0));
            var merge = Assert.Single(records, record => record.Id == 0xB0);
            Assert.Equal(2u, U32(merge.Payload, 0));
            Assert.Equal(2u, U32(merge.Payload, 4));
            Assert.Equal(0u, U32(merge.Payload, 8));
            Assert.Equal(1u, U32(merge.Payload, 12));
            Assert.Single(records, record => record.Id == 0xB2);
        }
        finally
        {
            File.Delete(path);
        }
    }
}
