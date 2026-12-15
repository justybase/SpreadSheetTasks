using SpreadSheetTasks;

namespace Tests;

/// <summary>
/// Stream-based writers spool to a temporary file and publish to the caller's
/// stream only on successful save, so a failed write leaves the target
/// stream untouched (parity with the path writers' staged publish).
/// </summary>
[Collection("Sequential")]
public class StreamSpoolTests
{
    private static ExcelWriter CreateStreamWriter(Stream stream, string extension, bool leaveOpen = true)
        => extension == ".xlsb"
            ? new XlsbWriter(stream, leaveExcelArchiveOpen: leaveOpen)
            : new XlsxWriter(stream, leaveExcelArchiveOpen: leaveOpen);

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void StreamWriter_Success_PublishesToTargetStream(string extension)
    {
        using var stream = new MemoryStream();
        using (ExcelWriter writer = CreateStreamWriter(stream, extension))
        {
            writer.AddSheet("Data");
            writer.WriteSheet(new object?[][] { ["x", 1] }, headers: false);
        }
        Assert.True(stream.CanWrite);
        Assert.True(stream.Length > 0);

        stream.Position = 0;
        using var reader = new XlsxOrXlsbReadOrEdit();
        reader.Open(stream);
        Assert.Equal("x", reader.GetRowsOfSheet("Data").Single()[0]);
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void StreamWriter_Failure_LeavesTargetStreamUntouched(string extension)
    {
        byte[] sentinel = "ORIGINAL-CONTENT"u8.ToArray();
        using var stream = new MemoryStream();
        stream.Write(sentinel, 0, sentinel.Length);

        var table = new ExcelTable("SalesTable", "A1:B2");
        Assert.ThrowsAny<Exception>(() =>
        {
            using ExcelWriter writer = CreateStreamWriter(stream, extension);
            writer.AddSheet("Data");
            writer.WriteSheet(new object?[][]
            {
                ["Region", "Sales"],
                ["North", 120],
            }, new SheetOptions
            {
                Tables = [table],
                Pivots =
                [
                    new PivotTable(table, rows: "Region",
                        values: [new PivotValue("Sales")], location: "Summary!A1", name: "ByRegion"),
                ],
            }, headers: false);
        });

        Assert.Equal(sentinel, stream.ToArray());
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void StreamWriter_LeaveOpenFalse_ClosesTargetAfterPublish(string extension)
    {
        var stream = new MemoryStream();
        using (ExcelWriter writer = CreateStreamWriter(stream, extension, leaveOpen: false))
        {
            writer.AddSheet("Data");
            writer.WriteSheet(new object?[][] { ["x"] }, headers: false);
        }
        Assert.False(stream.CanWrite);
    }
}
