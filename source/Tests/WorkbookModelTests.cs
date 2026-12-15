using SpreadSheetTasks;
using System.Net;
using System.Net.Sockets;

namespace Tests;

[Collection("Sequential")]
public class WorkbookModelTests
{
    private static string CreateWorkbook(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        using (var writer = ExcelWriter.CreateWriter(path))
        {
            writer.AddSheet("Data");
            writer.WriteSheet(new object?[][]
            {
                ["Region", "Sales", "When"],
                ["North", 120, new DateTime(2024, 1, 2)],
                ["South", 90, new DateTime(2024, 2, 3)],
            }, headers: false);
            writer.AddSheet("Lists");
            writer.WriteSheet(new object?[][] { ["one"], ["two"] }, headers: false);
        }
        return path;
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Workbook_LoadEditSave_RoundTrips(string extension)
    {
        string path = CreateWorkbook(extension);
        string output = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var workbook = Workbook.Load(path))
            {
                Assert.Equal(["Data", "Lists"], workbook.Sheets.Select(sheet => sheet.Name).ToArray());
                Worksheet data = workbook["Data"];
                Assert.Equal("Region", data["A1"]);
                Assert.Equal(120L, data["B2"]);
                Assert.Equal(new DateTime(2024, 1, 2), data["C2"]);
                Assert.Null(data["D9"]);
                Assert.Equal(3, data.MaxRow);
                Assert.Equal(3, data.MaxColumn);
                Assert.Equal("North", data.GetValues()[1][0]);

                data["B2"] = 999;
                data["D2"] = "new";
                data["A3"] = null;
                data["C4"] = new Formula("B2*2", value: 1998);
                workbook.Save(output);

                // After save-to-path the model is rebound to the new file:
                // a further edit + save must keep the earlier edits.
                data["B2"] = 555;
                workbook.Save();
            }

            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(output);
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal(555L, rows[1][1]);
            Assert.Equal("new", rows[1][3]);
            Assert.True(rows[2][0] is null or DBNull);
            Assert.Equal(1998L, rows[3][2]);
            var lists = reader.GetRowsOfSheet("Lists").ToList();
            Assert.Equal("two", lists[1][0]);

            // The source file is untouched by save-to-path.
            using var sourceReader = new XlsxOrXlsbReadOrEdit();
            sourceReader.Open(path);
            Assert.Equal(120L, sourceReader.GetRowsOfSheet("Data").ElementAt(1)[1]);
        }
        finally
        {
            File.Delete(path);
            File.Delete(output);
        }
    }

    [Fact]
    public void Workbook_SaveInPlace_OverwritesSource()
    {
        string path = CreateWorkbook(".xlsx");
        try
        {
            using (var workbook = Workbook.Load(path))
            {
                workbook[0]["A2"] = "Changed";
                workbook.Save();
            }
            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(path);
            Assert.Equal("Changed", reader.GetRowsOfSheet("Data").ElementAt(1)[0]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Worksheet_CoordinateValidation()
    {
        string path = CreateWorkbook(".xlsx");
        try
        {
            using var workbook = Workbook.Load(path);
            Worksheet data = workbook["Data"];
            Assert.Throws<ArgumentException>(() => _ = data["A1:B2"]);
            Assert.Throws<ArgumentException>(() => data.SetCell("not-a-cell", 1));
            Assert.Throws<KeyNotFoundException>(() => _ = workbook["Nope"]);
            Assert.Same(data, workbook[0]);
            data["b2"] = 42;
            Assert.Equal(42, data["B2"]);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void Workbook_RemoteLoad_CannotSave()
    {
        byte[] payload = File.ReadAllBytes(CreateWorkbook(".xlsx"));
        int port;
        using (var probe = new TcpListener(IPAddress.Loopback, 0))
        {
            probe.Start();
            port = ((IPEndPoint)probe.LocalEndpoint).Port;
        }
        var listener = new HttpListener();
        string prefix = $"http://127.0.0.1:{port}/";
        listener.Prefixes.Add(prefix);
        listener.Start();
        _ = Task.Run(async () =>
        {
            try
            {
                HttpListenerContext context = await listener.GetContextAsync();
                context.Response.StatusCode = 200;
                context.Response.ContentLength64 = payload.Length;
                await context.Response.OutputStream.WriteAsync(payload, 0, payload.Length);
                context.Response.Close();
            }
            catch (Exception ex) when (ex is HttpListenerException or ObjectDisposedException)
            {
            }
        });
        try
        {
            using var workbook = Workbook.Load(prefix + "book.xlsx");
            Assert.Equal("North", workbook["Data"]["A2"]);
            Assert.Throws<NotSupportedException>(() => workbook.Save());
            Assert.Throws<NotSupportedException>(() =>
                workbook.Save(SylvanInteropTestHelpers.CreateTempExcelPath(".xlsx")));
        }
        finally
        {
            listener.Stop();
            listener.Close();
        }
    }
}
