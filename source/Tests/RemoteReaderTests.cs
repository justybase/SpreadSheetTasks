using SpreadSheetTasks;
using System.Net;
using System.Net.Sockets;

namespace Tests;

[Collection("Sequential")]
public class RemoteReaderTests
{
    private static (string Url, HttpListener Listener) StartServer(byte[] payload, string fileName)
    {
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
                context.Response.ContentType = "application/octet-stream";
                context.Response.ContentLength64 = payload.Length;
                await context.Response.OutputStream.WriteAsync(payload, 0, payload.Length);
                context.Response.Close();
            }
            catch (HttpListenerException)
            {
                // Listener closed during teardown.
            }
            catch (ObjectDisposedException)
            {
            }
        });
        return ($"http://127.0.0.1:{port}/{fileName}", listener);
    }

    private static byte[] CreateWorkbook(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][] { ["Region", "Sales"], ["North", 120] }, headers: false);
            }
            return File.ReadAllBytes(path);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsb")]
    public void Reader_OpensHttpWorkbook(string extension)
    {
        byte[] payload = CreateWorkbook(extension);
        var (url, listener) = StartServer(payload, "book" + extension);
        try
        {
            using var reader = new XlsxOrXlsbReadOrEdit();
            reader.Open(url);
            Assert.Equal(["Data"], reader.GetSheetNames());
            var rows = reader.GetRowsOfSheet("Data").ToList();
            Assert.Equal("Region", rows[0][0]);
            Assert.Equal(120L, rows[1][1]);
        }
        finally
        {
            listener.Stop();
            listener.Close();
        }
    }

    [Fact]
    public void Reader_RemoteUpdateModeIsRefused()
    {
        byte[] payload = CreateWorkbook(".xlsx");
        var (url, listener) = StartServer(payload, "book.xlsx");
        try
        {
            using var reader = new XlsxOrXlsbReadOrEdit();
            Assert.Throws<NotSupportedException>(() => reader.Open(url, updateMode: true));
        }
        finally
        {
            listener.Stop();
            listener.Close();
        }
    }
}
