using SpreadSheetTasks;
using System.IO.Compression;
using System.Xml;

namespace Tests;

/// <summary>
/// Deterministic corruption fuzz for the streaming reader: mutated packages
/// (byte flips inside entries, truncated entries, truncated archives) must
/// either read successfully or fail with a typed exception — never crash
/// with an unhandled runtime error (index/overflow/null dereference).
/// </summary>
[Collection("Sequential")]
public class FuzzRobustnessTests
{
    private static readonly Type[] AllowedExceptions =
    [
        typeof(InvalidDataException),
        typeof(InvalidFileException),
        typeof(IOException),
        typeof(ArgumentException),
        typeof(XmlException),
        typeof(InvalidOperationException),
        typeof(NotSupportedException),
        typeof(SpreadSheetTasksException),
    ];

    private static byte[] CreateWorkbook(string extension)
    {
        string path = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            using (var writer = ExcelWriter.CreateWriter(path))
            {
                writer.AddSheet("Data");
                writer.WriteSheet(new object?[][]
                {
                    ["Region", "Quarter", "Sales", "When"],
                    ["North", "Q1", 1300, new DateTime(2024, 1, 2)],
                    ["South", "Q2", 1600, new DateTime(2024, 2, 3)],
                }, headers: false);
                writer.AddSheet("Second");
                writer.WriteSheet(new object?[][] { [1, 2.5, true, "text"] }, headers: false);
            }
            return File.ReadAllBytes(path);
        }
        finally
        {
            File.Delete(path);
        }
    }

    private static byte[] MutateEntry(byte[] package, string entryName, int mode, Random random)
    {
        using var input = new MemoryStream(package);
        using var archive = new ZipArchive(input, ZipArchiveMode.Read);
        using var output = new MemoryStream();
        using (var outputArchive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                using var entryStream = entry.Open();
                using var entryMemory = new MemoryStream();
                entryStream.CopyTo(entryMemory);
                byte[] data = entryMemory.ToArray();
                if (entry.FullName == entryName)
                {
                    data = mode switch
                    {
                        0 => data[..(data.Length / 2)],
                        1 => FlipBytes(data, random, Math.Max(1, data.Length / 20)),
                        _ => data[..Math.Min(data.Length, random.Next(0, 32))],
                    };
                }
                using var outStream = outputArchive.CreateEntry(entry.FullName, CompressionLevel.NoCompression).Open();
                outStream.Write(data, 0, data.Length);
            }
        }
        return output.ToArray();
    }

    private static byte[] FlipBytes(byte[] data, Random random, int count)
    {
        byte[] copy = data.ToArray();
        for (int i = 0; i < count && copy.Length > 0; i++)
            copy[random.Next(copy.Length)] ^= (byte)(1 << random.Next(8));
        return copy;
    }

    private static void TryReadAll(string path)
    {
        using var reader = new XlsxOrXlsbReadOrEdit();
        reader.Open(path);
        foreach (string sheet in reader.GetSheetNames())
        {
            int rows = 0;
            foreach (object[] row in reader.GetRowsOfSheet(sheet))
            {
                _ = row.Length;
                if (++rows > 10000)
                    break;
            }
        }
    }

    private static void RunMutations(byte[] package, string extension, string label)
    {
        var offenders = new List<string>();
        string mutPath = SylvanInteropTestHelpers.CreateTempExcelPath(extension);
        try
        {
            // Truncated archives at assorted lengths.
            var random = new Random(42);
            for (int i = 0; i < 24; i++)
            {
                int length = random.Next(0, package.Length);
                File.WriteAllBytes(mutPath, package[..length]);
                try
                {
                    TryReadAll(mutPath);
                }
                catch (Exception ex) when (AllowedExceptions.Any(t => t.IsInstanceOfType(ex)))
                {
                }
                catch (Exception ex)
                {
                    offenders.Add($"truncate@{length}: {ex.GetType().Name}: {ex.Message}");
                }
            }

            // Per-entry mutations on the payload-bearing parts.
            string[] entries;
            using (var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read))
                entries = archive.Entries.Select(entry => entry.FullName).ToArray();
            var mutationRandom = new Random(1234);
            foreach (string entryName in entries)
            {
                for (int mode = 0; mode < 3; mode++)
                {
                    for (int trial = 0; trial < 2; trial++)
                    {
                        byte[] mutated = MutateEntry(package, entryName, mode, mutationRandom);
                        File.WriteAllBytes(mutPath, mutated);
                        try
                        {
                            TryReadAll(mutPath);
                        }
                        catch (Exception ex) when (AllowedExceptions.Any(t => t.IsInstanceOfType(ex)))
                        {
                        }
                        catch (Exception ex)
                        {
                            offenders.Add($"{entryName} mode={mode} trial={trial}: {ex.GetType().Name}: {ex.Message}");
                        }
                    }
                }
            }
        }
        finally
        {
            try
            {
                File.Delete(mutPath);
            }
            catch (IOException)
            {
                // A failed open can leave the archive stream to the GC finalizer.
            }
        }
        Assert.True(offenders.Count == 0,
            $"{label} produced {offenders.Count} unexpected exception(s):\n" + string.Join("\n", offenders.Take(20)));
    }

    [Fact]
    public void Reader_XlsxCorruption_OnlyTypedExceptions()
    {
        RunMutations(CreateWorkbook(".xlsx"), ".xlsx", "xlsx");
    }

    [Fact]
    public void Reader_XlsbCorruption_OnlyTypedExceptions()
    {
        RunMutations(CreateWorkbook(".xlsb"), ".xlsb", "xlsb");
    }
}
