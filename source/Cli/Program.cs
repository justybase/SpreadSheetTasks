using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using SpreadSheetTasks;

namespace SpreadSheetTasks.Cli;

/// <summary>
/// Command line front end mirroring xlspy's CLI: inspect, sheets, validate,
/// convert, extract, replace and diff workbooks.
/// </summary>
public static class Program
{
    public static int Main(string[] args) => Run(args, Console.Out, Console.Error);

    public static int Run(string[] args, TextWriter stdout, TextWriter stderr)
    {
        try
        {
            if (args.Length == 0)
                throw new UsageException("no command given");
            string command = args[0];
            string[] rest = args[1..];
            return command switch
            {
                "inspect" => Inspect(rest, stdout),
                "sheets" => Sheets(rest, stdout),
                "validate" => Validate(rest, stdout),
                "convert" => ConvertWorkbook(rest, stdout),
                "extract" => Extract(rest, stdout, stderr),
                "replace" => Replace(rest, stderr),
                "diff" => Diff(rest, stdout),
                "--help" or "-h" or "help" => PrintUsage(stdout),
                _ => throw new UsageException($"unknown command '{command}'"),
            };
        }
        catch (UsageException ex)
        {
            stderr.WriteLine(ex.Message);
            stderr.WriteLine(Usage);
            return 2;
        }
        catch (Exception ex) when (ex is CliException or IOException or InvalidDataException or ArgumentException
            or KeyNotFoundException or InvalidOperationException or JsonException
            or UnauthorizedAccessException or NotSupportedException or SpreadSheetTasksException)
        {
            stderr.WriteLine($"error: {ex.Message}");
            return 1;
        }
    }

    private const string Usage =
        "Usage: SpreadSheetTasks.Cli <command> [options]\n" +
        "Commands:\n" +
        "  inspect <path> [--json]\n" +
        "  sheets <path> [--json]\n" +
        "  validate <path> [--quick]\n" +
        "  convert <source> <destination> [--values-only]\n" +
        "  extract <path> [--sheet NAME | --sheet-index N] [--format csv|jsonl|json] [-o FILE] [--header|--no-header] [--formulas] [--limit N] [--all-sheets]\n" +
        "  replace <path> (--output FILE | --in-place) --from FILE [--sheet NAME | --sheet-index N] [--format csv|jsonl|json] [--delimiter C] [--header|--no-header] [--coerce]\n" +
        "  diff <left> <right> [--sheet NAME] [--json] [--max-diffs N]";

    private static int PrintUsage(TextWriter stdout)
    {
        stdout.WriteLine(Usage);
        return 0;
    }

    private sealed class UsageException(string message) : Exception(message);

    private sealed class CliException(string message) : Exception(message);

    private sealed class ParsedArgs
    {
        internal List<string> Positional { get; } = [];
        internal Dictionary<string, string?> Options { get; } = new(StringComparer.Ordinal);
        internal HashSet<string> Flags { get; } = new(StringComparer.Ordinal);

        internal string? Get(string name) => Options.TryGetValue(name, out string? value) ? value : null;
        internal bool Has(string name) => Flags.Contains(name);
        internal string RequirePositional(int index, string description)
            => Positional.Count > index
                ? Positional[index]
                : throw new UsageException($"missing {description}");
    }

    private static ParsedArgs ParseArgs(string[] args, string[] valueOptions, string[] flagOptions)
    {
        var parsed = new ParsedArgs();
        var valueSet = new HashSet<string>(valueOptions, StringComparer.Ordinal);
        var flagSet = new HashSet<string>(flagOptions, StringComparer.Ordinal);
        for (int i = 0; i < args.Length; i++)
        {
            string arg = args[i];
            if (arg == "-o")
            {
                if (!valueSet.Contains("output") || i + 1 >= args.Length)
                    throw new UsageException("option -o needs a value");
                parsed.Options["output"] = args[++i];
                continue;
            }
            if (!arg.StartsWith('-') || arg == "-")
            {
                parsed.Positional.Add(arg);
                continue;
            }
            string body = arg[2..];
            string name;
            string? inlineValue = null;
            int equals = body.IndexOf('=');
            if (equals >= 0)
            {
                name = body[..equals];
                inlineValue = body[(equals + 1)..];
            }
            else
            {
                name = body;
            }
            if (flagSet.Contains(name))
            {
                if (inlineValue is not null)
                    throw new UsageException($"option --{name} does not take a value");
                parsed.Flags.Add(name);
            }
            else if (valueSet.Contains(name))
            {
                if (inlineValue is not null)
                    parsed.Options[name] = inlineValue;
                else if (i + 1 < args.Length)
                    parsed.Options[name] = args[++i];
                else
                    throw new UsageException($"option --{name} needs a value");
            }
            else
            {
                throw new UsageException($"unknown option '{arg}'");
            }
        }
        return parsed;
    }

    // ------------------------------------------------------------------ shared

    private static readonly string[] WorkbookExtensions = [".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb"];

    private static string ExtensionOf(string path) => Path.GetExtension(path).ToLowerInvariant();

    private static string FormatFromName(string path)
    {
        string ext = ExtensionOf(path);
        return ext.Length > 0 ? ext[1..] : "unknown";
    }

    private static bool PackageIsXlsb(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        return archive.GetEntry("xl/workbook.bin") is not null;
    }

    private static XlsxOrXlsbReadOrEdit OpenReader(string path)
    {
        var reader = new XlsxOrXlsbReadOrEdit();
        try
        {
            reader.Open(path);
            return reader;
        }
        catch
        {
            reader.Dispose();
            throw;
        }
    }

    private static string ResolveSheet(IReadOnlyList<string> names, string? sheet, int? sheetIndex)
    {
        if (sheetIndex is { } index)
        {
            if (index < 0 || index >= names.Count)
                throw new CliException($"sheet index {index} is out of range; the workbook has {names.Count} sheets");
            return names[index];
        }
        if (sheet is not null)
        {
            if (!names.Contains(sheet, StringComparer.Ordinal))
                throw new CliException($"sheet '{sheet}' not found; sheets: {(names.Count == 0 ? "(none)" : string.Join(", ", names))}");
            return sheet;
        }
        if (names.Count == 1)
            return names[0];
        throw new CliException("the workbook has several sheets; name one with --sheet or --sheet-index");
    }

    private static int? ParseOptionalInt(string? value, string optionName)
    {
        if (value is null)
            return null;
        if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed))
            throw new UsageException($"option --{optionName} needs an integer, got '{value}'");
        return parsed;
    }

    private static object? JsonValue(object? value)
    {
        switch (value)
        {
            case null:
            case DBNull:
                return null;
            case bool b:
                return b;
            case string s:
                return s;
            case sbyte or byte or short or ushort or int or uint or long:
                return Convert.ToInt64(value, CultureInfo.InvariantCulture);
            case ulong ul:
                return ul <= long.MaxValue ? (object)(long)ul : (object)ul.ToString(CultureInfo.InvariantCulture);
            case float f:
                return JsonValue((double)f);
            case double d:
                if (double.IsNaN(d))
                    return null;
                if (double.IsPositiveInfinity(d))
                    return "Infinity";
                if (double.IsNegativeInfinity(d))
                    return "-Infinity";
                return d;
            case decimal dec:
                return dec == decimal.Truncate(dec) && dec >= long.MinValue && dec <= long.MaxValue
                    ? (object)(long)dec
                    : (object)(double)dec;
            case DateTime dt:
                return IsoFormat(dt);
            case DateTimeOffset dto:
                return IsoFormat(dto.DateTime);
            case DateOnly date:
                return date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            case TimeOnly time:
                return time.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            case byte[] bytes:
                return Encoding.UTF8.GetString(bytes);
            default:
                return Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty;
        }
    }

    private static string IsoFormat(DateTime value)
    {
        string text = value.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
        long fraction = value.Ticks % TimeSpan.TicksPerSecond;
        if (fraction != 0)
            text += "." + fraction.ToString("D7", CultureInfo.InvariantCulture).TrimEnd('0');
        return text;
    }

    private static string PythonFloat(double value)
    {
        string text = value.ToString("R", CultureInfo.InvariantCulture);
        if (!text.Contains('.') && !text.Contains('e') && !text.Contains('E'))
            text += ".0";
        return text;
    }

    private static string CsvText(object? value)
    {
        object? converted = JsonValue(value);
        return converted switch
        {
            null => string.Empty,
            double d => PythonFloat(d),
            _ => Convert.ToString(converted, CultureInfo.InvariantCulture) ?? string.Empty,
        };
    }

    private static string Repr(object? value)
    {
        object? converted = JsonValue(value);
        return converted switch
        {
            null => "None",
            bool b => b ? "True" : "False",
            double d => PythonFloat(d),
            string s => "'" + s.Replace("\\", "\\\\", StringComparison.Ordinal)
                .Replace("'", "\\'", StringComparison.Ordinal) + "'",
            _ => Convert.ToString(converted, CultureInfo.InvariantCulture) ?? string.Empty,
        };
    }

    private static void WriteJson(TextWriter writer, object? value, bool indent)
    {
        writer.Write(JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = indent }));
        writer.Write("\n");
    }

    // ------------------------------------------------------------------ inspect

    private sealed class SheetInfo
    {
        internal required string Name { get; init; }
        internal required string State { get; init; }
        internal required int MaxRow { get; init; }
        internal required int MaxColumn { get; init; }
        internal required Dictionary<string, int> Counts { get; init; }
    }

    private static (List<SheetInfo> Sheets, int DefinedNames) InspectData(string path)
    {
        bool isXlsb = PackageIsXlsb(path);
        using var reader = OpenReader(path);
        string[] names = reader.GetSheetNames();
        var states = new Dictionary<string, string>(StringComparer.Ordinal);
        int definedNames = 0;
        var commentCounts = new Dictionary<string, (int Classic, int Threaded)>(StringComparer.Ordinal);
        using (IDisposable updater = isXlsb ? new XlsbUpdater(path) : (IDisposable)new XlsxUpdater(path))
        {
            if (updater is XlsxUpdater xlsxUpdater)
            {
                foreach (var (sheet, state) in xlsxUpdater.GetSheetStates())
                    states[sheet] = state;
                definedNames = xlsxUpdater.GetDefinedNames().Count;
                foreach (string sheet in names)
                {
                    commentCounts[sheet] = (xlsxUpdater.GetComments(sheet).Count,
                        xlsxUpdater.GetThreadedComments(sheet).Count);
                }
            }
            else if (updater is XlsbUpdater xlsbUpdater)
            {
                foreach (var (sheet, state) in xlsbUpdater.GetSheetStates())
                    states[sheet] = state;
                definedNames = xlsbUpdater.GetDefinedNames().Count;
                foreach (string sheet in names)
                {
                    commentCounts[sheet] = (xlsbUpdater.GetComments(sheet).Count,
                        xlsbUpdater.GetThreadedComments(sheet).Count);
                }
            }
        }

        var partBySheet = ResolveSheetParts(path, isXlsb);
        var sheets = new List<SheetInfo>();
        foreach (string name in names)
        {
            int maxRow = 0;
            int maxColumn = 0;
            foreach (object[] row in reader.GetRowsOfSheet(name))
            {
                maxRow++;
                maxColumn = Math.Max(maxColumn, row.Length);
            }
            Dictionary<string, int> counts = PartCounts(path, isXlsb,
                partBySheet.GetValueOrDefault(name));
            counts["comments"] = commentCounts.GetValueOrDefault(name).Classic;
            counts["threaded_comments"] = commentCounts.GetValueOrDefault(name).Threaded;
            sheets.Add(new SheetInfo
            {
                Name = name,
                State = states.GetValueOrDefault(name, "visible"),
                MaxRow = maxRow,
                MaxColumn = maxColumn,
                Counts = counts,
            });
        }
        return (sheets, definedNames);
    }

    private static Dictionary<string, string> ResolveSheetParts(string path, bool isXlsb)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        using var archive = ZipFile.OpenRead(path);
        if (isXlsb)
        {
            byte[]? relsBytes = ReadEntryOrNull(archive, "xl/_rels/workbook.bin.rels");
            Dictionary<string, string> rels = ParseRelationships(relsBytes, "xl");
            byte[] workbook = ReadEntryOrNull(archive, "xl/workbook.bin") ?? [];
            foreach (var record in ReadBiffRecords(workbook))
            {
                if (record.Id != 0x9C || record.Payload.Length < 12)
                    continue;
                int cursor = 8;
                string rid = ReadWideFrom(record.Payload, ref cursor);
                string name = ReadWideFrom(record.Payload, ref cursor);
                if (rels.TryGetValue(rid, out string? target))
                    result[name] = target;
            }
            return result;
        }

        Dictionary<string, string> workbookRels = ParseRelationships(
            ReadEntryOrNull(archive, "xl/_rels/workbook.xml.rels"), "xl");
        string workbookXml = ReadEntryTextOrEmpty(archive, "xl/workbook.xml");
        foreach (Match match in Regex.Matches(workbookXml,
            "<(?:[A-Za-z_][\\w.-]*:)?sheet\\b[^>]*>", RegexOptions.CultureInvariant))
        {
            string? name = MatchAttribute(match.Value, "name");
            string? rid = MatchAttribute(match.Value, "id");
            if (name is not null && rid is not null && workbookRels.TryGetValue(rid, out string? target))
                result[name] = target;
        }
        return result;
    }

    private static string? MatchAttribute(string tag, string localName)
    {
        foreach (Match match in Regex.Matches(tag, "([\\w:.-]+)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')",
            RegexOptions.CultureInvariant))
        {
            string attr = match.Groups[1].Value;
            string local = attr[(attr.LastIndexOf(':') + 1)..];
            if (string.Equals(local, localName, StringComparison.Ordinal))
                return match.Groups[2].Success ? match.Groups[2].Value : match.Groups[3].Value;
        }
        return null;
    }

    private static Dictionary<string, string> ParseRelationships(byte[]? bytes, string baseDirectory)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        if (bytes is null)
            return result;
        string xml = Encoding.UTF8.GetString(bytes);
        foreach (Match match in Regex.Matches(xml, "<Relationship\\b[^>]*>", RegexOptions.CultureInvariant))
        {
            string? id = MatchAttribute(match.Value, "Id");
            string? target = MatchAttribute(match.Value, "Target");
            if (id is not null && target is not null)
                result[id] = ResolveTarget(baseDirectory, target);
        }
        return result;
    }

    private static string ResolveTarget(string baseDirectory, string target)
    {
        if (target.StartsWith('/'))
            return NormalizePath(target[1..]);
        return NormalizePath(baseDirectory.Length == 0 ? target : $"{baseDirectory}/{target}");
    }

    private static string NormalizePath(string path)
    {
        var segments = new List<string>();
        foreach (string segment in path.Replace('\\', '/').Split('/'))
        {
            if (segment is "" or ".")
                continue;
            if (segment == "..")
            {
                if (segments.Count > 0)
                    segments.RemoveAt(segments.Count - 1);
                continue;
            }
            segments.Add(segment);
        }
        return string.Join("/", segments);
    }

    private static Dictionary<string, int> PartCounts(string path, bool isXlsb, string? sheetPart)
    {
        var counts = new Dictionary<string, int>(StringComparer.Ordinal)
        {
            ["tables"] = 0,
            ["pivots"] = 0,
            ["charts"] = 0,
            ["images"] = 0,
            ["comments"] = 0,
            ["threaded_comments"] = 0,
            ["data_validations"] = 0,
            ["conditional_formats"] = 0,
            ["merged_ranges"] = 0,
        };
        if (sheetPart is null)
            return counts;
        using var archive = ZipFile.OpenRead(path);
        string[] segments = sheetPart.Split('/');
        string relsPart = string.Join("/", segments[..^1]) + "/_rels/" + segments[^1] + ".rels";
        string relsXml = ReadEntryTextOrEmpty(archive, relsPart);
        foreach (Match match in Regex.Matches(relsXml, "<Relationship\\b[^>]*>", RegexOptions.CultureInvariant))
        {
            string type = MatchAttribute(match.Value, "Type") ?? string.Empty;
            string kind = type[(type.LastIndexOf('/') + 1)..];
            switch (kind)
            {
                case "table":
                    counts["tables"]++;
                    break;
                case "chart":
                    counts["charts"]++;
                    break;
                case "image":
                    counts["images"]++;
                    break;
                case "pivotTable":
                    counts["pivots"]++;
                    break;
            }
        }
        if (isXlsb)
        {
            byte[] sheetBytes = ReadEntryOrNull(archive, sheetPart) ?? [];
            foreach (var record in ReadBiffRecords(sheetBytes))
            {
                switch (record.Id)
                {
                    case 0xB0:
                        counts["merged_ranges"]++;
                        break;
                    case 0x40:
                        counts["data_validations"]++;
                        break;
                    case 0x1CF:
                        counts["conditional_formats"]++;
                        break;
                }
            }
        }
        else
        {
            string sheetXml = ReadEntryTextOrEmpty(archive, sheetPart);
            counts["merged_ranges"] = CountOccurrences(sheetXml, "<mergeCell ");
            counts["data_validations"] = CountOccurrences(sheetXml, "<dataValidation ");
            counts["conditional_formats"] = CountOccurrences(sheetXml, "<cfRule");
        }
        return counts;
    }

    private static int CountOccurrences(string text, string needle)
    {
        int count = 0;
        int index = 0;
        while ((index = text.IndexOf(needle, index, StringComparison.Ordinal)) >= 0)
        {
            count++;
            index += needle.Length;
        }
        return count;
    }

    private readonly record struct BiffRecord(int Id, byte[] Payload);

    private static List<BiffRecord> ReadBiffRecords(byte[] data)
    {
        var records = new List<BiffRecord>();
        int position = 0;
        while (position < data.Length)
        {
            int id = ReadVlq(data, ref position);
            int length = ReadVlq(data, ref position);
            if (length < 0 || position + length > data.Length)
                break;
            records.Add(new BiffRecord(id, data[position..(position + length)]));
            position += length;
        }
        return records;
    }

    private static int ReadVlq(byte[] data, ref int position)
    {
        int value = 0;
        int shift = 0;
        while (position < data.Length)
        {
            byte b = data[position++];
            value |= (b & 0x7F) << shift;
            if ((b & 0x80) == 0)
                return value;
            shift += 7;
        }
        return value;
    }

    private static string ReadWideFrom(byte[] payload, ref int cursor)
    {
        if (cursor + 4 > payload.Length)
            return string.Empty;
        uint count = BinaryPrimitivesReadUInt32(payload, cursor);
        cursor += 4;
        if (count == 0xFFFFFFFF)
            return string.Empty;
        string value = Encoding.Unicode.GetString(payload, cursor, (int)count * 2);
        cursor += (int)count * 2;
        return value;
    }

    private static uint BinaryPrimitivesReadUInt32(byte[] data, int offset)
        => System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset, 4));

    private static byte[]? ReadEntryOrNull(ZipArchive archive, string name)
    {
        ZipArchiveEntry? entry = archive.GetEntry(name);
        if (entry is null)
            return null;
        using var stream = entry.Open();
        using var memory = new MemoryStream();
        stream.CopyTo(memory);
        return memory.ToArray();
    }

    private static string ReadEntryTextOrEmpty(ZipArchive archive, string name)
    {
        byte[]? bytes = ReadEntryOrNull(archive, name);
        return bytes is null ? string.Empty : Encoding.UTF8.GetString(bytes);
    }

    private static int Inspect(string[] args, TextWriter stdout)
    {
        ParsedArgs parsed = ParseArgs(args, [], ["json"]);
        string path = parsed.RequirePositional(0, "workbook path");
        (List<SheetInfo> sheets, int definedNames) = InspectData(path);
        if (parsed.Has("json"))
        {
            var info = new Dictionary<string, object?>
            {
                ["path"] = path,
                ["format"] = FormatFromName(path),
                ["sheets"] = sheets.Select(sheet => SheetInfoJson(sheet)).ToList(),
                ["defined_names"] = definedNames,
            };
            WriteJson(stdout, info, indent: true);
            return 0;
        }
        stdout.WriteLine($"Path: {path}");
        stdout.WriteLine($"Format: {FormatFromName(path)}");
        stdout.WriteLine($"Sheets: {sheets.Count}");
        foreach (SheetInfo sheet in sheets)
        {
            string objects = string.Join(", ", sheet.Counts
                .Where(pair => pair.Key is "tables" or "pivots" or "charts" or "images" or "comments"
                    or "threaded_comments" or "data_validations" or "conditional_formats" or "merged_ranges")
                .Where(pair => pair.Value > 0)
                .Select(pair => $"{pair.Key}={pair.Value}"));
            string state = sheet.State == "visible" ? string.Empty : $", {sheet.State}";
            stdout.WriteLine($"  {sheet.Name} ({sheet.MaxRow}x{sheet.MaxColumn}{state})"
                + (objects.Length > 0 ? $": {objects}" : string.Empty));
        }
        if (definedNames > 0)
            stdout.WriteLine($"Defined names: {definedNames}");
        return 0;
    }

    private static Dictionary<string, object?> SheetInfoJson(SheetInfo sheet)
    {
        var result = new Dictionary<string, object?>
        {
            ["name"] = sheet.Name,
            ["state"] = sheet.State,
            ["max_row"] = sheet.MaxRow,
            ["max_column"] = sheet.MaxColumn,
        };
        foreach (var (key, value) in sheet.Counts)
            result[key] = value;
        return result;
    }

    private static int Sheets(string[] args, TextWriter stdout)
    {
        ParsedArgs parsed = ParseArgs(args, [], ["json"]);
        string path = parsed.RequirePositional(0, "workbook path");
        using var reader = OpenReader(path);
        string[] names = reader.GetSheetNames();
        if (parsed.Has("json"))
            WriteJson(stdout, names, indent: true);
        else
            stdout.WriteLine(string.Join("\n", names));
        return 0;
    }

    private static int Validate(string[] args, TextWriter stdout)
    {
        ParsedArgs parsed = ParseArgs(args, [], ["quick"]);
        string path = parsed.RequirePositional(0, "workbook path");
        using (var reader = OpenReader(path))
        {
            string[] names = reader.GetSheetNames();
            if (!parsed.Has("quick"))
            {
                foreach (string name in names)
                {
                    foreach (object[] _ in reader.GetRowsOfSheet(name))
                    {
                        // Enumerating every row parses the sheet payload.
                    }
                }
            }
            stdout.WriteLine($"OK: {path} ({names.Length} sheets, {names.Length} readable)");
            return 0;
        }
    }

    private static int ConvertWorkbook(string[] args, TextWriter stdout)
    {
        ParsedArgs parsed = ParseArgs(args, [], ["values-only"]);
        string source = parsed.RequirePositional(0, "source path");
        string destination = parsed.RequirePositional(1, "destination path");
        string extension = ExtensionOf(destination);
        if (!WorkbookExtensions.Contains(extension))
            throw new CliException($"unsupported destination extension '{extension}'; use one of {string.Join(", ", WorkbookExtensions)}");
        if (string.Equals(Path.GetFullPath(source), Path.GetFullPath(destination), StringComparison.OrdinalIgnoreCase))
            throw new CliException("source and destination are the same file");
        if (!parsed.Has("values-only"))
        {
            using var workbook = Workbook.Load(source);
            workbook.Save(destination);
            stdout.WriteLine($"Converted {source} -> {destination}");
            return 0;
        }

        using var reader = OpenReader(source);
        string[] names = reader.GetSheetNames();
        using (ExcelWriter writer = extension == ".xlsb" ? new XlsbWriter(destination) : new XlsxWriter(destination))
        {
            foreach (string name in names)
            {
                writer.AddSheet(name);
                object?[][] rows = reader.GetRowsOfSheet(name)
                    .Select(row => row.Cast<object?>().ToArray())
                    .ToArray();
                int width = rows.Length == 0 ? 0 : rows.Max(row => row.Length);
                for (int r = 0; r < rows.Length; r++)
                {
                    if (rows[r].Length < width)
                    {
                        var padded = new object?[width];
                        rows[r].CopyTo(padded, 0);
                        rows[r] = padded;
                    }
                }
                writer.WriteSheet(rows, headers: false);
            }
            // Disposing the path-based writer publishes the file.
        }
        stdout.WriteLine($"Converted {source} -> {destination} (values only)");
        return 0;
    }

    // ------------------------------------------------------------------ extract

    private static int Extract(string[] args, TextWriter stdout, TextWriter stderr)
    {
        ParsedArgs parsed = ParseArgs(args,
            ["sheet", "sheet-index", "format", "output", "limit"],
            ["header", "no-header", "formulas", "all-sheets"]);
        string path = parsed.RequirePositional(0, "workbook path");
        string format = parsed.Get("format") ?? "csv";
        if (format is not ("csv" or "jsonl" or "json"))
            throw new CliException($"unsupported format '{format}'; use csv, jsonl or json");
        int? limit = ParseOptionalInt(parsed.Get("limit"), "limit");
        if (limit is < 0)
            throw new CliException("--limit must be a non-negative integer");
        bool header = !parsed.Has("no-header");
        bool allSheets = parsed.Has("all-sheets");
        string? sheetOption = parsed.Get("sheet");
        int? sheetIndex = ParseOptionalInt(parsed.Get("sheet-index"), "sheet-index");
        if (allSheets && (sheetOption is not null || sheetIndex is not null))
            throw new CliException("--all-sheets cannot be combined with --sheet or --sheet-index");
        string? output = parsed.Get("output");
        if (allSheets && string.IsNullOrEmpty(output))
            throw new CliException("--all-sheets needs --output naming a directory");
        if (!string.IsNullOrEmpty(output) && output != "-"
            && !output.Contains("://", StringComparison.Ordinal) && !allSheets
            && string.Equals(Path.GetFullPath(output), Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase))
        {
            throw new CliException("output is the same file as the source");
        }

        using var reader = OpenReader(path);
        reader.ReturnFormulas = parsed.Has("formulas");
        string[] names = reader.GetSheetNames();
        // xlspy's reader crops trailing empty cells per row; the .NET reader
        // pads rows to the sheet width, so crop here (materializing the sheet
        // also gives empty rows the first row's width, as xlspy yields them).
        List<object[]> TrimmedRows(string sheet)
        {
            var rows = reader.GetRowsOfSheet(sheet)
                .Select(row =>
                {
                    int last = row.Length - 1;
                    while (last >= 0 && row[last] is null or DBNull)
                        last--;
                    return row[..(last + 1)];
                })
                .ToList();
            int referenceWidth = rows.Count > 0 ? rows[0].Length : 0;
            for (int i = 0; i < rows.Count; i++)
            {
                if (rows[i].Length < referenceWidth)
                {
                    var padded = new object[referenceWidth];
                    rows[i].CopyTo(padded, 0);
                    rows[i] = padded;
                }
            }
            return rows;
        }
        if (allSheets)
        {
            Directory.CreateDirectory(output!);
            var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int total = 0;
            foreach (string sheet in names)
            {
                string target = Path.Combine(output!, SheetFileName(sheet, format, taken));
                total += ExtractToFile(TrimmedRows(sheet), format, header, limit, target);
            }
            stderr.WriteLine($"Extracted {total} rows from {path} ({names.Length} sheets)");
            return 0;
        }

        string selected = ResolveSheet(names, sheetOption, sheetIndex);
        List<object[]> rows = TrimmedRows(selected);
        int written;
        if (string.IsNullOrEmpty(output) || output == "-")
        {
            written = ExtractRows(rows, format, header, limit, stdout);
        }
        else
        {
            written = ExtractToFile(rows, format, header, limit, output);
        }
        stderr.WriteLine($"Extracted {written} rows from {path} ({selected})");
        return 0;
    }

    private static string SheetFileName(string name, string extension, HashSet<string> taken)
    {
        string stem = Regex.Replace(name, "[<>:\"/\\\\|?*\\u0000-\\u001f]", "_").Trim().TrimEnd('.');
        if (stem.Length == 0)
            stem = "sheet";
        string candidate = $"{stem}.{extension}";
        int counter = 2;
        while (!taken.Add(candidate))
        {
            candidate = $"{stem}_{counter}.{extension}";
            counter++;
        }
        return candidate;
    }

    private static int ExtractToFile(IEnumerable<object[]> rows, string format, bool header, int? limit, string output)
    {
        string directory = Path.GetDirectoryName(Path.GetFullPath(output))!;
        Directory.CreateDirectory(directory);
        string tempPath = Path.Combine(directory, ".sst-" + Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            int written;
            using (var writer = new StreamWriter(tempPath, false, new UTF8Encoding(false)))
                written = ExtractRows(rows, format, header, limit, writer);
            File.Move(tempPath, output, overwrite: true);
            return written;
        }
        catch
        {
            try { File.Delete(tempPath); } catch (IOException) { }
            throw;
        }
    }

    private static int ExtractRows(
        IEnumerable<object[]> rows, string format, bool header, int? limit, TextWriter stream)
    {
        int written = 0;
        if (format == "csv")
        {
            bool first = true;
            foreach (object[] row in rows)
            {
                if (first && header)
                {
                    WriteCsvRow(stream, row);
                    first = false;
                    continue;
                }
                first = false;
                if (limit is { } max && written >= max)
                    break;
                WriteCsvRow(stream, row);
                written++;
            }
            return written;
        }

        if (format == "json")
            stream.Write("[");
        List<string>? keys = null;
        bool firstItem = true;
        using IEnumerator<object[]> enumerator = rows.GetEnumerator();
        if (header && enumerator.MoveNext())
            keys = HeaderKeys(enumerator.Current);
        while (true)
        {
            if (enumerator.MoveNext())
            {
                if (limit is { } max && written >= max)
                    break;
                object item = keys is not null
                    ? (object)RowObject(keys, enumerator.Current)
                    : enumerator.Current.Select(JsonValue).ToArray();
                string json = JsonSerializer.Serialize(item);
                if (format == "jsonl")
                {
                    stream.Write(json);
                    stream.Write("\n");
                }
                else
                {
                    stream.Write(firstItem ? string.Empty : ",");
                    stream.Write(json);
                    firstItem = false;
                }
                written++;
            }
            else
            {
                break;
            }
        }
        if (format == "json")
            stream.Write("]\n");
        return written;
    }

    private static void WriteCsvRow(TextWriter stream, object[] row)
    {
        for (int i = 0; i < row.Length; i++)
        {
            if (i > 0)
                stream.Write(',');
            stream.Write(EscapeCsvField(CsvText(row[i])));
        }
        stream.Write("\r\n");
    }

    private static string EscapeCsvField(string value)
    {
        if (value.Contains(',') || value.Contains('"') || value.Contains('\n') || value.Contains('\r'))
            return "\"" + value.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
        return value;
    }

    private static List<string> HeaderKeys(object[] firstRow)
    {
        var keys = new List<string>(firstRow.Length);
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (int i = 0; i < firstRow.Length; i++)
        {
            string key = firstRow[i] is null ? string.Empty : Convert.ToString(JsonValue(firstRow[i]), CultureInfo.InvariantCulture) ?? string.Empty;
            if (key.Length == 0)
                key = $"column_{i}";
            if (!seen.Add(key))
                throw new CliException($"duplicate or empty header '{key}' at column {i + 1}; use --no-header");
            keys.Add(key);
        }
        return keys;
    }

    private static Dictionary<string, object?> RowObject(List<string> keys, object[] row)
    {
        var result = new Dictionary<string, object?>(StringComparer.Ordinal);
        int width = Math.Max(keys.Count, row.Length);
        for (int i = 0; i < width; i++)
        {
            string key = i < keys.Count ? keys[i] : $"column_{i}";
            result[key] = i < row.Length ? JsonValue(row[i]) : null;
        }
        return result;
    }

    // ------------------------------------------------------------------ replace

    private static int Replace(string[] args, TextWriter stderr)
    {
        ParsedArgs parsed = ParseArgs(args,
            ["sheet", "sheet-index", "from", "format", "delimiter", "output"],
            ["header", "no-header", "coerce", "in-place"]);
        string path = parsed.RequirePositional(0, "workbook path");
        if (path.Contains("://", StringComparison.Ordinal))
            throw new CliException("replace needs a local workbook path");
        bool inPlace = parsed.Has("in-place");
        string? output = parsed.Get("output");
        if (inPlace && output is not null)
            throw new CliException("give either --in-place or --output, not both");
        if (!inPlace && output is null)
            throw new CliException("give --in-place or --output");
        string? destination = inPlace ? null : output;
        if (destination is not null
            && string.Equals(Path.GetFullPath(destination), Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase))
        {
            throw new CliException("output is the same file as the source; use --in-place");
        }
        string delimiterText = parsed.Get("delimiter") ?? ",";
        if (delimiterText.Length != 1)
            throw new CliException("--delimiter must be a single character");
        char delimiter = delimiterText[0];
        string input = parsed.Get("from") ?? throw new UsageException("option --from is required");
        string format = parsed.Get("format") ?? ExtensionOf(input).TrimStart('.');
        if (format is not ("csv" or "jsonl" or "json"))
            throw new CliException($"unsupported input format '{format}'; use csv, jsonl or json");
        bool header = !parsed.Has("no-header");
        bool coerce = parsed.Has("coerce");

        bool isXlsb = PackageIsXlsb(path);
        string sheet;
        using (var reader = OpenReader(path))
            sheet = ResolveSheet(reader.GetSheetNames(), parsed.Get("sheet"),
                ParseOptionalInt(parsed.Get("sheet-index"), "sheet-index"));

        List<object?[]> rows = ReadInputRows(input, format, header, coerce, delimiter);
        using (IDisposable updater = isXlsb ? new XlsbUpdater(path) : (IDisposable)new XlsxUpdater(path))
        {
            if (updater is XlsxUpdater xlsxUpdater)
            {
                xlsxUpdater.ReplaceSheetData(sheet, rows);
                xlsxUpdater.Save(destination);
            }
            else if (updater is XlsbUpdater xlsbUpdater)
            {
                xlsbUpdater.ReplaceSheetData(sheet, rows);
                xlsbUpdater.Save(destination);
            }
        }
        stderr.WriteLine($"Replaced {sheet} in {path} with {rows.Count} rows from {input}");
        return 0;
    }

    private static List<object?[]> ReadInputRows(string input, string format, bool header, bool coerce, char delimiter)
    {
        string text = File.ReadAllText(input);
        var rows = new List<object?[]>();
        List<string>? keys = null;
        void AddRow(IReadOnlyList<object?> values, bool isHeader)
        {
            List<object?> converted = values.ToList();
            if (coerce && !isHeader)
            {
                for (int i = 0; i < converted.Count; i++)
                    converted[i] = CoerceCell(converted[i]);
            }
            rows.Add(converted.ToArray());
        }
        void AddJsonItem(JsonElement item)
        {
            if (item.ValueKind == JsonValueKind.Object)
            {
                var names = item.EnumerateObject().Select(property => property.Name).ToList();
                if (keys is null && header)
                {
                    keys = names;
                    AddRow(names.Cast<object?>().ToList(), isHeader: true);
                }
                List<string> useKeys = keys ?? names;
                AddRow(useKeys.Select(key =>
                    item.TryGetProperty(key, out JsonElement value) ? JsonToClr(value) : null).ToList(),
                    isHeader: false);
            }
            else if (item.ValueKind == JsonValueKind.Array)
            {
                AddRow(item.EnumerateArray().Select(JsonToClr).ToList(), isHeader: false);
            }
            else
            {
                AddRow([JsonToClr(item)], isHeader: false);
            }
        }

        switch (format)
        {
            case "csv":
            {
                List<List<string>> csvRows = ParseCsv(text, delimiter);
                for (int i = 0; i < csvRows.Count; i++)
                    AddRow(csvRows[i].Cast<object?>().ToList(), header && i == 0);
                break;
            }
            case "jsonl":
                foreach (string line in text.Split('\n'))
                {
                    if (string.IsNullOrWhiteSpace(line))
                        continue;
                    using JsonDocument document = JsonDocument.Parse(line);
                    AddJsonItem(document.RootElement);
                }
                break;
            default:
            {
                using JsonDocument document = JsonDocument.Parse(text);
                JsonElement root = document.RootElement;
                if (root.ValueKind == JsonValueKind.Array)
                {
                    foreach (JsonElement item in root.EnumerateArray())
                        AddJsonItem(item);
                }
                else
                {
                    AddJsonItem(root);
                }
                break;
            }
        }
        return rows;
    }

    private static object? JsonToClr(JsonElement value)
    {
        return value.ValueKind switch
        {
            JsonValueKind.Null => null,
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            JsonValueKind.String => value.GetString(),
            JsonValueKind.Number => value.TryGetInt64(out long integer)
                ? (object)integer
                : value.GetDouble(),
            _ => value.ToString(),
        };
    }

    private static readonly Regex IntPattern = new(@"\A-?\d+\z", RegexOptions.CultureInvariant);
    private static readonly Regex FloatPattern = new(@"\A-?(?:\d+\.\d*|\.\d+|\d+)(?:[eE][+-]?\d+)?\z", RegexOptions.CultureInvariant);

    private static object? CoerceCell(object? value)
    {
        if (value is not string text)
            return value;
        if (text.Length == 0)
            return null;
        string folded = text.ToLowerInvariant();
        if (folded is "true" or "false")
            return folded == "true";
        if (IntPattern.IsMatch(text) && long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long integer))
            return integer;
        if (FloatPattern.IsMatch(text) && (text.Contains('.') || folded.Contains('e'))
            && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
        {
            return number;
        }
        if (Regex.IsMatch(text, @"\A\d{4}-\d{2}-\d{2}\z")
            && DateTime.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date))
        {
            return date;
        }
        if (Regex.IsMatch(text, @"\A\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}.*")
            && DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime timestamp))
        {
            return timestamp;
        }
        return text;
    }

    private static List<List<string>> ParseCsv(string text, char delimiter)
    {
        var rows = new List<List<string>>();
        var field = new StringBuilder();
        var row = new List<string>();
        bool inQuotes = false;
        int i = 0;
        void EndField()
        {
            row.Add(field.ToString());
            field.Clear();
        }
        void EndRow()
        {
            EndField();
            rows.Add(row);
            row = [];
        }
        while (i < text.Length)
        {
            char c = text[i];
            if (inQuotes)
            {
                if (c == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"')
                    {
                        field.Append('"');
                        i += 2;
                    }
                    else
                    {
                        inQuotes = false;
                        i++;
                    }
                }
                else
                {
                    field.Append(c);
                    i++;
                }
                continue;
            }
            if (c == '"' && field.Length == 0)
            {
                inQuotes = true;
                i++;
            }
            else if (c == delimiter)
            {
                EndField();
                i++;
            }
            else if (c == '\r' || c == '\n')
            {
                EndRow();
                if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
                    i++;
                i++;
            }
            else
            {
                field.Append(c);
                i++;
            }
        }
        if (field.Length > 0 || row.Count > 0)
            EndRow();
        return rows;
    }

    // ------------------------------------------------------------------ diff

    private static bool CellsEqual(object? left, object? right)
    {
        if (left is null or DBNull || right is null or DBNull)
            return left is null or DBNull && right is null or DBNull;
        if (left is bool || right is bool)
            return left is bool lb && right is bool rb && lb == rb;
        if (IsNumber(left) && IsNumber(right))
        {
            double l = Convert.ToDouble(left, CultureInfo.InvariantCulture);
            double r = Convert.ToDouble(right, CultureInfo.InvariantCulture);
            return (double.IsNaN(l) && double.IsNaN(r)) || l.Equals(r);
        }
        return string.Equals(
            Convert.ToString(left, CultureInfo.InvariantCulture),
            Convert.ToString(right, CultureInfo.InvariantCulture),
            StringComparison.Ordinal);
    }

    private static string ColumnLetters(int columnIndex)
    {
        var builder = new StringBuilder();
        int number = columnIndex + 1;
        while (number > 0)
        {
            builder.Insert(0, (char)('A' + (number - 1) % 26));
            number = (number - 1) / 26;
        }
        return builder.ToString();
    }

    private static bool IsNumber(object value)
        => value is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal;

    private static int Diff(string[] args, TextWriter stdout)
    {
        ParsedArgs parsed = ParseArgs(args, ["sheet", "max-diffs"], ["json"]);
        string leftPath = parsed.RequirePositional(0, "left workbook path");
        string rightPath = parsed.RequirePositional(1, "right workbook path");
        int maxDiffs = ParseOptionalInt(parsed.Get("max-diffs"), "max-diffs") ?? 100;
        if (maxDiffs < 0)
            throw new CliException("--max-diffs must be a non-negative integer");

        using var leftReader = OpenReader(leftPath);
        using var rightReader = OpenReader(rightPath);
        string[] leftNames = leftReader.GetSheetNames();
        string[] rightNames = rightReader.GetSheetNames();
        List<string> sheets;
        if (parsed.Get("sheet") is { } onlySheet)
            sheets = [onlySheet];
        else
            sheets = [.. leftNames, .. rightNames.Where(name => !leftNames.Contains(name, StringComparer.Ordinal))];

        var shown = new List<Dictionary<string, object?>>();
        int total = 0;
        foreach (string sheet in sheets)
        {
            bool inLeft = leftNames.Contains(sheet, StringComparer.Ordinal);
            bool inRight = rightNames.Contains(sheet, StringComparer.Ordinal);
            if (inLeft != inRight)
            {
                total++;
                if (shown.Count < maxDiffs)
                {
                    shown.Add(new Dictionary<string, object?>
                    {
                        ["sheet"] = sheet,
                        ["cell"] = null,
                        ["left"] = inLeft ? "present" : "missing",
                        ["right"] = inRight ? "present" : "missing",
                    });
                }
                continue;
            }
            if (!inLeft)
                continue;
            total += DiffRows(
                leftReader.GetRowsOfSheet(sheet),
                rightReader.GetRowsOfSheet(sheet),
                sheet, maxDiffs, shown);
        }

        if (parsed.Has("json"))
        {
            WriteJson(stdout, new Dictionary<string, object?>
            {
                ["differences"] = total,
                ["shown"] = shown,
            }, indent: true);
        }
        else
        {
            foreach (Dictionary<string, object?> entry in shown)
            {
                if (entry["cell"] is null)
                    stdout.WriteLine($"{entry["sheet"]}: sheet {entry["left"]} in left, {entry["right"]} in right");
                else
                    stdout.WriteLine($"{entry["sheet"]}!{entry["cell"]}: {Repr(entry["left"])} != {Repr(entry["right"])}");
            }
            if (total > shown.Count)
                stdout.WriteLine($"... and {total - shown.Count} more differences");
            stdout.WriteLine($"{total} difference(s) between {leftPath} and {rightPath}");
        }
        return total > 0 ? 1 : 0;
    }

    private static int DiffRows(
        IEnumerable<object[]> leftRows,
        IEnumerable<object[]> rightRows,
        string sheet,
        int maxDiffs,
        List<Dictionary<string, object?>> shown)
    {
        int total = 0;
        using IEnumerator<object[]> left = leftRows.GetEnumerator();
        using IEnumerator<object[]> right = rightRows.GetEnumerator();
        int rowIndex = 0;
        while (true)
        {
            bool hasLeft = left.MoveNext();
            bool hasRight = right.MoveNext();
            if (!hasLeft && !hasRight)
                break;
            object[] leftRow = hasLeft ? left.Current : [];
            object[] rightRow = hasRight ? right.Current : [];
            int width = Math.Max(leftRow.Length, rightRow.Length);
            for (int column = 0; column < width; column++)
            {
                object? leftValue = column < leftRow.Length ? leftRow[column] : null;
                object? rightValue = column < rightRow.Length ? rightRow[column] : null;
                if (CellsEqual(leftValue, rightValue))
                    continue;
                total++;
                if (shown.Count < maxDiffs)
                {
                    shown.Add(new Dictionary<string, object?>
                    {
                        ["sheet"] = sheet,
                        ["cell"] = ColumnLetters(column)
                            + (rowIndex + 1).ToString(CultureInfo.InvariantCulture),
                        ["left"] = JsonValue(leftValue),
                        ["right"] = JsonValue(rightValue),
                    });
                }
            }
            rowIndex++;
        }
        return total;
    }
}
