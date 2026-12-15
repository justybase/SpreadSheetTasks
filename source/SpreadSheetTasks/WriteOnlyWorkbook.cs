namespace SpreadSheetTasks;

/// <summary>
/// A write-only workbook (the <c>Workbook(write_only=True)</c> analogue):
/// worksheets are built by appending rows and nothing is read back.
/// Appended rows are buffered in memory and streamed through the format
/// writers on <see cref="Save"/>; disposing without saving discards them
/// and writes no file. Cell values are the writers' usual scalars,
/// <see cref="Formula"/>s and <see cref="StyledCell"/>s.
/// </summary>
public sealed class WriteOnlyWorkbook : IDisposable
{
    private readonly string _path;
    private readonly bool _isXlsb;
    private readonly List<WriteOnlyWorksheet> _sheets = [];
    private bool _saved;
    private bool _disposed;

    private WriteOnlyWorkbook(string path, bool isXlsb)
    {
        _path = path;
        _isXlsb = isXlsb;
    }

    /// <summary>Creates a write-only workbook writing to <paramref name="path"/> (.xlsx, .xlsm or .xlsb) on save.</summary>
    public static WriteOnlyWorkbook Create(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string extension = Path.GetExtension(path);
        bool isXlsb = string.Equals(extension, ".xlsb", StringComparison.OrdinalIgnoreCase);
        bool isXlsxLike = string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)
            || string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase);
        if (!isXlsb && !isXlsxLike)
        {
            throw new ArgumentException(
                $"Unsupported workbook extension '{extension}'; expected '.xlsx', '.xlsm' or '.xlsb'.", nameof(path));
        }
        return new WriteOnlyWorkbook(Path.GetFullPath(path), isXlsb);
    }

    /// <summary>Worksheets added so far, in order.</summary>
    public IReadOnlyList<WriteOnlyWorksheet> Sheets
    {
        get
        {
            ThrowIfDisposed();
            return _sheets;
        }
    }

    /// <summary>Adds a worksheet with the given name and returns it for appending rows.</summary>
    public WriteOnlyWorksheet AddSheet(string name)
    {
        ThrowIfDisposed();
        Workbook.ValidateSheetName(name);
        if (_sheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"A worksheet named '{name}' already exists.", nameof(name));
        var sheet = new WriteOnlyWorksheet(name);
        _sheets.Add(sheet);
        return sheet;
    }

    /// <summary>Writes all buffered sheets through the streaming writers and publishes the file.</summary>
    public void Save()
    {
        ThrowIfDisposed();
        if (_sheets.Count == 0)
            throw new InvalidOperationException("A workbook must contain at least one worksheet before it can be saved.");
        using (ExcelWriter writer = _isXlsb ? new XlsbWriter(_path) : new XlsxWriter(_path))
        {
            foreach (WriteOnlyWorksheet sheet in _sheets)
            {
                writer.AddSheet(sheet.Name);
                writer.WriteSheet(sheet.BufferedRows(), headers: false);
            }
        }
        _saved = true;
    }

    public void Dispose()
    {
        _disposed = true;
        GC.SuppressFinalize(this);
    }

    private void ThrowIfDisposed() => ObjectDisposedException.ThrowIf(_disposed, this);
}

/// <summary>
/// One worksheet of a <see cref="WriteOnlyWorkbook"/>: rows are appended
/// one at a time and buffered until the workbook is saved.
/// </summary>
public sealed class WriteOnlyWorksheet
{
    private readonly List<object?[]> _rows = [];

    internal WriteOnlyWorksheet(string name) => Name = name;

    public string Name { get; }

    /// <summary>Number of rows appended so far.</summary>
    public int RowCount => _rows.Count;

    /// <summary>
    /// Appends one row and returns its 1-based row number.
    /// Values may be scalars, <see cref="Formula"/>s or <see cref="StyledCell"/>s.
    /// </summary>
    public int Append(IEnumerable<object?> row)
    {
        ArgumentNullException.ThrowIfNull(row);
        _rows.Add(row.ToArray());
        return _rows.Count;
    }

    internal object?[][] BufferedRows() => _rows.ToArray();
}
