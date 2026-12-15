using System.Globalization;

namespace SpreadSheetTasks;

/// <summary>
/// An editable in-memory workbook model (the <c>load_workbook</c> analogue):
/// values are loaded per worksheet and edited by A1 coordinate; saving
/// applies only the changed cells through the format updaters, preserving
/// styles, objects and untouched sheets. Remote (http/https) workbooks load
/// read-only and cannot be saved.
/// </summary>
public sealed class Workbook : IDisposable
{
    private string? _sourcePath;
    private bool _isXlsb;
    private bool _isNew;
    private readonly List<Worksheet> _sheets;
    private List<string> _originalSheetOrder;
    private bool _disposed;

    private Workbook(string? sourcePath, bool isXlsb, List<Worksheet> sheets, bool isNew = false)
    {
        _sourcePath = sourcePath;
        _isXlsb = isXlsb;
        _sheets = sheets;
        _isNew = isNew;
        _originalSheetOrder = isNew ? [] : sheets.Select(sheet => sheet.Name).ToList();
    }

    /// <summary>
    /// Creates an empty, unsaved workbook. Add worksheets with
    /// <see cref="AddSheet"/> and persist with <c>Save(path)</c> (.xlsx, .xlsm or .xlsb).
    /// </summary>
    public static Workbook Create() => new(null, false, [], isNew: true);

    /// <summary>Loads a workbook (XLSX, XLSM or XLSB; http/https URIs read-only) into memory.</summary>
    public static Workbook Load(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        bool remote = path.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
            || path.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

        bool isXlsb;
        var sheets = new List<Worksheet>();
        using (var reader = new XlsxOrXlsbReadOrEdit())
        {
            reader.Open(path);
            isXlsb = reader.IsXlsbMode;
            foreach (string sheetName in reader.GetSheetNames())
            {
                reader.ActualSheetName = sheetName;
                var cells = new Dictionary<(int Row, int Column), object?>();
                while (reader.Read())
                {
                    int row = reader.AbsoluteRowIndex;
                    if (row < 0)
                        continue;
                    int baseColumn = Math.Max(0, reader.AbsoluteColumnBase);
                    var values = new object[reader.FieldCount];
                    reader.GetValues(values);
                    for (int i = 0; i < values.Length; i++)
                    {
                        object? value = values[i] is DBNull ? null : values[i];
                        if (value is not null)
                            cells[(row, baseColumn + i)] = value;
                    }
                }
                sheets.Add(new Worksheet(sheetName, cells));
            }
        }
        return new Workbook(remote ? null : Path.GetFullPath(path), isXlsb, sheets);
    }

    /// <summary>Worksheets in workbook order.</summary>
    public IReadOnlyList<Worksheet> Sheets
    {
        get
        {
            ThrowIfDisposed();
            return _sheets;
        }
    }

    /// <summary>Worksheet by name (case-insensitive fallback); throws <see cref="KeyNotFoundException"/> when absent.</summary>
    public Worksheet this[string name]
    {
        get
        {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(name);
            Worksheet? exact = _sheets.FirstOrDefault(sheet =>
                string.Equals(sheet.Name, name, StringComparison.Ordinal));
            if (exact is not null)
                return exact;
            Worksheet? insensitive = _sheets.FirstOrDefault(sheet =>
                string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));
            return insensitive ?? throw new KeyNotFoundException($"Worksheet not found: {name}");
        }
    }

    /// <summary>Worksheet by zero-based index.</summary>
    public Worksheet this[int index]
    {
        get
        {
            ThrowIfDisposed();
            return _sheets[index];
        }
    }

    /// <summary>
    /// Adds a worksheet with the given name (optionally at a zero-based
    /// position) and returns it. The sheet is created in the file on save.
    /// </summary>
    public Worksheet AddSheet(string name, int? index = null)
    {
        ThrowIfDisposed();
        ValidateSheetName(name);
        if (_sheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"A worksheet named '{name}' already exists.", nameof(name));
        var sheet = new Worksheet(name);
        int position = index is null ? _sheets.Count : Math.Clamp(index.Value, 0, _sheets.Count);
        _sheets.Insert(position, sheet);
        return sheet;
    }

    /// <summary>Removes a worksheet from the model (and from the file on save).</summary>
    public void RemoveSheet(string name)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(name);
        Worksheet sheet = this[name];
        if (_sheets.Count == 1)
            throw new InvalidOperationException("A workbook must keep at least one worksheet.");
        _sheets.Remove(sheet);
    }

    /// <summary>Removes a worksheet from the model (and from the file on save).</summary>
    public void RemoveSheet(Worksheet sheet)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheet);
        if (_sheets.Count == 1)
            throw new InvalidOperationException("A workbook must keep at least one worksheet.");
        if (!_sheets.Remove(sheet))
            throw new ArgumentException("The worksheet does not belong to this workbook.", nameof(sheet));
    }

    /// <summary>
    /// Renames a worksheet; formulas and defined names referencing the old
    /// name are rewritten by the updater on save.
    /// </summary>
    public void RenameSheet(string oldName, string newName)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(oldName);
        ValidateSheetName(newName);
        Worksheet sheet = this[oldName];
        if (_sheets.Any(other => !ReferenceEquals(other, sheet)
            && string.Equals(other.Name, newName, StringComparison.OrdinalIgnoreCase)))
        {
            throw new ArgumentException($"A worksheet named '{newName}' already exists.", nameof(newName));
        }
        sheet.Rename(newName);
    }

    /// <summary>Moves a worksheet to a zero-based position (applied on save).</summary>
    public void MoveSheet(Worksheet sheet, int newIndex)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(sheet);
        int oldIndex = _sheets.IndexOf(sheet);
        if (oldIndex < 0)
            throw new ArgumentException("The worksheet does not belong to this workbook.", nameof(sheet));
        int position = Math.Clamp(newIndex, 0, _sheets.Count - 1);
        _sheets.RemoveAt(oldIndex);
        _sheets.Insert(position, sheet);
    }

    /// <summary>
    /// Saves staged sheet operations (add/remove/rename/reorder) and changed
    /// cells through the format updater (everything else in the package is
    /// preserved). Without a path, the source file is overwritten through
    /// the updater's atomic publish. A workbook from <see cref="Create"/>
    /// requires a path and is written through the streaming writers.
    /// </summary>
    public void Save(string? path = null)
    {
        ThrowIfDisposed();
        if (_isNew)
        {
            SaveNew(path);
            return;
        }
        if (_sourcePath is null)
        {
            throw new NotSupportedException(
                "A workbook loaded from a remote (http/https) URI is read-only and cannot be saved.");
        }
        using IDisposable updater = _isXlsb
            ? new XlsbUpdater(_sourcePath)
            : (IDisposable)new XlsxUpdater(_sourcePath);
        if (updater is XlsxUpdater xlsxUpdater)
        {
            ApplySheetStructure(
                name => xlsxUpdater.RemoveSheet(name),
                (from, to) => xlsxUpdater.RenameSheet(from, to),
                (name, index) => xlsxUpdater.AddSheet(name, index),
                () => xlsxUpdater.GetSheetNames(),
                order => xlsxUpdater.ReorderSheets(order));
            foreach (Worksheet sheet in _sheets)
            {
                Dictionary<string, object?> changes = sheet.ChangedCells();
                if (changes.Count > 0)
                    xlsxUpdater.UpdateCells(sheet.Name, changes);
            }
            xlsxUpdater.Save(path);
        }
        else if (updater is XlsbUpdater xlsbUpdater)
        {
            ApplySheetStructure(
                name => xlsbUpdater.RemoveSheet(name),
                (from, to) => xlsbUpdater.RenameSheet(from, to),
                (name, index) => xlsbUpdater.AddSheet(name, index),
                () => xlsbUpdater.GetSheetNames(),
                order => xlsbUpdater.ReorderSheets(order));
            foreach (Worksheet sheet in _sheets)
            {
                Dictionary<string, object?> changes = sheet.ChangedCells();
                if (changes.Count > 0)
                    xlsbUpdater.UpdateCells(sheet.Name, changes);
            }
            xlsbUpdater.Save(path);
        }
        foreach (Worksheet sheet in _sheets)
            sheet.AcceptChanges();
        _originalSheetOrder = _sheets.Select(sheet => sheet.Name).ToList();
        if (path is not null)
        {
            // Saving to a path rebinds the model to the new file, so a later
            // Save() keeps editing the saved workbook instead of reverting
            // to the original source.
            _sourcePath = Path.GetFullPath(path);
        }
    }

    private void SaveNew(string? path)
    {
        if (path is null)
        {
            throw new InvalidOperationException(
                "A workbook created with Workbook.Create() has no source file; call Save(path) with a destination (.xlsx, .xlsm or .xlsb).");
        }
        if (_sheets.Count == 0)
            throw new InvalidOperationException("A workbook must contain at least one worksheet before it can be saved.");
        string fullPath = Path.GetFullPath(path);
        string extension = Path.GetExtension(fullPath);
        bool isXlsb = string.Equals(extension, ".xlsb", StringComparison.OrdinalIgnoreCase);
        bool isXlsxLike = string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)
            || string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase);
        if (!isXlsb && !isXlsxLike)
        {
            throw new ArgumentException(
                $"Unsupported workbook extension '{extension}'; expected '.xlsx', '.xlsm' or '.xlsb'.", nameof(path));
        }
        using (ExcelWriter writer = isXlsb ? new XlsbWriter(fullPath) : new XlsxWriter(fullPath))
        {
            foreach (Worksheet sheet in _sheets)
            {
                writer.AddSheet(sheet.Name);
                writer.WriteSheet(sheet.GetValues(), headers: false);
            }
        }
        _sourcePath = fullPath;
        _isXlsb = isXlsb;
        _isNew = false;
        foreach (Worksheet sheet in _sheets)
            sheet.AcceptChanges();
        _originalSheetOrder = _sheets.Select(sheet => sheet.Name).ToList();
    }

    /// <summary>
    /// Reconciles the updater's sheet list with the model's: removals first,
    /// then renames (two-phase through temporary names so swaps work),
    /// additions at their model positions, and a final reorder when needed.
    /// </summary>
    private void ApplySheetStructure(
        Action<string> removeSheet,
        Action<string, string> renameSheet,
        Func<string, int?, string> addSheet,
        Func<IReadOnlyList<string>> sheetNames,
        Action<IEnumerable<string>> reorderSheets)
    {
        foreach (string originalName in _originalSheetOrder)
        {
            if (!_sheets.Any(sheet => string.Equals(sheet.OriginalName, originalName, StringComparison.Ordinal)))
                removeSheet(originalName);
        }

        var renamed = _sheets.Where(sheet => sheet.OriginalName is not null
            && !string.Equals(sheet.OriginalName, sheet.Name, StringComparison.Ordinal)).ToList();
        if (renamed.Count > 0)
        {
            var taken = new HashSet<string>(
                _originalSheetOrder.Concat(_sheets.Select(sheet => sheet.Name)),
                StringComparer.OrdinalIgnoreCase);
            var temporaries = new List<string>(renamed.Count);
            for (int i = 0; i < renamed.Count; i++)
            {
                string temporary;
                int suffix = i;
                do
                {
                    temporary = $"__wb_tmp_{suffix}";
                    suffix += renamed.Count;
                }
                while (taken.Contains(temporary));
                taken.Add(temporary);
                temporaries.Add(temporary);
            }
            for (int i = 0; i < renamed.Count; i++)
                renameSheet(renamed[i].OriginalName!, temporaries[i]);
            for (int i = 0; i < renamed.Count; i++)
                renameSheet(temporaries[i], renamed[i].Name);
        }

        for (int i = 0; i < _sheets.Count; i++)
        {
            if (_sheets[i].OriginalName is null)
                _ = addSheet(_sheets[i].Name, i);
        }

        string[] wanted = _sheets.Select(sheet => sheet.Name).ToArray();
        if (!sheetNames().SequenceEqual(wanted, StringComparer.Ordinal))
            reorderSheets(wanted);
    }

    internal static void ValidateSheetName(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 31)
            throw new ArgumentException("Worksheet names cannot exceed 31 characters.", nameof(name));
        if (name.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0)
            throw new ArgumentException("Worksheet names cannot contain any of the characters [ ] : * ? / \\.", nameof(name));
    }

    public void Dispose()
    {
        _disposed = true;
    }

    private void ThrowIfDisposed() => ObjectDisposedException.ThrowIf(_disposed, this);
}

/// <summary>
/// One worksheet of a loaded <see cref="Workbook"/>: cell values keyed by
/// absolute zero-based row/column, edited through A1 references such as
/// <c>sheet["B2"]</c>. Values are the reader's native scalars (numbers,
/// strings, booleans, dates) or whatever a <see cref="Formula"/> the user
/// assigns; assigning null clears the cell on save.
/// </summary>
public sealed class Worksheet
{
    private readonly Dictionary<(int Row, int Column), object?> _cells;
    private readonly Dictionary<(int Row, int Column), object?> _original;

    internal Worksheet(string name, Dictionary<(int Row, int Column), object?> cells)
    {
        Name = name;
        OriginalName = name;
        _cells = new Dictionary<(int, int), object?>(cells);
        _original = new Dictionary<(int, int), object?>(cells);
    }

    internal Worksheet(string name)
    {
        Name = name;
        _cells = [];
        _original = [];
    }

    public string Name { get; internal set; }

    /// <summary>Name under which the sheet exists in the source file; null for a sheet added to the model.</summary>
    internal string? OriginalName { get; private set; }

    internal void Rename(string newName) => Name = newName;

    /// <summary>The cell at an A1 reference such as <c>"B2"</c>; null when empty. Setting null clears the cell.</summary>
    public object? this[string reference]
    {
        get => GetCell(reference);
        set => SetCell(reference, value);
    }

    /// <summary>Value at an A1 reference, or null when the cell is empty.</summary>
    public object? GetCell(string reference)
    {
        (int row, int column) = ParseCell(reference);
        return _cells.TryGetValue((row, column), out object? value) ? value : null;
    }

    /// <summary>Sets the cell at an A1 reference; null clears it.</summary>
    public void SetCell(string reference, object? value)
    {
        (int row, int column) = ParseCell(reference);
        if (value is null or DBNull)
            _cells.Remove((row, column));
        else
            _cells[(row, column)] = value;
    }

    /// <summary>One-based row index of the last row holding a value (1 for an empty sheet).</summary>
    public int MaxRow => _cells.Count == 0 ? 1 : _cells.Keys.Max(key => key.Row) + 1;

    /// <summary>One-based column index of the last column holding a value (1 for an empty sheet).</summary>
    public int MaxColumn => _cells.Count == 0 ? 1 : _cells.Keys.Max(key => key.Column) + 1;

    /// <summary>
    /// The sheet's values as a jagged array from A1 to the last used
    /// row/column, null-padded (empty for an empty sheet).
    /// </summary>
    public object?[][] GetValues()
    {
        if (_cells.Count == 0)
            return [];
        int maxRow = MaxRow;
        int maxColumn = MaxColumn;
        var rows = new object?[maxRow][];
        for (int r = 0; r < maxRow; r++)
        {
            var row = new object?[maxColumn];
            for (int c = 0; c < maxColumn; c++)
                row[c] = _cells.TryGetValue((r, c), out object? value) ? value : null;
            rows[r] = row;
        }
        return rows;
    }

    internal Dictionary<string, object?> ChangedCells()
    {
        var changes = new Dictionary<string, object?>(StringComparer.Ordinal);
        var keys = new HashSet<(int, int)>(_original.Keys);
        keys.UnionWith(_cells.Keys);
        foreach ((int row, int column) in keys)
        {
            object? before = _original.TryGetValue((row, column), out object? original) ? original : null;
            object? now = _cells.TryGetValue((row, column), out object? current) ? current : null;
            if (ValuesEqual(before, now))
                continue;
            string reference = UpdaterXmlUtils.ColumnToLetters(column)
                + (row + 1).ToString(CultureInfo.InvariantCulture);
            changes[reference] = now;
        }
        return changes;
    }

    internal void AcceptChanges()
    {
        _original.Clear();
        foreach (var (key, value) in _cells)
            _original[key] = value;
        OriginalName = Name;
    }

    private static bool ValuesEqual(object? left, object? right)
    {
        if (left is null or DBNull || right is null or DBNull)
            return left is null or DBNull && right is null or DBNull;
        if (left is bool || right is bool)
            return left is bool lb && right is bool rb && lb == rb;
        if (left.GetType() == right.GetType())
            return left.Equals(right);
        if ((left is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal)
            && (right is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal))
        {
            return Convert.ToDouble(left, CultureInfo.InvariantCulture)
                .Equals(Convert.ToDouble(right, CultureInfo.InvariantCulture));
        }
        return false;
    }

    private static (int Row, int Column) ParseCell(string reference)
    {
        ArgumentNullException.ThrowIfNull(reference);
        var bounds = A1Reference.ParseRangeBounds(reference);
        if (bounds.FirstRow != bounds.LastRow || bounds.FirstColumn != bounds.LastColumn)
            throw new ArgumentException($"expected a single cell reference, got '{reference}'", nameof(reference));
        return (bounds.FirstRow, bounds.FirstColumn);
    }
}
