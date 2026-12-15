namespace SpreadSheetTasks;

/// <summary>
/// Base class for exceptions raised deliberately by SpreadSheetTasks.
/// Catching this type catches every spreadsheet-specific failure the library
/// raises on purpose; argument validation still uses the standard
/// <see cref="ArgumentException"/> family.
/// </summary>
public class SpreadSheetTasksException : Exception
{
    public SpreadSheetTasksException(string message) : base(message) { }
    public SpreadSheetTasksException(string message, Exception innerException) : base(message, innerException) { }
}

/// <summary>
/// The input is not a readable Excel package, or a package part cannot be
/// decoded.
/// </summary>
public class InvalidFileException : SpreadSheetTasksException
{
    public InvalidFileException(string message) : base(message) { }
    public InvalidFileException(string message, Exception innerException) : base(message, innerException) { }
}

/// <summary>
/// The workbook, or the requested operation, uses a feature this library does
/// not implement yet for the selected format. Raised before anything is
/// written, so a refused call never produces a partial file.
/// </summary>
public class UnsupportedFeatureException : SpreadSheetTasksException
{
    public UnsupportedFeatureException(string message) : base(message) { }
    public UnsupportedFeatureException(string message, Exception innerException) : base(message, innerException) { }
}
