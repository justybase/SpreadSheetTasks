namespace SpreadSheetTasks;

/// <summary>
/// A hyperlink cell value for the XLSX writer. The cell displays
/// <see cref="Text"/> (defaulting to the target) and links to
/// <see cref="Target"/>.
/// </summary>
/// <remarks>
/// Allowed external targets are <c>http</c>, <c>https</c>, <c>mailto</c> and
/// <c>ftp</c> URLs; a target starting with <c>#</c> is an internal link to a
/// place in the workbook such as <c>#Sheet!B2</c>. Other schemes are refused
/// at construction. XLSB hyperlink records are not emitted yet — the XLSB
/// writer refuses <see cref="Hyperlink"/> values with
/// <see cref="UnsupportedFeatureException"/>.
/// </remarks>
public sealed class Hyperlink
{
    private static readonly HashSet<string> AllowedSchemes = new(StringComparer.OrdinalIgnoreCase)
    {
        "http", "https", "mailto", "ftp",
    };

    public Hyperlink(string target, string? text = null, string? tooltip = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(target);
        Target = target;
        Tooltip = tooltip;
        if (target.StartsWith('#'))
        {
            Location = target[1..];
            if (Location.Length == 0)
                throw new ArgumentException("Internal hyperlink target '#' has no location.", nameof(target));
            Text = text ?? Location;
        }
        else
        {
            int colon = target.IndexOf(':');
            string? scheme = colon > 0 ? target[..colon] : null;
            if (scheme is null || !AllowedSchemes.Contains(scheme))
            {
                throw new ArgumentException(
                    $"Hyperlink target '{target}' must be an http, https, mailto or ftp URL, or an internal '#Sheet!A1' location.",
                    nameof(target));
            }

            Text = text ?? target;
        }
    }

    /// <summary>Link target: an external URL or an internal <c>#Sheet!A1</c> location.</summary>
    public string Target { get; }

    /// <summary>Displayed cell text.</summary>
    public string Text { get; }

    /// <summary>Optional hover tooltip.</summary>
    public string? Tooltip { get; }

    /// <summary>Workbook-internal location (target without <c>#</c>), or <c>null</c> for external links.</summary>
    public string? Location { get; }

    public bool IsInternal => Location is not null;
}
