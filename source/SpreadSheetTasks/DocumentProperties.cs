namespace SpreadSheetTasks;

/// <summary>
/// Workbook document properties written to <c>docProps/core.xml</c>,
/// <c>docProps/app.xml</c> and (for <see cref="Custom"/>) <c>docProps/custom.xml</c> —
/// the metadata Excel shows under <i>File → Info</i> and <i>Properties →
/// Advanced Properties</i>. Assign to <see cref="ExcelWriter.DocumentProperties"/>;
/// validation runs at assignment, before anything is written.
/// </summary>
/// <remarks>
/// When no <see cref="DocumentProperties"/> is assigned, behaviour is unchanged:
/// the legacy <see cref="ExcelWriter.DocPropertyProgramName"/> alone produces
/// the minimal app/core parts it always has. Values here take precedence over
/// the legacy program name where both describe the same field.
/// </remarks>
public sealed class DocumentProperties
{
    public string? Title { get; init; }
    public string? Subject { get; init; }
    public string? Author { get; init; }
    public string? Manager { get; init; }
    public string? Company { get; init; }
    public string? Category { get; init; }
    public string? Keywords { get; init; }
    public string? Comments { get; init; }
    public string? Status { get; init; }

    /// <summary>Application name for <c>app.xml</c>; falls back to the legacy program name.</summary>
    public string? Application { get; init; }

    /// <summary>Creation time; a naive value is taken as UTC. Defaults to the save time.</summary>
    public DateTime? Created { get; init; }

    /// <summary>Modification time; defaults to <see cref="Created"/> (or the save time).</summary>
    public DateTime? Modified { get; init; }

    /// <summary>
    /// Custom properties shown under <i>Advanced Properties → Custom</i>.
    /// Supported value types: <see cref="string"/>, <see cref="bool"/>, integral
    /// types, <see cref="double"/>/<see cref="float"/>/<see cref="decimal"/>,
    /// <see cref="DateTime"/> and <see cref="DateTimeOffset"/>.
    /// </summary>
    public IReadOnlyDictionary<string, object?>? Custom { get; init; }

    internal void Validate()
    {
        if (Custom is null)
            return;
        foreach (var (name, value) in Custom)
        {
            if (string.IsNullOrWhiteSpace(name) || name != name.Trim())
                throw new ArgumentException($"Custom document property name '{name}' must not be empty or padded with whitespace.", nameof(Custom));
            foreach (char c in name)
            {
                if (char.IsControl(c) || "[]{}<>:;\"".IndexOf(c) >= 0)
                    throw new ArgumentException($"Custom document property name '{name}' contains character '{c}', which Excel does not allow in property names.", nameof(Custom));
            }

            switch (value)
            {
                case null:
                    throw new ArgumentException($"Custom document property '{name}' has a null value.", nameof(Custom));
                case string or bool or sbyte or byte or short or ushort or int or uint or long or ulong
                    or float or double or decimal or DateTime or DateTimeOffset:
                    break;
                default:
                    throw new ArgumentException(
                        $"Custom document property '{name}' has unsupported type '{value.GetType().Name}'; supported: string, bool, integers, double/float/decimal, DateTime.", nameof(Custom));
            }
        }
    }
}
