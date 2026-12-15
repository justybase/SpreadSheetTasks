using System.Text;

namespace SpreadSheetTasks;

/// <summary>
/// A formula cell value. Wrap formula text in <see cref="Formula"/> so a plain
/// string that starts with <c>=</c> is never turned into a formula — exporting
/// untrusted text cannot inject one. The leading <c>=</c> is optional.
/// </summary>
/// <remarks>
/// <see cref="Value"/> is the cached result readers see until Excel recalculates
/// the workbook; without it the cell reads as empty in data-only readers
/// (XLSB stores a numeric zero cache in that case, like xlspy).
/// Supported by both the XLSX and XLSB writers; XLSB compiles the formula text
/// to BIFF12 tokens and refuses data-table formulas.
/// </remarks>
public class Formula
{
    public Formula(string text, object? value = null, string? arrayRef = null, string? spillRef = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        Text = text;
        Value = value;
        ArrayRef = arrayRef;
        SpillRef = spillRef;
        if (SpillRef is not null)
        {
            // Dynamic-array metadata (xl/metadata.xml) is not emitted yet.
            throw new UnsupportedFeatureException(
                "SpillRef (dynamic-array formulas) is not supported yet; use ArrayRef for a legacy CSE array formula.");
        }

        if (ArrayRef is not null)
            A1Reference.ParseRangeBounds(ArrayRef);
    }

    /// <summary>Formula text, with or without a leading <c>=</c>.</summary>
    public string Text { get; }

    /// <summary>Cached result written alongside the formula, or <c>null</c> for no cached value.</summary>
    public object? Value { get; }

    /// <summary>
    /// Legacy CSE array range (for example <c>"C2:C5"</c>). The formula cell must
    /// be the top-left cell of the range.
    /// </summary>
    public string? ArrayRef { get; }

    /// <summary>Dynamic-array (<c>spill</c>) range. Not supported yet; see remarks.</summary>
    public string? SpillRef { get; }
}

/// <summary>
/// A legacy CSE (array) formula over <paramref name="Ref"/>, placed at the
/// range's top-left cell. Equivalent to <c>new Formula(text, value, arrayRef: Ref)</c>.
/// </summary>
public sealed class ArrayFormula : Formula
{
    public ArrayFormula(string reference, string text, object? value = null)
        : base(text, value, arrayRef: reference)
    {
        Ref = reference;
    }

    /// <summary>The array range, for example <c>"C2:C5"</c>.</summary>
    public string Ref { get; }
}

/// <summary>
/// A What-If data-table formula (<c>{=TABLE(,B1)}</c>) anchored at the
/// top-left cell of <paramref name="Ref"/>. XLSX only.
/// </summary>
public sealed class DataTableFormula
{
    public DataTableFormula(string reference, bool ca = false, bool dt2D = false, bool dtr = false,
        string? r1 = null, string? r2 = null, bool del1 = false, bool del2 = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(reference);
        A1Reference.ParseRangeBounds(reference);
        Ref = reference;
        Ca = ca;
        Dt2D = dt2D;
        Dtr = dtr;
        R1 = r1;
        R2 = r2;
        Del1 = del1;
        Del2 = del2;
    }

    public string Ref { get; }
    public bool Ca { get; }
    public bool Dt2D { get; }
    public bool Dtr { get; }
    public string? R1 { get; }
    public string? R2 { get; }
    public bool Del1 { get; }
    public bool Del2 { get; }
}

/// <summary>Encodes user formula text into the form stored in worksheet XML.</summary>
internal static class FormulaTextEncoder
{
    // Functions introduced after Excel 2007. The file format stores them with
    // an "_xlfn." prefix; without it Excel shows #NAME?.
    private static readonly HashSet<string> FutureFunctions = new(StringComparer.OrdinalIgnoreCase)
    {
        "ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV",
        "BINOM.DIST", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR",
        "BYCOL", "BYROW", "CEILING.MATH", "CHOOSECOLS", "CHOOSEROWS", "CHISQ.DIST", "CHISQ.DIST.RT",
        "CHISQ.INV", "CHISQ.INV.RT", "COMBINA", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T", "COT",
        "COTH", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP", "ENCODEURL", "ESC", "EXPAND", "EXPON.DIST",
        "F.DIST", "F.DIST.RT", "F.INV", "F.INV.RT", "FILTER", "FLOOR.MATH", "FORECAST.LINEAR",
        "GAMMA", "GAMMALN.PRECISE", "GAUSS", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE",
        "IMCOSH", "IMCOT", "IMCSC", "IMCSCH", "IMSEC", "IMSECH", "IMSINH", "ISFORMULA", "ISOMITTED",
        "LAMBDA", "LET", "LOGNORM.DIST", "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS",
        "MUNIT", "NETWORKDAYS.INTL", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV",
        "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERMUTATIONA", "PHI",
        "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "REDUCE", "REGEXEXTRACT",
        "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH", "SEQUENCE", "SINGLE", "SORT",
        "SORTBY", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV",
        "T.INV.2T", "T.TEST", "TAKE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL",
        "TOROW", "UNIQUE", "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK", "WORKDAY.INTL", "WRAPCOLS",
        "WRAPROWS", "XLOOKUP", "XMATCH", "Z.TEST",
    };

    /// <summary>Returns the stored form: no leading <c>=</c>, future functions prefixed.</summary>
    public static string Encode(string text)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        string trimmed = text.Trim();
        if (trimmed.StartsWith('='))
            trimmed = trimmed[1..];
        if (trimmed.Length == 0)
            throw new ArgumentException("Formula text is empty.", nameof(text));
        Validate(trimmed);
        return Transform(trimmed, new HashSet<string>(StringComparer.OrdinalIgnoreCase));
    }

    private static void Validate(string text)
    {
        int depth = 0;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c == '"' || c == '\'')
            {
                i = SkipQuoted(text, i);
                if (i > text.Length)
                    throw new ArgumentException($"Formula '{text}' has an unterminated quoted string.", nameof(text));
                // SkipQuoted lands just past the closing quote; step back so the
                // loop increment does not skip a '(' or ')' right after it.
                i--;
                continue;
            }

            if (c == '(') depth++;
            else if (c == ')')
            {
                depth--;
                if (depth < 0)
                    throw new ArgumentException($"Formula '{text}' has unbalanced parentheses.", nameof(text));
            }
        }

        if (depth != 0)
            throw new ArgumentException($"Formula '{text}' has unbalanced parentheses.", nameof(text));
    }

    /// <summary>Index just past a quoted segment starting at <paramref name="start"/>, or Length+1 if unterminated.</summary>
    internal static int SkipQuoted(string text, int start)
    {
        char quote = text[start];
        int i = start + 1;
        while (i < text.Length)
        {
            if (text[i] == quote)
            {
                if (i + 1 < text.Length && text[i + 1] == quote)
                {
                    i += 2;
                    continue;
                }

                return i + 1;
            }

            i++;
        }

        return text.Length + 1;
    }

    private static string Transform(string text, HashSet<string> boundParameters)
    {
        var builder = new StringBuilder(text.Length + 16);
        int i = 0;
        while (i < text.Length)
        {
            char c = text[i];
            if (c == '"' || c == '\'')
            {
                int end = SkipQuoted(text, i);
                builder.Append(text, i, Math.Min(end, text.Length) - i);
                i = end;
                continue;
            }

            if (!char.IsLetter(c) && c != '_' && c != '\\')
            {
                builder.Append(c);
                i++;
                continue;
            }

            int start = i;
            while (i < text.Length && (char.IsLetterOrDigit(text[i]) || text[i] == '_' || text[i] == '.' || text[i] == '\\'))
                i++;
            string name = text[start..i];
            bool alreadyPrefixed = start >= 6 && text.AsSpan(start - 6, 6).Equals("_xlfn.".AsSpan(), StringComparison.OrdinalIgnoreCase)
                || start >= 6 && text.AsSpan(start - 6, 6).Equals("_xlpm.".AsSpan(), StringComparison.OrdinalIgnoreCase);

            bool followedByParen = i < text.Length && text[i] == '(';
            string upper = name.ToUpperInvariant();
            if (followedByParen && (upper is "LET" or "LAMBDA") && !alreadyPrefixed)
            {
                int close = FindMatchingClose(text, i);
                string inner = text[(i + 1)..close];
                List<string> args = SplitTopLevel(inner);
                builder.Append("_xlfn.").Append(name).Append('(');
                if (upper == "LET")
                {
                    var nested = new HashSet<string>(boundParameters, StringComparer.OrdinalIgnoreCase);
                    for (int a = 0; a + 1 < args.Count - 1; a += 2)
                    {
                        string paramName = args[a].Trim();
                        if (IsBareIdentifier(paramName))
                            nested.Add(paramName);
                    }

                    for (int a = 0; a < args.Count; a++)
                    {
                        if (a > 0) builder.Append(',');
                        bool isNameArg = a % 2 == 0 && a < args.Count - 1 && IsBareIdentifier(args[a].Trim());
                        if (isNameArg)
                            AppendPrefixedParameter(builder, args[a]);
                        else
                            builder.Append(Transform(args[a], nested));
                    }
                }
                else
                {
                    var nested = new HashSet<string>(boundParameters, StringComparer.OrdinalIgnoreCase);
                    int bodyIndex = args.Count - 1;
                    for (int a = 0; a < bodyIndex; a++)
                    {
                        string paramName = args[a].Trim();
                        if (IsBareIdentifier(paramName))
                            nested.Add(paramName);
                        else
                            break;
                    }

                    for (int a = 0; a < args.Count; a++)
                    {
                        if (a > 0) builder.Append(',');
                        bool isNameArg = a < bodyIndex && IsBareIdentifier(args[a].Trim());
                        if (isNameArg)
                            AppendPrefixedParameter(builder, args[a]);
                        else
                            builder.Append(Transform(args[a], nested));
                    }
                }

                builder.Append(')');
                i = close + 1;
                continue;
            }

            if (followedByParen && !alreadyPrefixed && FutureFunctions.Contains(name))
                builder.Append("_xlfn.");
            else if (!followedByParen && !alreadyPrefixed && boundParameters.Contains(name)
                && !IsCellReference(name)
                && (start == 0 || (text[start - 1] != '!' && text[start - 1] != '.')))
            {
                builder.Append("_xlpm.");
            }

            builder.Append(name);
        }

        return builder.ToString();
    }

    private static void AppendPrefixedParameter(StringBuilder builder, string rawArg)
    {
        int lead = 0;
        while (lead < rawArg.Length && char.IsWhiteSpace(rawArg[lead])) lead++;
        int trail = rawArg.Length;
        while (trail > lead && char.IsWhiteSpace(rawArg[trail - 1])) trail--;
        builder.Append(rawArg, 0, lead);
        builder.Append("_xlpm.");
        builder.Append(rawArg, lead, trail - lead);
        builder.Append(rawArg, trail, rawArg.Length - trail);
    }

    private static bool IsBareIdentifier(string value)
    {
        if (value.Length == 0 || !(char.IsLetter(value[0]) || value[0] == '_'))
            return false;
        foreach (char c in value)
        {
            if (!char.IsLetterOrDigit(c) && c != '_' && c != '.')
                return false;
        }

        return !IsCellReference(value);
    }

    internal static bool IsCellReference(string name)
    {
        int i = 0;
        int letters = 0;
        long column = 0;
        while (i < name.Length && char.IsAsciiLetter(name[i]))
        {
            column = column * 26 + (char.ToUpperInvariant(name[i]) - 'A' + 1);
            letters++;
            i++;
            if (column > 16_384) return false;
        }

        if (letters == 0 || letters > 3 || i >= name.Length || !char.IsAsciiDigit(name[i]))
            return false;
        long row = 0;
        while (i < name.Length && char.IsAsciiDigit(name[i]))
        {
            row = row * 10 + (name[i] - '0');
            i++;
        }

        return i == name.Length && row >= 1 && row <= 1_048_576;
    }

    private static int FindMatchingClose(string text, int openParen)
    {
        int depth = 0;
        for (int i = openParen; i < text.Length; i++)
        {
            char c = text[i];
            if (c == '"' || c == '\'')
            {
                i = SkipQuoted(text, i) - 1;
                continue;
            }

            if (c == '(') depth++;
            else if (c == ')')
            {
                depth--;
                if (depth == 0) return i;
            }
        }

        return text.Length;
    }

    private static List<string> SplitTopLevel(string text)
    {
        var parts = new List<string>();
        int depth = 0;
        int bracketDepth = 0;
        int start = 0;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c == '"' || c == '\'')
            {
                i = SkipQuoted(text, i) - 1;
                continue;
            }

            if (c == '(') depth++;
            else if (c == ')') depth--;
            else if (c == '[') bracketDepth++;
            else if (c == ']') bracketDepth--;
            else if (c == ',' && depth == 0 && bracketDepth == 0)
            {
                parts.Add(text[start..i]);
                start = i + 1;
            }
        }

        parts.Add(text[start..]);
        return parts;
    }
}

/// <summary>Shifts relative references in a stored formula by a row/column delta.</summary>
internal static class ReferenceShifter
{
    public static string Shift(string formulaWithoutEquals, int deltaRow, int deltaColumn)
    {
        if (deltaRow == 0 && deltaColumn == 0)
            return formulaWithoutEquals;
        var builder = new StringBuilder(formulaWithoutEquals.Length + 8);
        int i = 0;
        while (i < formulaWithoutEquals.Length)
        {
            char c = formulaWithoutEquals[i];
            if (c == '"' || c == '\'')
            {
                int end = FormulaTextEncoder.SkipQuoted(formulaWithoutEquals, i);
                builder.Append(formulaWithoutEquals, i, Math.Min(end, formulaWithoutEquals.Length) - i);
                i = end;
                continue;
            }

            if ((char.IsLetter(c) || c == '$') && PreviousIsOperandChar(formulaWithoutEquals, i) == false)
            {
                if (TryShiftCellOrColumnRef(formulaWithoutEquals, i, deltaRow, deltaColumn, builder, out int next))
                {
                    i = next;
                    continue;
                }
            }
            else if (char.IsDigit(c) && !PreviousIsOperandChar(formulaWithoutEquals, i))
            {
                if (TryShiftWholeRowRef(formulaWithoutEquals, i, deltaRow, builder, out int next))
                {
                    i = next;
                    continue;
                }
            }

            builder.Append(c);
            i++;
        }

        return builder.ToString();
    }

    private static bool PreviousIsOperandChar(string text, int i)
    {
        if (i == 0) return false;
        char prev = text[i - 1];
        // '!' ends a sheet prefix: a reference after it still shifts.
        return char.IsLetterOrDigit(prev) || prev == '_' || prev == '.' || prev == '$';
    }

    private static bool TryShiftCellOrColumnRef(string text, int start, int deltaRow, int deltaColumn, StringBuilder builder, out int next)
    {
        next = start;
        int i = start;
        bool columnAbsolute = text[i] == '$';
        if (columnAbsolute) i++;
        if (i >= text.Length || !char.IsAsciiLetter(text[i]))
            return false;
        int lettersStart = i;
        long column = 0;
        while (i < text.Length && char.IsAsciiLetter(text[i]))
        {
            column = column * 26 + (char.ToUpperInvariant(text[i]) - 'A' + 1);
            i++;
            if (column > 16_384 || i - lettersStart > 3)
                return false;
        }

        bool rowAbsolute = i < text.Length && text[i] == '$';
        int digitsStart = rowAbsolute ? i + 1 : i;
        int j = digitsStart;
        long row = 0;
        bool hasDigits = j < text.Length && char.IsAsciiDigit(text[j]);
        while (j < text.Length && char.IsAsciiDigit(text[j]))
        {
            row = row * 10 + (text[j] - '0');
            j++;
        }

        if (hasDigits)
        {
            if (row < 1 || row > 1_048_576)
                return false;
            if (j < text.Length && text[j] == '(')
                return false; // function name such as LOG10(
            if (j < text.Length && (char.IsLetterOrDigit(text[j]) || text[j] == '_'))
                return false; // longer identifier, not a reference

            long newColumn = columnAbsolute ? column : column + deltaColumn;
            long newRow = rowAbsolute ? row : row + deltaRow;
            if (newColumn < 1 || newColumn > 16_384 || newRow < 1 || newRow > 1_048_576)
                return false;
            if (columnAbsolute) builder.Append('$');
            builder.Append(UpdaterXmlUtils.ColumnToLetters((int)newColumn - 1));
            if (rowAbsolute) builder.Append('$');
            builder.Append(newRow.ToString(System.Globalization.CultureInfo.InvariantCulture));
            next = j;
            return true;
        }

        // Whole-column reference: letters (optionally $-prefixed) in a ':' pair.
        bool inColumnPair = (i < text.Length && text[i] == ':')
            || (start > 0 && text[start - 1] == ':') || (start > 1 && text[start - 1] == ':' && text[start - 2] == '$');
        if (inColumnPair)
        {
            long newColumn = columnAbsolute ? column : column + deltaColumn;
            if (newColumn < 1 || newColumn > 16_384)
                return false;
            if (columnAbsolute) builder.Append('$');
            builder.Append(UpdaterXmlUtils.ColumnToLetters((int)newColumn - 1));
            next = i;
            return true;
        }

        return false;
    }

    private static bool TryShiftWholeRowRef(string text, int start, int deltaRow, StringBuilder builder, out int next)
    {
        next = start;
        int i = start;
        long row = 0;
        while (i < text.Length && char.IsAsciiDigit(text[i]))
        {
            row = row * 10 + (text[i] - '0');
            i++;
        }

        // Whole-row refs appear as 1:1: the first number is followed by ':',
        // the second preceded by it. ($1:$1 is absolute and never reaches here:
        // the scanner treats a digit after '$' as an operand character.)
        bool inRowPair = (i < text.Length && text[i] == ':') || (start > 0 && text[start - 1] == ':');
        if (!inRowPair || row < 1 || row > 1_048_576)
            return false;
        long newRow = row + deltaRow;
        if (newRow < 1 || newRow > 1_048_576)
            return false;
        builder.Append(newRow.ToString(System.Globalization.CultureInfo.InvariantCulture));
        next = i;
        return true;
    }
}
