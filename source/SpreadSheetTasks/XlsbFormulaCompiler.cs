using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks;

internal sealed class XlsbCompileStats
{
    public int References { get; set; }
}

internal sealed record XlsbTableInfo(int Id, string Name, IReadOnlyList<string> Columns, string? SheetTitle);

/// <summary>
/// Workbook formula context for XLSB writing: sheet XTI references, defined names,
/// synthetic future-function/LET names and tables structured references.
/// </summary>
internal sealed class XlsbFormulaContext
{
    private const uint NameHiddenFlag = 0x1;
    private const uint FutureFunctionFlags = 0x2000B;
    private const uint LambdaNameFlags = 0x20019;

    private sealed class NameEntry
    {
        public string Name = string.Empty;
        public string? Scope;
        public uint Flags;
        public byte[]? Raw;
        public DefinedName? Definition;
    }

    private readonly Func<IReadOnlyList<string>> _sheets;
    private readonly Func<IReadOnlyList<XlsbTableInfo>>? _tables;
    private readonly List<NameEntry> _names = new();
    private readonly List<string> _xti = new();

    public XlsbFormulaContext(Func<IReadOnlyList<string>> sheets, Func<IReadOnlyList<XlsbTableInfo>>? tables = null)
    {
        _sheets = sheets;
        _tables = tables;
    }

    public IReadOnlyList<string> Sheets => _sheets();

    public IReadOnlyList<NameEntryView> Names => _names
        .Select(entry => new NameEntryView(entry.Name, entry.Scope, entry.Definition))
        .ToArray();

    internal sealed record NameEntryView(string Name, string? Scope, DefinedName? Definition);

    public int SheetReference(string title)
    {
        string? actual = ResolveSheetTitle(title);
        string canonical = actual ?? title;
        for (int i = 0; i < _xti.Count; i++)
        {
            if (string.Equals(_xti[i], canonical, StringComparison.Ordinal))
                return i;
        }
        _xti.Add(canonical);
        return _xti.Count - 1;
    }

    private string? ResolveSheetTitle(string title)
    {
        foreach (string sheet in Sheets)
        {
            if (string.Equals(sheet, title, StringComparison.OrdinalIgnoreCase))
                return sheet;
        }
        return null;
    }

    private static bool SameScope(string? left, string? right)
    {
        if (left is null || right is null)
            return left is null && right is null;
        return string.Equals(left, right, StringComparison.Ordinal);
    }

    public int NameReference(string title, string? scope, bool qualified)
    {
        string? normalizedScope = null;
        if (scope is not null)
            normalizedScope = ResolveSheetTitle(scope) ?? scope;

        IEnumerable<string?> candidates = normalizedScope is not null
            ? new string?[] { normalizedScope, null }
            : new string?[] { null };
        foreach (string? candidateScope in candidates)
        {
            for (int i = 0; i < _names.Count; i++)
            {
                NameEntry entry = _names[i];
                if (entry.Name.Equals(title, StringComparison.OrdinalIgnoreCase)
                    && SameScope(entry.Scope, candidateScope))
                {
                    return i;
                }
            }
        }

        _names.Add(new NameEntry
        {
            Name = title,
            Scope = qualified ? normalizedScope : null,
        });
        return _names.Count - 1;
    }

    public int FutureFunction(string function)
    {
        string title = FutureFunctionName(function);
        int index = NameReference(title, null, qualified: false);
        NameEntry entry = _names[index];
        if (entry.Raw is null)
        {
            entry.Flags = FutureFunctionFlags;
            entry.Raw = BuildSyntheticNamePayload(title, entry.Flags);
        }
        return index;
    }

    public int LambdaName(string title)
    {
        int index = NameReference(title, null, qualified: false);
        NameEntry entry = _names[index];
        if (entry.Raw is null)
        {
            entry.Flags = LambdaNameFlags;
            entry.Raw = BuildSyntheticNamePayload(title, entry.Flags);
        }
        return index;
    }

    public void SetName(DefinedName definition)
    {
        ArgumentNullException.ThrowIfNull(definition);
        string? scope = definition.Scope is not null
            ? definition.Scope
            : (definition.LocalSheetId is int id && id >= 0 && id < Sheets.Count ? Sheets[id] : null);
        int match = -1;
        for (int i = 0; i < _names.Count; i++)
        {
            NameEntry entry = _names[i];
            if (entry.Name.Equals(definition.Name, StringComparison.OrdinalIgnoreCase)
                && SameScope(entry.Scope, scope))
            {
                match = i;
                break;
            }
        }
        var replacement = new NameEntry
        {
            Name = definition.Name,
            Scope = scope,
            Flags = definition.Hidden == true ? NameHiddenFlag : 0,
            Definition = definition,
        };
        if (match >= 0)
            _names[match] = replacement;
        else
            _names.Add(replacement);
    }

    public bool RemoveName(string title, string? scope)
    {
        for (int index = 0; index < _names.Count; index++)
        {
            NameEntry entry = _names[index];
            if (!entry.Name.Equals(title, StringComparison.OrdinalIgnoreCase)
                || !SameScope(entry.Scope, scope))
            {
                continue;
            }
            string deletedName = $"_xlspy_deleted_{index}_{_names.Count}";
            uint scopeId = 0xFFFFFFFF;
            if (scope is not null)
            {
                int scopeIndex = -1;
                IReadOnlyList<string> sheets = Sheets;
                for (int i = 0; i < sheets.Count; i++)
                {
                    if (string.Equals(sheets[i], scope, StringComparison.Ordinal))
                    {
                        scopeIndex = i;
                        break;
                    }
                }
                if (scopeIndex < 0)
                    throw new ArgumentException($"Worksheet not found: {scope}");
                scopeId = (uint)scopeIndex;
            }
            entry.Name = deletedName;
            entry.Scope = scope;
            entry.Flags = 1;
            entry.Definition = null;
            entry.Raw = BuildNamePayload(1, scopeId, deletedName, ParsedFormula(new byte[] { 0x1c, 0x1d }), null);
            return true;
        }
        return false;
    }

    public void AddBuiltinName(string name, string scope, uint flags, string formula)
    {
        var definition = new DefinedName(name, formula, scope);
        _names.Add(new NameEntry
        {
            Name = name,
            Scope = scope,
            Flags = flags,
            Definition = definition,
        });
    }

    public bool HasTable(string name)
    {
        IReadOnlyList<XlsbTableInfo>? tables = _tables?.Invoke();
        if (tables is null)
            return false;
        foreach (XlsbTableInfo info in tables)
        {
            if (info.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    public XlsbTableInfo TableForFormula(string name)
    {
        IReadOnlyList<XlsbTableInfo>? tables = _tables?.Invoke();
        if (tables is not null)
        {
            foreach (XlsbTableInfo info in tables)
            {
                if (!info.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (info.SheetTitle is null)
                    throw new UnsupportedFeatureException($"the sheet of table '{name}' is not known");
                return info;
            }
        }
        throw new UnsupportedFeatureException(
            $"table '{name}' is not in the workbook, or its header row is not written yet");
    }

    public byte[] BuildExternalsRecords()
    {
        if (_xti.Count == 0)
            return Array.Empty<byte>();
        IReadOnlyList<string> sheets = Sheets;
        using var stream = new MemoryStream();
        TableRules.WriteBrtRecord(stream, 0x161, Array.Empty<byte>());
        TableRules.WriteBrtRecord(stream, 0x165, Array.Empty<byte>());
        byte[] payload = new byte[4 + _xti.Count * 12];
        BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(0, 4), (uint)_xti.Count);
        for (int i = 0; i < _xti.Count; i++)
        {
            string title = _xti[i];
            int sheetIndex = -1;
            for (int s = 0; s < sheets.Count; s++)
            {
                if (string.Equals(sheets[s], title, StringComparison.OrdinalIgnoreCase))
                {
                    sheetIndex = s;
                    break;
                }
            }
            if (sheetIndex < 0)
                throw new ArgumentException($"formula references unknown worksheet '{title}'");
            int offset = 4 + i * 12;
            BinaryPrimitives.WriteUInt32LittleEndian(payload.AsSpan(offset, 4), 0u);
            BinaryPrimitives.WriteInt32LittleEndian(payload.AsSpan(offset + 4, 4), sheetIndex);
            BinaryPrimitives.WriteInt32LittleEndian(payload.AsSpan(offset + 8, 4), sheetIndex);
        }
        TableRules.WriteBrtRecord(stream, 0x16A, payload);
        TableRules.WriteBrtRecord(stream, 0x162, Array.Empty<byte>());
        return stream.ToArray();
    }

    public List<byte[]> BuildNamePayloads()
    {
        var payloads = new List<byte[]>();
        int index = 0;
        while (index < _names.Count)
        {
            NameEntry entry = _names[index];
            if (entry.Definition is not null)
            {
                DefinedName definition = ResolveDefinition(entry.Definition);
                int scopeId = definition.LocalSheetId ?? -1;
                uint scopeValue = scopeId < 0 ? 0xFFFFFFFFu : (uint)scopeId;
                byte[] parsed = XlsbFormulaCompiler.Compile(
                    definition.Formula,
                    this,
                    sheet: definition.Scope,
                    nameFormula: true);
                byte[]? comment = string.IsNullOrEmpty(definition.Comment)
                    ? null
                    : WideString(definition.Comment!);
                entry.Raw = BuildNamePayload(
                    entry.Flags,
                    scopeValue,
                    definition.Name,
                    parsed,
                    comment);
            }
            if (entry.Raw is null)
                throw new ArgumentException($"formula references undefined name '{entry.Name}'");
            payloads.Add(entry.Raw);
            index++;
        }
        return payloads;
    }

    internal DefinedName ResolveDefinition(DefinedName definition)
    {
        IReadOnlyList<string> sheets = Sheets;
        if (definition.Scope is null && definition.LocalSheetId is null)
            return definition;
        if (definition.Scope is not null)
        {
            int index = -1;
            for (int i = 0; i < sheets.Count; i++)
            {
                if (string.Equals(sheets[i], definition.Scope, StringComparison.Ordinal))
                {
                    index = i;
                    break;
                }
            }
            if (index < 0)
                throw new KeyNotFoundException($"Worksheet not found: {definition.Scope}");
            if (definition.LocalSheetId is int local && local != index)
                throw new ArgumentException($"scope '{definition.Scope}' is not sheet number {local}");
            return new DefinedName(
                definition.Name,
                definition.Formula,
                definition.Scope,
                localSheetId: index,
                definition.Hidden,
                definition.Comment);
        }
        int sheetId = definition.LocalSheetId!.Value;
        if (sheetId >= sheets.Count)
            throw new KeyNotFoundException($"Worksheet not found: number {sheetId}");
        return new DefinedName(
            definition.Name,
            definition.Formula,
            sheets[sheetId],
            localSheetId: sheetId,
            definition.Hidden,
            definition.Comment);
    }

    public static string FutureFunctionName(string name)
    {
        string bare = name;
        if (bare.StartsWith("_XLFN.", StringComparison.Ordinal))
            bare = bare[6..];
        else if (bare.StartsWith("_xlfn.", StringComparison.Ordinal))
            bare = bare[6..];
        if (bare.StartsWith("_xlws.", StringComparison.Ordinal))
            bare = bare[6..];
        else if (bare.StartsWith("_XLWS.", StringComparison.Ordinal))
            bare = bare[6..];
        if (XlsbFormulaFunctions.XlwsFunctions.Contains(bare.ToUpperInvariant()))
            return "_xlfn._xlws." + bare;
        return "_xlfn." + bare;
    }

    private static byte[] BuildSyntheticNamePayload(string name, uint flags)
    {
        byte[] parsed = ParsedFormula(new byte[] { 0x1c, 0x1d });
        using var payload = new MemoryStream();
        payload.Write(BitConverter.GetBytes(flags));
        payload.WriteByte(0);
        payload.Write(BitConverter.GetBytes(0xFFFFFFFFu));
        byte[] wideName = WideString(name);
        payload.Write(wideName, 0, wideName.Length);
        payload.Write(parsed, 0, parsed.Length);
        for (int i = 0; i < 20; i++)
            payload.WriteByte(0xFF);
        return payload.ToArray();
    }

    internal static byte[] BuildNamePayload(uint flags, uint scope, string name, byte[] parsed, byte[]? comment)
    {
        using var payload = new MemoryStream();
        payload.Write(BitConverter.GetBytes(flags));
        payload.WriteByte(0);
        payload.Write(BitConverter.GetBytes(scope));
        byte[] wideName = WideString(name);
        payload.Write(wideName, 0, wideName.Length);
        payload.Write(parsed, 0, parsed.Length);
        if (comment is null)
        {
            payload.Write(BitConverter.GetBytes(0xFFFFFFFFu));
        }
        else
        {
            payload.Write(comment, 0, comment.Length);
        }
        return payload.ToArray();
    }

    internal static byte[] WideString(string value)
    {
        byte[] encoded = Encoding.Unicode.GetBytes(value);
        byte[] result = new byte[4 + encoded.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(0, 4), (uint)value.Length);
        encoded.CopyTo(result.AsSpan(4));
        return result;
    }

    internal static byte[] ParsedFormula(byte[] tokens, byte[]? extra = null)
    {
        extra ??= Array.Empty<byte>();
        if (tokens.Length == 0 || tokens.Length > 16384)
            throw new ArgumentException("XLSB formula token length exceeds the BIFF12 limit");
        byte[] result = new byte[4 + tokens.Length + 4 + extra.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(0, 4), (uint)tokens.Length);
        tokens.CopyTo(result.AsSpan(4));
        BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(4 + tokens.Length, 4), (uint)extra.Length);
        extra.CopyTo(result.AsSpan(8 + tokens.Length));
        return result;
    }
}

/// <summary>Compiles formula text into BIFF12 parsed formula tokens (MS-XLSB).</summary>
internal static class XlsbFormulaCompiler
{
    private const int MaxFormulaLength = 8192;

    private static readonly Regex LexRegex = new(
        "\\G\\s+"
        + "|\"(?:[^\"]|\"\")*\""
        + "|'(?:[^']|'')*'"
        + "|#(?:NULL!|DIV/0!|VALUE!|REF!|NAME\\?|NUM!|N/A|GETTING_DATA)"
        + "|(?:(?:\\$?[A-Za-z]{1,3}\\$?[1-9]\\d*(?::\\$?[A-Za-z]{1,3}\\$?[1-9]\\d*)?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?[1-9]\\d*:\\$?[1-9]\\d*))(?!\\w|\\.)"
        + "|(?:(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[Ee][+-]?\\d+)?)"
        + "|(?:[^\\W\\d][\\w.]*)"
        + "|(?:\\\\[\\w.]*)"
        + "|(?:<>|<=|>=|[+\\-*/^&%=<>(),!:])",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private static readonly Regex TableNameRegex = new(@"\A[^\W\d][\w.]*\z", RegexOptions.CultureInvariant);
    private static readonly Regex AddressRegex = new(
        @"\A(?:\$?[A-Za-z]{1,3}\$?[1-9]\d*(?::\$?[A-Za-z]{1,3}\$?[1-9]\d*)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9]\d*:\$?[1-9]\d*)\z",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex NumberRegex = new(
        @"\A(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?\z",
        RegexOptions.CultureInvariant);
    private static readonly Regex CellPartRegex = new(
        @"\A(\$?)([A-Za-z]+)(\$?)(\d+)\z",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex RelativePartRegex = new(
        @"\A(\$?)([A-Za-z]*)(\$?)(\d*)\z",
        RegexOptions.CultureInvariant);

    private static readonly Dictionary<string, byte> ErrorCodeByName = new(StringComparer.Ordinal)
    {
        ["#NULL!"] = 0,
        ["#DIV/0!"] = 7,
        ["#VALUE!"] = 15,
        ["#REF!"] = 23,
        ["#NAME?"] = 29,
        ["#NUM!"] = 36,
        ["#N/A"] = 42,
        ["#GETTING_DATA"] = 43,
    };
    private static readonly Dictionary<string, int> Precedence = new(StringComparer.Ordinal)
    {
        [","] = 1,
        ["="] = 2,
        ["<"] = 2,
        [">"] = 2,
        ["<="] = 2,
        [">="] = 2,
        ["<>"] = 2,
        ["&"] = 3,
        ["+"] = 4,
        ["-"] = 4,
        ["*"] = 5,
        ["/"] = 5,
        ["^"] = 6,
        [" "] = 9,
        [":"] = 10,
    };
    private static readonly Dictionary<string, byte> BinaryOpIds = new(StringComparer.Ordinal)
    {
        ["+"] = 3,
        ["-"] = 4,
        ["*"] = 5,
        ["/"] = 6,
        ["^"] = 7,
        ["&"] = 8,
        ["<"] = 9,
        ["<="] = 10,
        ["="] = 11,
        [">="] = 12,
        [">"] = 13,
        ["<>"] = 14,
        [" "] = 15,
        [","] = 16,
        [":"] = 17,
    };

    private abstract record Node;
    private sealed record NumberNode(string Text) : Node;
    private sealed record StringNode(string Text) : Node;
    private sealed record BoolNode(bool Value) : Node;
    private sealed record ErrorNode(string Label) : Node;
    private sealed record MissingNode : Node;
    private sealed record ReferenceNode(string Reference, string? Sheet) : Node;
    private sealed record TableNode(string Name, string Spec) : Node;
    private sealed record NameNode(string Name, string? Sheet) : Node;
    private sealed record ParenNode(Node Inner) : Node;
    private sealed record PercentNode(Node Inner) : Node;
    private sealed record UnaryNode(string Operator, Node Operand) : Node;
    private sealed record BinaryNode(string Operator, Node Left, Node Right) : Node;
    private sealed record FunctionNode(string Name, List<Node> Arguments) : Node;
    private sealed record CallNode(Node Callee, List<Node> Arguments) : Node;

    private enum LexTokenKind
    {
        String,
        Sheet,
        Error,
        Word,
        Operator,
        Structured,
    }

    private sealed record LexToken(
        LexTokenKind Kind,
        string Text,
        string? TableName = null,
        string? TableSpec = null);

    private sealed class Parser
    {
        private readonly string _text;
        private readonly List<LexToken> _tokens = new();
        private readonly int _sentinelIndex;
        private int _index;

        public Parser(string text)
        {
            _text = text.StartsWith('=') ? text[1..] : text;
            int position = 0;
            while (position < _text.Length)
            {
                Match match = LexRegex.Match(_text, position);
                if (!match.Success || match.Length == 0)
                    throw SyntaxError(_text, position);
                string token = match.Value;
                position += token.Length;
                if (char.IsWhiteSpace(token[0]))
                    continue;

                if (position < _text.Length && _text[position] == '[' && TableNameRegex.IsMatch(token))
                {
                    string spec = ScanGroup(_text, position, out int after);
                    position = after;
                    _tokens.Add(new LexToken(LexTokenKind.Structured, token, token, spec));
                    continue;
                }

                if (token.StartsWith('"'))
                    _tokens.Add(new LexToken(LexTokenKind.String, token));
                else if (token.StartsWith('\''))
                    _tokens.Add(new LexToken(LexTokenKind.Sheet, token));
                else if (token.StartsWith('#'))
                    _tokens.Add(new LexToken(LexTokenKind.Error, token.ToUpperInvariant()));
                else if (IsOperatorToken(token))
                    _tokens.Add(new LexToken(LexTokenKind.Operator, token));
                else
                    _tokens.Add(new LexToken(LexTokenKind.Word, token));
            }
            _sentinelIndex = _tokens.Count;
        }

        private static bool IsOperatorToken(string token) => token switch
        {
            "<>" or "<=" or ">=" or "+" or "-" or "*" or "/" or "^" or "&" or "%" or "=" or "<" or ">"
                or "(" or ")" or "," or "!" or ":" => true,
            _ => false,
        };

        private static string ScanGroup(string text, int start, out int after)
        {
            int depth = 0;
            int index = start;
            while (index < text.Length)
            {
                char ch = text[index];
                if (ch == '\'')
                {
                    index += 2;
                    continue;
                }
                if (ch == '[')
                    depth++;
                else if (ch == ']')
                {
                    depth--;
                    if (depth == 0)
                    {
                        after = index + 1;
                        return text.Substring(start + 1, index - start - 1);
                    }
                }
                index++;
            }
            throw SyntaxError(text, start);
        }

        private static UnsupportedFeatureException SyntaxError(string text, int end)
        {
            int start = Math.Min(Math.Max(end, 0), text.Length);
            string snippet = text.Substring(start, Math.Min(24, text.Length - start));
            string message = $"unsupported XLSB formula syntax near '{snippet}'";
            int hintStart = Math.Max(end - 1, 0);
            string hintSnippet = text.Substring(hintStart, Math.Min(24, text.Length - hintStart));
            if (hintSnippet.Contains('['))
            {
                message += " (a structured reference is written Table[Column], " +
                    "Table[[#Totals],[Column]] or Table[@Column]: a bare [Column] needs its table name)";
            }
            return new UnsupportedFeatureException(message);
        }

        private LexToken? Peek() => _index < _sentinelIndex ? _tokens[_index] : null;

        private LexToken Pop()
        {
            LexToken? token = Peek();
            if (token is null)
                throw new ArgumentException("unexpected end of XLSB formula");
            _index++;
            return token;
        }

        public Node Parse()
        {
            Node tree = Expression(0);
            LexToken? rest = Peek();
            if (rest is not null)
                throw new UnsupportedFeatureException($"unsupported XLSB formula token '{rest.Text}'");
            return tree;
        }

        private Node Expression(int minimum = 0)
        {
            Node left = Primary();
            while (Peek() is { Kind: LexTokenKind.Operator, Text: "(" })
            {
                Pop();
                left = new CallNode(left, ArgumentList());
            }
            while (true)
            {
                LexToken? token = Peek();
                if (token is { Kind: LexTokenKind.Operator, Text: "%" })
                {
                    Pop();
                    left = new PercentNode(left);
                    continue;
                }
                int precedence = token is not null && token.Kind == LexTokenKind.Operator
                    && Precedence.TryGetValue(token.Text, out int found)
                    ? found
                    : -1;
                if (precedence < minimum)
                    break;
                string op = Pop().Text;
                Node right = Expression(precedence + 1);
                left = new BinaryNode(op, left, right);
            }
            return left;
        }

        private Node Primary()
        {
            LexToken token = Pop();
            if (token.Kind == LexTokenKind.Structured)
                return new TableNode(token.TableName!, token.TableSpec!);
            if (token.Kind == LexTokenKind.Operator && token.Text is "+" or "-")
                return new UnaryNode(token.Text, Expression(7));
            if (token.Kind == LexTokenKind.Operator && token.Text == "(")
            {
                Node inner = Expression(0);
                LexToken close = Pop();
                if (close.Kind != LexTokenKind.Operator || close.Text != ")")
                    throw new ArgumentException("missing closing parenthesis");
                return new ParenNode(inner);
            }
            if (token.Kind == LexTokenKind.String)
                return new StringNode(token.Text[1..^1].Replace("\"\"", "\""));
            if (token.Kind == LexTokenKind.Error)
                return new ErrorNode(token.Text.ToUpperInvariant());
            return NameOrValue(token);
        }

        private Node NameOrValue(LexToken token)
        {
            string? sheet = null;
            if (Peek() is { Kind: LexTokenKind.Operator, Text: "!" })
            {
                Pop();
                sheet = token.Kind == LexTokenKind.Sheet
                    ? token.Text[1..^1].Replace("''", "'")
                    : token.Text;
                token = Pop();
            }
            if (sheet is null && Peek() is { Kind: LexTokenKind.Operator, Text: "(" })
            {
                Pop();
                return new FunctionNode(token.Text.ToUpperInvariant(), ArgumentList());
            }
            if (AddressRegex.IsMatch(token.Text))
                return new ReferenceNode(token.Text, sheet);
            if (NumberRegex.IsMatch(token.Text))
                return new NumberNode(token.Text);
            if (sheet is null
                && (token.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase)
                    || token.Text.Equals("FALSE", StringComparison.OrdinalIgnoreCase)))
            {
                return new BoolNode(token.Text.Equals("TRUE", StringComparison.OrdinalIgnoreCase));
            }
            return new NameNode(token.Text, sheet);
        }

        private List<Node> ArgumentList()
        {
            var args = new List<Node>();
            if (!(Peek() is { Kind: LexTokenKind.Operator, Text: ")" }))
            {
                while (true)
                {
                    LexToken? next = Peek();
                    if (next is { Kind: LexTokenKind.Operator, Text: "," or ")" })
                        args.Add(new MissingNode());
                    else
                        args.Add(Expression(2));
                    if (!(Peek() is { Kind: LexTokenKind.Operator, Text: "," }))
                        break;
                    Pop();
                }
            }
            LexToken close = Pop();
            if (close.Kind != LexTokenKind.Operator || close.Text != ")")
                throw new ArgumentException("invalid function argument list");
            return args;
        }
    }

    public static byte[] Compile(
        string text,
        XlsbFormulaContext context,
        string? sheet = null,
        int originColumn = 0,
        int originRow = 0,
        bool nameFormula = false,
        bool cellRelative = false,
        string? operand = null,
        XlsbCompileStats? stats = null)
    {
        if (text is null || text.Length == 0 || text.Length > MaxFormulaLength)
            throw new ArgumentException("invalid XLSB formula text or length");
        Node tree = new Parser(text).Parse();
        var compiler = new Compiler(
            context,
            sheet,
            (originColumn, originRow),
            nameFormula,
            cellRelative);
        byte[] tokens = compiler.Compile(tree, operand);
        if (stats is not null)
            stats.References = compiler.References;
        return XlsbFormulaContext.ParsedFormula(tokens);
    }

    private sealed class Compiler
    {
        private readonly XlsbFormulaContext _context;
        private readonly string? _sheet;
        private readonly (int Column, int Row) _origin;
        private readonly bool _nameFormula;
        private readonly bool _cellRelative;
        private bool _volatile;

        public int References { get; private set; }

        public Compiler(
            XlsbFormulaContext context,
            string? sheet,
            (int Column, int Row) origin,
            bool nameFormula,
            bool cellRelative)
        {
            _context = context;
            _sheet = sheet;
            _origin = origin;
            _nameFormula = nameFormula;
            _cellRelative = cellRelative;
        }

        public byte[] Compile(Node tree, string? operand)
        {
            string top = operand ?? (_nameFormula ? "R" : "V");
            byte[] tokens = Emit(tree, top);
            if (_volatile)
            {
                byte[] prefixed = new byte[4 + tokens.Length];
                prefixed[0] = 0x19;
                prefixed[1] = 0x01;
                tokens.CopyTo(prefixed, 4);
                tokens = prefixed;
            }
            return tokens;
        }

        private byte[] Emit(Node node, string operand = "V")
        {
            switch (node)
            {
                case NumberNode number:
                    return EmitNumber(number.Text);
                case StringNode str:
                    return EmitString(str.Text);
                case BoolNode boolean:
                    return new byte[] { 0x1d, (byte)(boolean.Value ? 1 : 0) };
                case ErrorNode error:
                    return EmitError(error.Label);
                case MissingNode:
                    return new byte[] { 0x16 };
                case ReferenceNode reference:
                    References++;
                    return EncodeReference(
                        reference.Reference,
                        reference.Sheet,
                        _context,
                        operand,
                        _origin,
                        _nameFormula,
                        _cellRelative);
                case TableNode table:
                    return TableToken(table.Name, table.Spec, operand);
                case NameNode name:
                    return EmitName(name, operand);
                case ParenNode paren:
                    return Join(Emit(paren.Inner, operand), new byte[] { 0x15 });
                case PercentNode percent:
                    return Join(Emit(percent.Inner), new byte[] { 0x14 });
                case UnaryNode unary:
                    return Join(Emit(unary.Operand), new byte[] { unary.Operator == "+" ? (byte)0x12 : (byte)0x13 });
                case BinaryNode binary:
                    string argType = binary.Operator is "," or " " or ":" ? "R" : "V";
                    return Join(
                        Emit(binary.Left, argType),
                        Emit(binary.Right, argType),
                        new byte[] { BinaryOpIds[binary.Operator] });
                case FunctionNode function:
                    return EmitFunction(function, operand);
                case CallNode call:
                    return EmitCall(call, operand);
                default:
                    throw new UnsupportedFeatureException("unsupported XLSB formula node");
            }
        }

        private byte[] TableToken(string table, string? spec, string operand)
        {
            References++;
            if (_nameFormula)
            {
                throw new UnsupportedFeatureException(
                    "a defined name cannot refer to a table: Excel does not accept a structured reference in a name");
            }
            return EncodeTable(table, spec, _context, operand);
        }

        private static byte[] EmitNumber(string text)
        {
            double value = double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);
            if (!double.IsFinite(value))
                throw new ArgumentException("XLSB formula numeric constants must be finite");
            if (value >= 0 && value <= 65535 && value == Math.Truncate(value))
            {
                byte[] result = new byte[3];
                result[0] = 0x1e;
                BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(1, 2), (ushort)value);
                return result;
            }
            byte[] number = new byte[9];
            number[0] = 0x1f;
            BinaryPrimitives.WriteDoubleLittleEndian(number.AsSpan(1, 8), value);
            return number;
        }

        private static byte[] EmitString(string text)
        {
            byte[] data = Encoding.Unicode.GetBytes(text);
            int units = data.Length / 2;
            if (units > 255)
                throw new ArgumentException("XLSB formula string literals are limited to 255 UTF-16 units");
            byte[] result = new byte[3 + data.Length];
            result[0] = 0x17;
            BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(1, 2), (ushort)units);
            data.CopyTo(result.AsSpan(3));
            return result;
        }

        private static byte[] EmitError(string label)
        {
            if (!ErrorCodeByName.TryGetValue(label, out byte code))
                throw new ArgumentException($"unsupported error literal '{label}'");
            return new byte[] { 0x1c, code };
        }

        private byte[] EmitName(NameNode node, string operand)
        {
            if (node.Sheet is null && _context.HasTable(node.Name))
                return TableToken(node.Name, null, operand);
            int index;
            if (node.Sheet is null && node.Name.StartsWith("_xlpm.", StringComparison.Ordinal))
            {
                index = _context.LambdaName(node.Name);
            }
            else
            {
                index = _context.NameReference(
                    node.Name,
                    node.Sheet ?? _sheet,
                    qualified: node.Sheet is not null);
            }
            byte token = operand == "R" ? (byte)0x23 : operand == "A" ? (byte)0x63 : (byte)0x43;
            byte[] result = new byte[5];
            result[0] = token;
            BinaryPrimitives.WriteUInt32LittleEndian(result.AsSpan(1, 4), (uint)(index + 1));
            return result;
        }

        private static int ResultClass(string operand) => operand == "R" ? 0x20 : operand == "A" ? 0x60 : 0x40;

        private byte[] EmitFunction(FunctionNode node, string operand)
        {
            string function = node.Name;
            List<Node> args = node.Arguments;
            string baseName = function.StartsWith("_XLFN.", StringComparison.Ordinal) ? function[6..] : function;
            int resultClass = ResultClass(operand);
            if (!XlsbFormulaFunctions.ByName.TryGetValue(baseName, out XlsbFormulaFunctions.FunctionInfo info))
                return EmitFutureFunction(function, baseName, args, resultClass);

            if (XlsbFormulaFunctions.VolatileFunctions.Contains(baseName))
                _volatile = true;
            if (args.Count < info.MinArgs || args.Count > info.MaxArgs)
            {
                throw new ArgumentException(
                    $"{function} expects {info.MinArgs}..{info.MaxArgs} arguments");
            }
            var encoded = new List<byte[]>(args.Count);
            for (int index = 0; index < args.Count; index++)
            {
                encoded.Add(Emit(args[index], ArgumentClass(info.Id, index, info.Classes)));
            }
            byte[] ending;
            if (info.FixedArgs is int fixedArgs)
            {
                ending = new byte[3];
                ending[0] = (byte)(resultClass | 1);
                BinaryPrimitives.WriteUInt16LittleEndian(ending.AsSpan(1, 2), (ushort)info.Id);
            }
            else
            {
                ending = new byte[4];
                ending[0] = (byte)(resultClass | 2);
                ending[1] = (byte)args.Count;
                BinaryPrimitives.WriteUInt16LittleEndian(ending.AsSpan(2, 2), (ushort)info.Id);
            }
            if (info.Id == 1)
                return EmitIf(encoded, ending);
            if (info.Id == 480)
                return EmitIfError(encoded, ending);
            if (info.Id == 100)
                return EmitChoose(encoded, ending);
            return Join(encoded.Append(ending));
        }

        private byte[] EmitFutureFunction(string function, string baseName, List<Node> args, int resultClass)
        {
            if (!XlsbFormulaFunctions.FutureFunctions.Contains(baseName))
                throw new UnsupportedFeatureException($"unsupported XLSB function '{function}'");
            int index = _context.FutureFunction(function);
            if (args.Count > 254)
                throw new ArgumentException("too many XLSB function arguments");
            using var stream = new MemoryStream();
            stream.WriteByte(0x23);
            Span<byte> indexBytes = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(indexBytes, (uint)(index + 1));
            stream.Write(indexBytes);
            foreach (Node arg in args)
            {
                byte[] bytes = Emit(arg, "R");
                stream.Write(bytes, 0, bytes.Length);
            }
            stream.WriteByte((byte)(resultClass | 2));
            stream.WriteByte((byte)(args.Count + 1));
            stream.WriteByte(0xFF);
            stream.WriteByte(0x00);
            return stream.ToArray();
        }

        private static string ArgumentClass(int identifier, int index, string classes)
        {
            if (identifier == 481)
                return index % 2 == 0 ? "R" : "V";
            if (identifier is 482 or 484)
                return index == 0 || index % 2 != 0 ? "R" : "V";
            if (string.IsNullOrEmpty(classes))
                return "V";
            return classes[Math.Min(index, classes.Length - 1)].ToString();
        }

        private static byte[] EmitIf(List<byte[]> encoded, byte[] ending)
        {
            byte[] yes = encoded[1];
            byte[] no = encoded.Count == 3 ? encoded[2] : Array.Empty<byte>();
            using var firstGoto = new MemoryStream();
            firstGoto.WriteByte(0x19);
            firstGoto.WriteByte(0x08);
            int offset = no.Length + (no.Length > 0 ? 4 : 0) + ending.Length - 1;
            firstGoto.WriteByte((byte)(offset & 0xFF));
            firstGoto.WriteByte((byte)((offset >> 8) & 0xFF));
            byte[] lastGoto;
            if (no.Length > 0)
            {
                lastGoto = new byte[4];
                lastGoto[0] = 0x19;
                lastGoto[1] = 0x08;
                BinaryPrimitives.WriteUInt16LittleEndian(lastGoto.AsSpan(2, 2), (ushort)(ending.Length - 1));
            }
            else
            {
                lastGoto = Array.Empty<byte>();
            }
            using var yesJump = new MemoryStream();
            yesJump.WriteByte(0x19);
            yesJump.WriteByte(0x02);
            int yesOffset = yes.Length + 4;
            yesJump.WriteByte((byte)(yesOffset & 0xFF));
            yesJump.WriteByte((byte)((yesOffset >> 8) & 0xFF));
            return Join(new[]
            {
                encoded[0],
                yesJump.ToArray(),
                yes,
                firstGoto.ToArray(),
                no,
                lastGoto,
                ending,
            });
        }

        private static byte[] EmitIfError(List<byte[]> encoded, byte[] ending)
        {
            using var stream = new MemoryStream();
            stream.Write(encoded[0], 0, encoded[0].Length);
            stream.WriteByte(0x19);
            stream.WriteByte(0x80);
            stream.WriteByte((byte)(encoded[1].Length & 0xFF));
            stream.WriteByte((byte)((encoded[1].Length >> 8) & 0xFF));
            stream.Write(encoded[1], 0, encoded[1].Length);
            stream.WriteByte(0x19);
            stream.WriteByte(0x08);
            int offset = ending.Length - 1;
            stream.WriteByte((byte)(offset & 0xFF));
            stream.WriteByte((byte)((offset >> 8) & 0xFF));
            stream.Write(ending, 0, ending.Length);
            return stream.ToArray();
        }

        private static byte[] EmitChoose(List<byte[]> encoded, byte[] ending)
        {
            List<byte[]> alternatives = encoded.GetRange(1, encoded.Count - 1);
            var offsets = new List<int> { 2 * (alternatives.Count + 1) };
            foreach (byte[] branch in alternatives)
                offsets.Add(offsets[^1] + branch.Length + 4);
            using var stream = new MemoryStream();
            stream.Write(encoded[0], 0, encoded[0].Length);
            stream.WriteByte(0x19);
            stream.WriteByte(0x04);
            stream.WriteByte((byte)(alternatives.Count & 0xFF));
            stream.WriteByte((byte)((alternatives.Count >> 8) & 0xFF));
            foreach (int offset in offsets)
            {
                stream.WriteByte((byte)(offset & 0xFF));
                stream.WriteByte((byte)((offset >> 8) & 0xFF));
            }
            for (int index = 0; index < alternatives.Count; index++)
            {
                byte[] branch = alternatives[index];
                int remaining = ending.Length - 1;
                for (int next = index + 1; next < alternatives.Count; next++)
                    remaining += alternatives[next].Length + 4;
                stream.Write(branch, 0, branch.Length);
                stream.WriteByte(0x19);
                stream.WriteByte(0x08);
                stream.WriteByte((byte)(remaining & 0xFF));
                stream.WriteByte((byte)((remaining >> 8) & 0xFF));
            }
            stream.Write(ending, 0, ending.Length);
            return stream.ToArray();
        }

        private byte[] EmitCall(CallNode node, string operand)
        {
            int resultClass = ResultClass(operand);
            if (node.Arguments.Count + 1 > 254)
                throw new ArgumentException("too many XLSB function arguments");
            using var stream = new MemoryStream();
            byte[] callee = Emit(node.Callee, "R");
            stream.Write(callee, 0, callee.Length);
            foreach (Node arg in node.Arguments)
            {
                byte[] bytes = Emit(arg, "R");
                stream.Write(bytes, 0, bytes.Length);
            }
            stream.WriteByte((byte)(resultClass | 2));
            stream.WriteByte((byte)(node.Arguments.Count + 1));
            stream.WriteByte(0xFF);
            stream.WriteByte(0x00);
            return stream.ToArray();
        }
    }

    private static byte[] Join(params byte[][] parts)
        => Join((IEnumerable<byte[]>)parts);

    private static byte[] Join(IEnumerable<byte[]> parts)
    {
        using var stream = new MemoryStream();
        foreach (byte[] part in parts)
            stream.Write(part, 0, part.Length);
        return stream.ToArray();
    }

    private static byte[] EncodeReference(
        string reference,
        string? sheet,
        XlsbFormulaContext context,
        string operand,
        (int Column, int Row) origin,
        bool nameFormula,
        bool cellRelative)
    {
        byte kind = operand == "R" ? (byte)0x20 : operand == "A" ? (byte)0x60 : (byte)0x40;
        bool relativeToken = cellRelative && sheet is null && IsRelative(reference);
        bool offsets = nameFormula || relativeToken;
        if (reference.Contains(':'))
        {
            string[] parts = reference.Split(':');
            if (parts.Length != 2)
                throw new ArgumentException($"invalid cell reference '{reference}'");
            string a = parts[0];
            string b = parts[1];
            if (!a.Any(char.IsAsciiDigit))
            {
                a += "$1";
                b += "$1048576";
            }
            else if (!a.Any(char.IsAsciiLetter))
            {
                a = "$A" + a;
                b = "$XFD" + b;
            }
            (int firstRow, ushort firstColumn) = Location(a, offsets, origin);
            (int lastRow, ushort lastColumn) = Location(b, offsets, origin);
            byte areaToken = (byte)(kind | (sheet is not null ? 0x1B : relativeToken ? 0x0D : 0x05));
            using var stream = new MemoryStream();
            stream.WriteByte(areaToken);
            if (sheet is not null)
            {
                Span<byte> sheetIndex = stackalloc byte[2];
                BinaryPrimitives.WriteUInt16LittleEndian(sheetIndex, (ushort)context.SheetReference(sheet));
                stream.Write(sheetIndex);
            }
            Span<byte> payload = stackalloc byte[12];
            BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(0, 4), firstRow);
            BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(4, 4), lastRow);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(8, 2), firstColumn);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(10, 2), lastColumn);
            stream.Write(payload);
            return stream.ToArray();
        }
        else
        {
            (int row, ushort column) = Location(reference, offsets, origin);
            byte cellToken = (byte)(kind | (sheet is not null ? 0x1A : relativeToken ? 0x0C : 0x04));
            using var stream = new MemoryStream();
            stream.WriteByte(cellToken);
            if (sheet is not null)
            {
                Span<byte> sheetIndex = stackalloc byte[2];
                BinaryPrimitives.WriteUInt16LittleEndian(sheetIndex, (ushort)context.SheetReference(sheet));
                stream.Write(sheetIndex);
            }
            Span<byte> payload = stackalloc byte[6];
            BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(0, 4), row);
            BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(4, 2), column);
            stream.Write(payload);
            return stream.ToArray();
        }
    }

    private static bool IsRelative(string reference)
    {
        foreach (string part in reference.Split(':'))
        {
            Match match = RelativePartRegex.Match(part);
            if (!match.Success)
                throw new ArgumentException($"not an A1 reference: '{reference}'");
            if ((match.Groups[2].Length > 0 && match.Groups[1].Length == 0)
                || (match.Groups[4].Length > 0 && match.Groups[3].Length == 0))
            {
                return true;
            }
        }
        return false;
    }

    private static (int Row, ushort ColumnWithFlags) Location(
        string reference,
        bool relativeOffsets,
        (int Column, int Row) origin)
    {
        Match match = CellPartRegex.Match(reference);
        if (!match.Success)
            throw new ArgumentException($"invalid cell reference '{reference}'");
        string letters = match.Groups[2].Value;
        if (letters.Length is 0 or > 3)
            throw new ArgumentException($"invalid cell reference '{reference}'");
        long column = 0;
        foreach (char ch in letters)
            column = column * 26 + (char.ToUpperInvariant(ch) - 'A' + 1);
        if (column < 1 || column > 16384)
            throw new ArgumentException($"invalid cell reference '{reference}'");
        if (!int.TryParse(match.Groups[4].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int row)
            || row < 1 || row > 1_048_576)
        {
            throw new ArgumentException($"invalid cell reference '{reference}'");
        }
        int col = checked((int)column - 1);
        row -= 1;
        bool colRelative = match.Groups[1].Length == 0;
        bool rowRelative = match.Groups[3].Length == 0;
        if (relativeOffsets)
        {
            if (colRelative)
                col = (col - origin.Column) & 0x3FFF;
            if (rowRelative)
                row = (row - origin.Row) & 0xFFFFF;
        }
        int flags = (colRelative ? 1 << 14 : 0) | (rowRelative ? 1 << 15 : 0);
        return (row, (ushort)(col | flags));
    }

    private static byte[] EncodeTable(
        string table,
        string? spec,
        XlsbFormulaContext context,
        string operand)
    {
        XlsbTableInfo info = context.TableForFormula(table);
        List<string> columns = info.Columns.ToList();
        List<string> keywords;
        List<string>? names;
        if (spec is not null)
            (keywords, names) = ParseSpec(spec);
        else
            (keywords, names) = (new List<string>(), null);

        int mode = 0;
        int first = 0;
        int last = 0;
        if (names is not null)
        {
            var positions = new List<int>();
            foreach (string column in names)
            {
                int index = -1;
                for (int i = 0; i < columns.Count; i++)
                {
                    if (columns[i].Equals(column, StringComparison.OrdinalIgnoreCase))
                    {
                        index = i;
                        break;
                    }
                }
                if (index < 0)
                    throw new ArgumentException($"table '{table}' has no column '{column}'");
                positions.Add(index);
            }
            if (positions.Count == 1)
            {
                mode = 1;
                first = last = positions[0];
            }
            else
            {
                if (positions[0] > positions[1])
                    throw new ArgumentException($"the columns of {table}[{spec}] are out of order");
                mode = 2;
                first = positions[0];
                last = positions[1];
            }
        }

        int flags = mode;
        foreach (string keyword in keywords)
            flags |= KeywordBits[keyword];
        if (keywords.Contains("#THIS ROW"))
            flags |= 0x0200;
        if (operand != "R")
            flags |= 0x0400;

        using var stream = new MemoryStream();
        stream.WriteByte(0x18);
        stream.WriteByte(0x19);
        Span<byte> payload = stackalloc byte[12];
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(0, 2), (ushort)context.SheetReference(info.SheetTitle!));
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(2, 2), (ushort)flags);
        BinaryPrimitives.WriteInt32LittleEndian(payload.Slice(4, 4), info.Id);
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(8, 2), (ushort)first);
        BinaryPrimitives.WriteUInt16LittleEndian(payload.Slice(10, 2), (ushort)last);
        stream.Write(payload);
        return stream.ToArray();
    }

    private static readonly Dictionary<string, int> KeywordBits = new(StringComparer.Ordinal)
    {
        ["#ALL"] = 0x04,
        ["#HEADERS"] = 0x08,
        ["#DATA"] = 0x10,
        ["#TOTALS"] = 0x20,
        ["#THIS ROW"] = 0x40,
    };

    private static (List<string> Keywords, List<string>? Columns) ParseSpec(string spec)
    {
        string body = spec;
        bool thisRow = body.StartsWith('@');
        if (thisRow)
            body = body[1..];
        var keywords = new List<string>();
        if (thisRow)
            keywords.Add("#THIS ROW");
        if (body.Length == 0)
        {
            if (thisRow)
                return (keywords, null);
            throw new ArgumentException("an empty structured reference");
        }
        List<List<string>> groups = body.StartsWith('[') ? BracketGroups(body) : new List<List<string>> { new() { body } };
        List<string>? columns = null;
        foreach (List<string> group in groups)
        {
            if (group.Count == 1 && group[0].StartsWith('#'))
            {
                string keyword = group[0].ToUpperInvariant();
                if (!KeywordBits.ContainsKey(keyword))
                    throw new ArgumentException($"unknown keyword '{group[0]}' in a structured reference");
                if (!keywords.Contains(keyword))
                    keywords.Add(keyword);
                continue;
            }
            if (group.Any(item => item.StartsWith('#')))
                throw new ArgumentException($"a keyword cannot be part of a range of columns: [{body}]");
            if (columns is not null)
                throw new ArgumentException("a structured reference names one column, or one range of columns");
            columns = group.Select(UnescapeColumn).ToList();
        }
        CheckRowKeywords(keywords, body);
        return (keywords, columns);
    }

    private static void CheckRowKeywords(List<string> keywords, string spec)
    {
        var unique = new HashSet<string>(keywords, StringComparer.Ordinal);
        if (unique.Contains("#ALL") && unique.Count > 1)
            throw new ArgumentException($"#All cannot be combined with another row keyword: [{spec}]");
        if (unique.Contains("#THIS ROW") && unique.Count > 1)
            throw new ArgumentException($"#This Row cannot be combined with another row keyword: [{spec}]");
        if (unique.Contains("#HEADERS") && unique.Contains("#TOTALS"))
            throw new ArgumentException($"#Headers and #Totals need #Data between them: [{spec}]");
    }

    private static string UnescapeColumn(string raw)
    {
        const string escapable = "'#[]@";
        var builder = new StringBuilder();
        int index = 0;
        while (index < raw.Length)
        {
            char ch = raw[index];
            if (ch == '\'')
            {
                if (index + 1 >= raw.Length || !escapable.Contains(raw[index + 1]))
                    throw new ArgumentException($"invalid escape in the structured reference column '{raw}'");
                builder.Append(raw[index + 1]);
                index += 2;
                continue;
            }
            if (ch is '[' or ']')
                throw new ArgumentException($"a bracket in the structured reference column '{raw}' must be escaped");
            builder.Append(ch);
            index++;
        }
        if (builder.Length == 0)
            throw new ArgumentException("an empty column name in a structured reference");
        return builder.ToString();
    }

    private static List<List<string>> BracketGroups(string text)
    {
        var groups = new List<List<string>>();
        int position = 0;
        while (true)
        {
            if (position >= text.Length || text[position] != '[')
                throw new ArgumentException($"invalid structured reference [{text}]");
            string item = ScanGroupAt(text, position, out position);
            var group = new List<string> { item };
            if (position < text.Length && text[position] == ':')
            {
                if (position + 1 >= text.Length || text[position + 1] != '[')
                    throw new ArgumentException($"invalid structured reference [{text}]");
                item = ScanGroupAt(text, position + 1, out position);
                group.Add(item);
            }
            groups.Add(group);
            if (position == text.Length)
                return groups;
            if (text[position] != ',')
                throw new ArgumentException($"invalid structured reference [{text}]");
            position++;
        }
    }

    private static string ScanGroupAt(string text, int start, out int after)
    {
        int depth = 0;
        int index = start;
        while (index < text.Length)
        {
            char ch = text[index];
            if (ch == '\'')
            {
                index += 2;
                continue;
            }
            if (ch == '[')
                depth++;
            else if (ch == ']')
            {
                depth--;
                if (depth == 0)
                {
                    after = index + 1;
                    return text.Substring(start + 1, index - start - 1);
                }
            }
            index++;
        }
        throw new ArgumentException($"invalid structured reference [{text}]");
    }
}
