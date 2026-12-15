using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace SpreadSheetTasks
{
    /// <summary>
    /// A data validation rule applied to one or more cell ranges, mirroring
    /// xlspy's <c>DataValidation</c>.
    /// </summary>
    /// <remarks>
    /// <c>type</c> is one of <c>list</c>, <c>whole</c>, <c>decimal</c>,
    /// <c>date</c>, <c>time</c>, <c>text_length</c> or <c>custom</c>. For
    /// <c>list</c>, <see cref="Formula1"/> is either a quoted literal list
    /// such as <c>"\"New,Active,Closed\""</c> or a range/formula such as
    /// <c>"Lists!$A$2:$A$9"</c>. For <c>custom</c> it is a formula that must
    /// evaluate to true. Both writers write the rules (XLSB as `BrtDVal`
    /// records with the operands compiled by the BIFF12 formula compiler).
    /// </remarks>
    public sealed class DataValidation
    {
        private static readonly Dictionary<string, string> ValidationTypes = new(StringComparer.Ordinal)
        {
            ["list"] = "list",
            ["whole"] = "whole",
            ["decimal"] = "decimal",
            ["date"] = "date",
            ["time"] = "time",
            ["text_length"] = "textLength",
            ["custom"] = "custom",
        };

        private static readonly Dictionary<string, string> Operators = new(StringComparer.Ordinal)
        {
            ["between"] = "between",
            ["not_between"] = "notBetween",
            ["equal"] = "equal",
            ["not_equal"] = "notEqual",
            ["greater_than"] = "greaterThan",
            ["less_than"] = "lessThan",
            ["greater_than_or_equal"] = "greaterThanOrEqual",
            ["less_than_or_equal"] = "lessThanOrEqual",
        };

        private static readonly HashSet<string> ErrorStyles = new(StringComparer.Ordinal)
        {
            "stop", "warning", "information",
        };

        private static readonly HashSet<string> TwoOperandOperators = new(StringComparer.Ordinal)
        {
            "between", "not_between",
        };

        private static readonly HashSet<string> FormulaTypes = new(StringComparer.Ordinal)
        {
            "list", "custom",
        };

        private const int MaxListLength = 255;
        private const int MaxPromptTitle = 32;
        private const int MaxPrompt = 255;
        private const int MaxErrorTitle = 32;
        private const int MaxError = 255;

        /// <summary>Creates a validation rule for a single A1 range or a space-separated range list.</summary>
        public DataValidation(
            string type,
            string sqref,
            object? formula1 = null,
            object? formula2 = null,
            string? operatorName = null,
            bool allowBlank = true,
            bool showDropDown = true,
            bool showInputMessage = false,
            string? promptTitle = null,
            string? prompt = null,
            bool showErrorMessage = true,
            string? errorTitle = null,
            string? error = null,
            string errorStyle = "stop",
            string? imeMode = null)
            : this(type, NormalizeSqrefText(sqref), formula1, formula2, operatorName, allowBlank,
                showDropDown, showInputMessage, promptTitle, prompt, showErrorMessage,
                errorTitle, error, errorStyle, imeMode, skipSqrefNormalization: true)
        {
        }

        /// <summary>Creates a validation rule for a list of A1 ranges.</summary>
        public DataValidation(
            string type,
            IEnumerable<string> sqref,
            object? formula1 = null,
            object? formula2 = null,
            string? operatorName = null,
            bool allowBlank = true,
            bool showDropDown = true,
            bool showInputMessage = false,
            string? promptTitle = null,
            string? prompt = null,
            bool showErrorMessage = true,
            string? errorTitle = null,
            string? error = null,
            string errorStyle = "stop",
            string? imeMode = null)
            : this(type, NormalizeSqrefList(sqref), formula1, formula2, operatorName, allowBlank,
                showDropDown, showInputMessage, promptTitle, prompt, showErrorMessage,
                errorTitle, error, errorStyle, imeMode, skipSqrefNormalization: true)
        {
        }

        private DataValidation(
            string type,
            string normalizedSqref,
            object? formula1,
            object? formula2,
            string? operatorName,
            bool allowBlank,
            bool showDropDown,
            bool showInputMessage,
            string? promptTitle,
            string? prompt,
            bool showErrorMessage,
            string? errorTitle,
            string? error,
            string errorStyle,
            string? imeMode,
            bool skipSqrefNormalization)
        {
            _ = skipSqrefNormalization;
            ArgumentNullException.ThrowIfNull(type);
            if (!ValidationTypes.ContainsKey(type))
            {
                throw new ArgumentException(
                    $"invalid validation type '{type}'; expected one of {string.Join(", ", ValidationTypes.Keys.OrderBy(k => k, StringComparer.Ordinal))}",
                    nameof(type));
            }
            if (errorStyle is null || !ErrorStyles.Contains(errorStyle))
            {
                throw new ArgumentException(
                    $"invalid error_style '{errorStyle}'; expected one of {string.Join(", ", ErrorStyles.OrderBy(k => k, StringComparer.Ordinal))}",
                    nameof(errorStyle));
            }

            CheckValidationText(promptTitle, "prompt_title", MaxPromptTitle);
            CheckValidationText(prompt, "prompt", MaxPrompt);
            CheckValidationText(errorTitle, "error_title", MaxErrorTitle);
            CheckValidationText(error, "error", MaxError);
            if (prompt is not null && !showInputMessage)
            {
                throw new ArgumentException("prompt text is set but show_input_message is False", nameof(prompt));
            }
            if (error is not null && !showErrorMessage)
            {
                throw new ArgumentException("error text is set but show_error_message is False", nameof(error));
            }
            if (!showDropDown && type != "list")
            {
                throw new ArgumentException("show_dropdown only applies to list validation", nameof(showDropDown));
            }

            string? effectiveOperator = operatorName;
            if (FormulaTypes.Contains(type))
            {
                if (effectiveOperator is not null)
                {
                    throw new ArgumentException($"operator does not apply to {type} validation", nameof(operatorName));
                }
                if (formula2 is not null)
                {
                    throw new ArgumentException($"formula2 does not apply to {type} validation", nameof(formula2));
                }
            }
            else
            {
                effectiveOperator ??= "between";
                if (!Operators.ContainsKey(effectiveOperator))
                {
                    throw new ArgumentException(
                        $"invalid operator '{effectiveOperator}'; expected one of {string.Join(", ", Operators.Keys.OrderBy(k => k, StringComparer.Ordinal))}",
                        nameof(operatorName));
                }
                if (TwoOperandOperators.Contains(effectiveOperator))
                {
                    if (formula2 is null)
                    {
                        throw new ArgumentException($"{effectiveOperator} validation needs formula2", nameof(formula2));
                    }
                }
                else if (formula2 is not null)
                {
                    throw new ArgumentException("formula2 is only used with between or not_between", nameof(formula2));
                }
            }

            if (formula1 is null)
            {
                throw new ArgumentException($"{type} validation needs formula1", nameof(formula1));
            }
            string text1 = OperandText(formula1, "formula1");
            string? text2 = formula2 is null ? null : OperandText(formula2, "formula2");
            if (type == "list" && !text1.StartsWith('"') && HasTopLevelComma(text1))
            {
                throw new ArgumentException(
                    "a literal list must be wrapped in double quotes; a range or formula has commas only inside function arguments",
                    nameof(formula1));
            }
            if (type == "list" && text1.StartsWith('"'))
            {
                if (text1.Length < 2 || !text1.EndsWith('"'))
                {
                    throw new ArgumentException("a literal list must be wrapped in double quotes", nameof(formula1));
                }
                if (text1.Length - 2 > MaxListLength)
                {
                    throw new ArgumentException($"a literal list may be at most {MaxListLength} characters", nameof(formula1));
                }
            }

            Type = type;
            Sqref = normalizedSqref;
            Formula1 = text1;
            Formula2 = text2;
            Operator = effectiveOperator;
            AllowBlank = allowBlank;
            ShowDropDown = showDropDown;
            ShowInputMessage = showInputMessage;
            PromptTitle = promptTitle;
            Prompt = prompt;
            ShowErrorMessage = showErrorMessage;
            ErrorTitle = errorTitle;
            Error = error;
            ErrorStyle = errorStyle;
            ImeMode = imeMode;
        }

        /// <summary>User-facing type: <c>list</c>, <c>whole</c>, <c>decimal</c>, <c>date</c>, <c>time</c>, <c>text_length</c> or <c>custom</c>.</summary>
        public string Type { get; }

        /// <summary>The OOXML spelling of <see cref="Type"/> (<c>textLength</c> for <c>text_length</c>).</summary>
        public string OoxmlType => ValidationTypes[Type];

        /// <summary>Space-separated A1 ranges the rule applies to.</summary>
        public string Sqref { get; }

        /// <summary>Normalized formula1 text.</summary>
        public string Formula1 { get; }

        /// <summary>Normalized formula2 text, or <c>null</c>.</summary>
        public string? Formula2 { get; }

        /// <summary>User-facing operator name, or <c>null</c> for list/custom rules.</summary>
        public string? Operator { get; }

        public bool AllowBlank { get; }

        /// <summary>Whether the in-cell dropdown arrow is shown (list rules only).</summary>
        public bool ShowDropDown { get; }

        public bool ShowInputMessage { get; }
        public string? PromptTitle { get; }
        public string? Prompt { get; }
        public bool ShowErrorMessage { get; }
        public string? ErrorTitle { get; }
        public string? Error { get; }
        public string ErrorStyle { get; }
        public string? ImeMode { get; }

        /// <summary>openpyxl's raw OOXML flag: true hides the in-cell list (inverse of <see cref="ShowDropDown"/>).</summary>
        public bool ShowDropDownXml => !ShowDropDown;

        internal string OoxmlOperator => Operator is null ? string.Empty : Operators[Operator];

        internal static string NormalizeSqrefText(string sqref)
        {
            if (sqref is null)
            {
                throw new ArgumentException("sqref must be an A1 range or a list of A1 ranges", nameof(sqref));
            }
            string[] parts = sqref.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0)
            {
                throw new ArgumentException("sqref must name at least one cell range", nameof(sqref));
            }
            foreach (string part in parts)
            {
                A1Reference.ParseRangeBounds(part);
            }
            return string.Join(" ", parts);
        }

        internal static string NormalizeSqrefList(IEnumerable<string> sqref)
        {
            if (sqref is null)
            {
                throw new ArgumentException("sqref must be an A1 range or a list of A1 ranges", nameof(sqref));
            }
            var parts = new List<string>();
            foreach (string part in sqref)
            {
                if (part is null)
                {
                    throw new ArgumentException("sqref must be an A1 range or a list of A1 ranges", nameof(sqref));
                }
                A1Reference.ParseRangeBounds(part);
                parts.Add(part);
            }
            if (parts.Count == 0)
            {
                throw new ArgumentException("sqref must name at least one cell range", nameof(sqref));
            }
            return string.Join(" ", parts);
        }

        private static void CheckValidationText(string? value, string kind, int limit)
        {
            if (value is null)
            {
                return;
            }
            if (value.Length > limit)
            {
                throw new ArgumentException($"{kind} must be at most {limit} characters", kind);
            }
        }

        private static string OperandText(object value, string kind)
        {
            switch (value)
            {
                case bool:
                    throw new ArgumentException($"{kind} must be a number, date, time, string or formula", kind);
                case TimeSpan time:
                    return ValidationNumberText((time.Hours * 3600 + time.Minutes * 60 + time.Seconds) / 86400.0);
                case TimeOnly timeOnly:
                    return ValidationNumberText((timeOnly.Hour * 3600 + timeOnly.Minute * 60 + timeOnly.Second) / 86400.0);
                case DateTime dateTime:
                    return ValidationNumberText(ExcelDateSerial(dateTime));
                case DateTimeOffset dateTimeOffset:
                    return ValidationNumberText(ExcelDateSerial(dateTimeOffset.DateTime));
                case DateOnly date:
                    return ValidationNumberText(ExcelDateSerial(date.ToDateTime(TimeOnly.MinValue)));
                case sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal:
                    return ValidationNumberText(Convert.ToDouble(value, CultureInfo.InvariantCulture));
                case string text:
                    if (text.Length == 0)
                    {
                        throw new ArgumentException($"{kind} must not be empty", kind);
                    }
                    return text.StartsWith('=') ? text[1..] : text;
                default:
                    throw new ArgumentException($"{kind} must be a number, date, time, string or formula", kind);
            }
        }

        internal static double ExcelDateSerial(DateTime value)
        {
            DateTime naive = DateTime.SpecifyKind(value, DateTimeKind.Unspecified);
            DateTime epoch = naive < new DateTime(1900, 3, 1) ? new DateTime(1899, 12, 31) : new DateTime(1899, 12, 30);
            return (naive - epoch).TotalSeconds / 86400.0;
        }

        private static string ValidationNumberText(double number)
        {
            if (double.IsFinite(number) && number == Math.Truncate(number) && Math.Abs(number) < 9e18)
            {
                return ((long)number).ToString(CultureInfo.InvariantCulture);
            }
            return number.ToString("R", CultureInfo.InvariantCulture);
        }

        private static bool HasTopLevelComma(string text)
        {
            int depth = 0;
            char? quote = null;
            foreach (char character in text)
            {
                if (quote is not null)
                {
                    if (character == quote.Value)
                    {
                        quote = null;
                    }
                }
                else if (character is '"' or '\'')
                {
                    quote = character;
                }
                else if (character == '(')
                {
                    depth++;
                }
                else if (character == ')')
                {
                    depth--;
                }
                else if (character == ',' && depth <= 0)
                {
                    return true;
                }
            }
            return false;
        }
    }

    internal static class DataValidationXml
    {
        public static string BuildDataValidationsXml(DataValidation[] validations)
        {
            if (validations.Length == 0)
            {
                return string.Empty;
            }
            var builder = new StringBuilder();
            builder.Append("<dataValidations count=\"").Append(validations.Length).Append("\">");
            foreach (DataValidation rule in validations)
            {
                AppendRule(builder, rule);
            }
            builder.Append("</dataValidations>");
            return builder.ToString();
        }

        private static void AppendRule(StringBuilder builder, DataValidation rule)
        {
            builder.Append("<dataValidation type=\"").Append(rule.OoxmlType).Append('"');
            if (rule.ErrorStyle != "stop")
            {
                builder.Append(" errorStyle=\"").Append(rule.ErrorStyle).Append('"');
            }
            if (rule.Operator is not null && rule.Operator != "between")
            {
                builder.Append(" operator=\"").Append(rule.OoxmlOperator).Append('"');
            }
            builder.Append(" allowBlank=\"").Append(rule.AllowBlank ? "1" : "0").Append('"');
            if (rule.ShowInputMessage)
            {
                builder.Append(" showInputMessage=\"1\"");
            }
            if (rule.ShowErrorMessage)
            {
                builder.Append(" showErrorMessage=\"1\"");
            }
            if (!rule.ShowDropDown)
            {
                builder.Append(" showDropDown=\"1\"");
            }
            if (!string.IsNullOrEmpty(rule.ErrorTitle))
            {
                builder.Append(" errorTitle=\"").Append(EscapeAttr(rule.ErrorTitle)).Append('"');
            }
            if (!string.IsNullOrEmpty(rule.Error))
            {
                builder.Append(" error=\"").Append(EscapeAttr(rule.Error)).Append('"');
            }
            if (!string.IsNullOrEmpty(rule.PromptTitle))
            {
                builder.Append(" promptTitle=\"").Append(EscapeAttr(rule.PromptTitle)).Append('"');
            }
            if (!string.IsNullOrEmpty(rule.Prompt))
            {
                builder.Append(" prompt=\"").Append(EscapeAttr(rule.Prompt)).Append('"');
            }
            builder.Append(" sqref=\"").Append(rule.Sqref).Append("\">");
            builder.Append("<formula1>").Append(EscapeText(rule.Formula1)).Append("</formula1>");
            if (rule.Formula2 is not null)
            {
                builder.Append("<formula2>").Append(EscapeText(rule.Formula2)).Append("</formula2>");
            }
            builder.Append("</dataValidation>");
        }

        private static string EscapeText(string value)
            => value
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;");

        private static string EscapeAttr(string value)
            => EscapeText(value)
                .Replace("\"", "&quot;")
                .Replace("\n", "&#10;");
    }

    /// <summary>
    /// XLSB data validations (`BrtBeginDVals`/`BrtDVal`/`BrtEndDVals`), ported
    /// from xlspy's `_xlsb_validation`. Operands are compiled with the BIFF12
    /// formula compiler relative to the first range's top-left cell.
    /// </summary>
    internal static class DataValidationBinary
    {
        private static readonly Dictionary<string, uint> TypeCodes = new(StringComparer.Ordinal)
        {
            ["whole"] = 1,
            ["decimal"] = 2,
            ["list"] = 3,
            ["date"] = 4,
            ["time"] = 5,
            ["text_length"] = 6,
            ["custom"] = 7,
        };

        private static readonly Dictionary<string, uint> ErrorStyleCodes = new(StringComparer.Ordinal)
        {
            ["stop"] = 0,
            ["warning"] = 1,
            ["information"] = 2,
        };

        private static readonly Dictionary<string, uint> OperatorCodes = new(StringComparer.Ordinal)
        {
            ["between"] = 0,
            ["not_between"] = 1,
            ["equal"] = 2,
            ["not_equal"] = 3,
            ["greater_than"] = 4,
            ["less_than"] = 5,
            ["greater_than_or_equal"] = 6,
            ["less_than_or_equal"] = 7,
        };

        public static byte[] BuildValidationsBin(DataValidation[] rules, XlsbFormulaContext context)
        {
            if (rules.Length == 0)
            {
                return Array.Empty<byte>();
            }
            using var output = new MemoryStream();
            using (var begin = new MemoryStream())
            {
                WriteUInt16(begin, 0);
                WriteUInt32(begin, 0);
                WriteUInt32(begin, 0);
                WriteUInt32(begin, 0);
                WriteUInt32(begin, (uint)rules.Length);
                TableRules.WriteBrtRecord(output, 0x23D, begin.ToArray());
            }
            foreach (DataValidation rule in rules)
            {
                TableRules.WriteBrtRecord(output, 0x40, BuildRulePayload(rule, context));
            }
            TableRules.WriteBrtRecord(output, 0x23E, Array.Empty<byte>());
            return output.ToArray();
        }

        private static byte[] BuildRulePayload(DataValidation rule, XlsbFormulaContext context)
        {
            var ranges = rule.Sqref
                .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)
                .Select(part => A1Reference.ParseRangeBounds(part))
                .ToArray();
            using var payload = new MemoryStream();
            WriteUInt32(payload, RuleFlags(rule));
            WriteUInt32(payload, (uint)ranges.Length);
            foreach (var range in ranges)
            {
                WriteUInt32(payload, (uint)range.FirstRow);
                WriteUInt32(payload, (uint)range.LastRow);
                WriteUInt32(payload, (uint)range.FirstColumn);
                WriteUInt32(payload, (uint)range.LastColumn);
            }
            WriteNullableWide(payload, rule.ErrorTitle);
            WriteNullableWide(payload, rule.Error);
            WriteNullableWide(payload, rule.PromptTitle);
            WriteNullableWide(payload, rule.Prompt);

            var first = ranges[0];
            // A list range is a reference; the other operands are values.
            string operand = rule.Type == "list" ? "R" : "V";
            foreach (string? text in new[] { rule.Formula1, rule.Formula2 })
            {
                if (text is null)
                {
                    payload.Write(new byte[8], 0, 8);
                }
                else
                {
                    byte[] parsed = XlsbFormulaCompiler.Compile(
                        text,
                        context,
                        sheet: null,
                        originColumn: first.FirstColumn,
                        originRow: first.FirstRow,
                        cellRelative: true,
                        operand: operand);
                    payload.Write(parsed, 0, parsed.Length);
                }
            }
            return payload.ToArray();
        }

        private static uint RuleFlags(DataValidation rule)
        {
            uint flags = TypeCodes[rule.Type] | (ErrorStyleCodes[rule.ErrorStyle] << 4);
            if (rule.Type == "list" && rule.Formula1.StartsWith('"'))
            {
                flags |= 0x80; // fStrLookup: formula1 is a quoted literal list
            }
            if (rule.AllowBlank)
            {
                flags |= 0x100;
            }
            if (!rule.ShowDropDown)
            {
                flags |= 0x200; // fSuppressCombo
            }
            if (rule.ShowInputMessage)
            {
                flags |= 1u << 18;
            }
            if (rule.ShowErrorMessage)
            {
                flags |= 1u << 19;
            }
            if (rule.Operator is not null)
            {
                flags |= OperatorCodes[rule.Operator] << 20;
            }
            return flags;
        }

        private static void WriteNullableWide(Stream stream, string? value)
        {
            if (string.IsNullOrEmpty(value))
            {
                WriteUInt32(stream, 0xFFFFFFFFu);
                return;
            }
            byte[] wide = XlsbFormulaContext.WideString(value);
            stream.Write(wide, 0, wide.Length);
        }

        private static void WriteUInt16(Stream stream, ushort value)
        {
            Span<byte> bytes = stackalloc byte[2];
            BinaryPrimitives.WriteUInt16LittleEndian(bytes, value);
            stream.Write(bytes);
        }

        private static void WriteUInt32(Stream stream, uint value)
        {
            Span<byte> bytes = stackalloc byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
            stream.Write(bytes);
        }
    }
}
