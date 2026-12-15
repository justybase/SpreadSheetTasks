using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace SpreadSheetTasks
{
    /// <summary>
    /// Base class for conditional-formatting rules passed in
    /// <see cref="SheetOptions.ConditionalFormats"/>. The concrete rule classes
    /// mirror xlspy's <c>CellIsRule</c>, <c>FormulaRule</c>,
    /// <c>ColorScaleRule</c>, <c>DataBarRule</c>, <c>IconSetRule</c>,
    /// <c>TopBottomRule</c>, <c>AboveAverageRule</c>, <c>TextRule</c>,
    /// <c>DuplicateRule</c>, <c>TimePeriodRule</c> and <c>BlanksRule</c>.
    /// </summary>
    public abstract class ConditionalFormatRule
    {
        /// <summary>Space-separated A1 ranges the rule applies to (e.g. <c>"A1:A10"</c> or <c>"A1:A10 C1:C10"</c>).</summary>
        public string Sqref { get; }

        /// <summary>Explicit rule priority (positive); automatic priorities are assigned in rule order when null.</summary>
        public int? Priority { get; }

        /// <summary>The OOXML rule type (for example <c>cellIs</c>, <c>expression</c>, <c>colorScale</c>).</summary>
        public abstract string Type { get; }

        internal virtual DifferentialStyle? DxfStyle => null;
        internal virtual bool? StopIfTrueValue => null;

        protected ConditionalFormatRule(string sqref, int? priority)
        {
            Sqref = ConditionalFormattingValidation.ValidateSqref(sqref, nameof(sqref));
            Priority = ConditionalFormattingValidation.ValidatePriority(priority, nameof(priority));
        }
    }

    /// <summary>A <c>cellIs</c> conditional-formatting rule.</summary>
    public sealed class CellIsRule : ConditionalFormatRule
    {
        private readonly string[] _formula;

        public string Operator { get; }
        public IReadOnlyList<string> Formula => _formula;
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => "cellIs";

        public CellIsRule(string sqref, string operatorName, IEnumerable<string> formula,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            Operator = ConditionalFormattingValidation.ValidateOperator(operatorName);
            _formula = ConditionalFormattingValidation.NormalizeFormula(formula);
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        public CellIsRule(string sqref, string operatorName, string formula,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : this(sqref, operatorName, new[] { formula }, dxf, stopIfTrue, priority)
        {
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>An <c>expression</c> (formula) conditional-formatting rule.</summary>
    public sealed class FormulaRule : ConditionalFormatRule
    {
        private readonly string[] _formula;

        public IReadOnlyList<string> Formula => _formula;
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => "expression";

        public FormulaRule(string sqref, IEnumerable<string> formula,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            _formula = ConditionalFormattingValidation.NormalizeFormula(formula);
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        public FormulaRule(string sqref, string formula,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : this(sqref, new[] { formula }, dxf, stopIfTrue, priority)
        {
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>
    /// A <c>cfvo</c> data-bar or color-scale threshold, mirroring xlspy's
    /// <c>FormatObject</c>. <see cref="Type"/> is one of <c>min</c>, <c>max</c>,
    /// <c>num</c>, <c>percent</c>, <c>percentile</c> or <c>formula</c>.
    /// </summary>
    public sealed record FormatObject
    {
        public string Type { get; }
        public object? Value { get; }

        public FormatObject(string type, object? value = null)
        {
            if (type is null || !ConditionalFormattingValidation.FormatObjectTypes.Contains(type))
            {
                throw new ArgumentException(
                    $"invalid format object type '{type}'; expected one of {string.Join(", ", ConditionalFormattingValidation.FormatObjectTypes.OrderBy(k => k, StringComparer.Ordinal))}.",
                    nameof(type));
            }
            if (value is not null)
            {
                bool valid = value is string
                    or sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal;
                if (!valid)
                {
                    throw new ArgumentException("value must be a string, number, or null.", nameof(value));
                }
            }
            Type = type;
            Value = value;
        }

        internal string ValueText()
        {
            return Value switch
            {
                null => string.Empty,
                string text => text,
                double number => Color.FormatNumber(number),
                float number => Color.FormatNumber(number),
                decimal number => number.ToString(CultureInfo.InvariantCulture),
                IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture) ?? string.Empty,
                _ => Convert.ToString(Value, CultureInfo.InvariantCulture) ?? string.Empty,
            };
        }
    }

    /// <summary>A two- or three-color scale conditional-formatting rule.</summary>
    public sealed class ColorScaleRule : ConditionalFormatRule
    {
        private readonly Color[] _colors;

        public FormatObject? Minimum { get; }
        public FormatObject? Midpoint { get; }
        public FormatObject? Maximum { get; }
        public IReadOnlyList<Color> Colors => _colors;
        public override string Type => "colorScale";

        public ColorScaleRule(string sqref, FormatObject? minimum, FormatObject? midpoint,
            FormatObject? maximum, IEnumerable<Color> colors, int? priority = null)
            : base(sqref, priority)
        {
            if (colors is null)
            {
                throw new ArgumentNullException(nameof(colors));
            }
            if (colors.Any(color => color is null))
            {
                throw new ArgumentException("colors must not contain null entries.", nameof(colors));
            }
            _colors = colors.ToArray();
            int expected = midpoint is null ? 2 : 3;
            if (_colors.Length != expected)
            {
                throw new ArgumentException(
                    $"expected {expected} colors for a {(expected == 2 ? "2" : "3")}-color scale.", nameof(colors));
            }
            Minimum = minimum;
            Midpoint = midpoint;
            Maximum = maximum;
        }
    }

    /// <summary>A data-bar conditional-formatting rule.</summary>
    public sealed class DataBarRule : ConditionalFormatRule
    {
        public FormatObject? Minimum { get; }
        public FormatObject? Maximum { get; }
        public Color Color { get; }
        public bool? ShowValue { get; }
        public int? MinLength { get; }
        public int? MaxLength { get; }
        public override string Type => "dataBar";

        public DataBarRule(string sqref, FormatObject? minimum, FormatObject? maximum, Color color,
            bool? showValue = null, int? minLength = null, int? maxLength = null, int? priority = null)
            : base(sqref, priority)
        {
            if (color is null)
            {
                throw new ArgumentException("color is required.", nameof(color));
            }
            if (minLength is < 0)
            {
                throw new ArgumentException("min_length must be >= 0.", nameof(minLength));
            }
            if (maxLength is < 0)
            {
                throw new ArgumentException("max_length must be >= 0.", nameof(maxLength));
            }
            Minimum = minimum;
            Maximum = maximum;
            Color = color;
            ShowValue = showValue;
            MinLength = minLength;
            MaxLength = maxLength;
        }
    }

    /// <summary>An icon-set conditional-formatting rule.</summary>
    public sealed class IconSetRule : ConditionalFormatRule
    {
        private readonly object[] _values;

        public string IconStyle { get; }
        public IReadOnlyList<object> Values => _values;
        public string CfvoType { get; }
        public bool? ShowValue { get; }
        public bool? Percent { get; }
        public bool? Reverse { get; }
        public bool? StopIfTrue { get; }
        public override string Type => "iconSet";

        public IconSetRule(string sqref, string iconStyle, IEnumerable<object> values,
            string cfvoType = "percent", bool? showValue = null, bool? percent = null,
            bool? reverse = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            if (iconStyle is null || !ConditionalFormattingValidation.IconSets.Contains(iconStyle))
            {
                throw new ArgumentException($"invalid icon set '{iconStyle}'.", nameof(iconStyle));
            }
            if (values is null)
            {
                throw new ArgumentNullException(nameof(values));
            }
            _values = values.ToArray();
            if (_values.Length == 0)
            {
                throw new ArgumentException("an icon set rule needs at least one value.", nameof(values));
            }
            foreach (object value in _values)
            {
                bool valid = value is string
                    or sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal;
                if (!valid)
                {
                    throw new ArgumentException("icon set values must be numbers or formulas.", nameof(values));
                }
            }
            if (cfvoType is null || !ConditionalFormattingValidation.CfvoTypes.Contains(cfvoType))
            {
                throw new ArgumentException($"invalid icon set value type '{cfvoType}'.", nameof(cfvoType));
            }
            if (cfvoType != "formula")
            {
                if (_values.Any(value => value is string))
                {
                    throw new ArgumentException("string values require cfvo_type='formula'.", nameof(values));
                }
            }
            else if (_values.Any(value => value is not string))
            {
                throw new ArgumentException("cfvo_type='formula' requires string values.", nameof(values));
            }
            IconStyle = iconStyle;
            CfvoType = cfvoType;
            ShowValue = showValue;
            Percent = percent;
            Reverse = reverse;
            StopIfTrue = stopIfTrue;
        }

        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>A top/bottom <c>rank</c> (<c>top10</c>) conditional-formatting rule.</summary>
    public sealed class TopBottomRule : ConditionalFormatRule
    {
        public int Rank { get; }
        public bool Percent { get; }
        public bool Bottom { get; }
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => "top10";

        public TopBottomRule(string sqref, int rank = 10, bool percent = false, bool bottom = false,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            int maxRank = percent ? 100 : 1000;
            if (rank < 1 || rank > maxRank)
            {
                throw new ArgumentException($"rank must be 1-{maxRank}{(percent ? " with percent=true" : string.Empty)}.", nameof(rank));
            }
            Rank = rank;
            Percent = percent;
            Bottom = bottom;
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>An <c>aboveAverage</c> conditional-formatting rule.</summary>
    public sealed class AboveAverageRule : ConditionalFormatRule
    {
        public bool Below { get; }
        public bool EqualAverage { get; }
        public int? StdDev { get; }
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => "aboveAverage";

        public AboveAverageRule(string sqref, bool below = false, bool equalAverage = false,
            int? stdDev = null, DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            if (stdDev is not null && (stdDev < 1 || stdDev > 3))
            {
                throw new ArgumentException("std_dev must be 1, 2 or 3.", nameof(stdDev));
            }
            Below = below;
            EqualAverage = equalAverage;
            StdDev = stdDev;
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>A text (<c>containsText</c>) conditional-formatting rule.</summary>
    public sealed class TextRule : ConditionalFormatRule
    {
        public string Operator { get; }
        public string Text { get; }
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => Operator == "contains" ? "containsText" : Operator;

        public TextRule(string sqref, string operatorName, string text,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            if (operatorName is null || !ConditionalFormattingValidation.TextOperators.Contains(operatorName))
            {
                throw new ArgumentException(
                    $"operator must be one of {string.Join(", ", ConditionalFormattingValidation.TextOperators.OrderBy(k => k, StringComparer.Ordinal))}.",
                    nameof(operatorName));
            }
            if (string.IsNullOrEmpty(text))
            {
                throw new ArgumentException("text must be a non-empty string.", nameof(text));
            }
            if (text.Length > 255)
            {
                throw new ArgumentException("text must be at most 255 characters.", nameof(text));
            }
            Operator = operatorName;
            Text = text;
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>A duplicate/unique values conditional-formatting rule.</summary>
    public sealed class DuplicateRule : ConditionalFormatRule
    {
        public bool Unique { get; }
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => Unique ? "uniqueValues" : "duplicateValues";

        public DuplicateRule(string sqref, bool unique = false,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            Unique = unique;
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>A <c>timePeriod</c> conditional-formatting rule.</summary>
    public sealed class TimePeriodRule : ConditionalFormatRule
    {
        public string Period { get; }
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => "timePeriod";

        public TimePeriodRule(string sqref, string period,
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            if (period is null || !ConditionalFormattingValidation.TimePeriods.Contains(period))
            {
                throw new ArgumentException(
                    $"period must be one of {string.Join(", ", ConditionalFormattingValidation.TimePeriods.OrderBy(k => k, StringComparer.Ordinal))}.",
                    nameof(period));
            }
            Period = period;
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    /// <summary>A blank/error (<c>containsBlanks</c>) conditional-formatting rule.</summary>
    public sealed class BlanksRule : ConditionalFormatRule
    {
        public string Kind { get; }
        public DifferentialStyle? Dxf { get; }
        public bool? StopIfTrue { get; }
        public override string Type => Kind switch
        {
            "blanks" => "containsBlanks",
            "no_blanks" => "notContainsBlanks",
            "errors" => "containsErrors",
            "no_errors" => "notContainsErrors",
            _ => throw new InvalidOperationException($"Unknown blank rule kind '{Kind}'."),
        };

        public BlanksRule(string sqref, string kind = "blanks",
            DifferentialStyle? dxf = null, bool? stopIfTrue = null, int? priority = null)
            : base(sqref, priority)
        {
            if (kind is null || !ConditionalFormattingValidation.BlankKinds.Contains(kind))
            {
                throw new ArgumentException(
                    $"kind must be one of {string.Join(", ", ConditionalFormattingValidation.BlankKinds.OrderBy(k => k, StringComparer.Ordinal))}.",
                    nameof(kind));
            }
            Kind = kind;
            Dxf = dxf;
            StopIfTrue = stopIfTrue;
        }

        internal override DifferentialStyle? DxfStyle => Dxf;
        internal override bool? StopIfTrueValue => StopIfTrue;
    }

    internal static class ConditionalFormattingValidation
    {
        internal static readonly HashSet<string> CellIsOperators = new(StringComparer.Ordinal)
        {
            "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan",
            "greaterThanOrEqual", "lessThanOrEqual",
            "containsText", "notContains", "beginsWith", "endsWith",
        };

        internal static readonly HashSet<string> FormatObjectTypes = new(StringComparer.Ordinal)
        {
            "min", "max", "num", "percent", "percentile", "formula",
        };

        internal static readonly HashSet<string> CfvoTypes = new(StringComparer.Ordinal)
        {
            "num", "percent", "percentile", "formula",
        };

        internal static readonly HashSet<string> IconSets = new(StringComparer.Ordinal)
        {
            "3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2",
            "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack",
            "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters",
        };

        internal static readonly HashSet<string> TextOperators = new(StringComparer.Ordinal)
        {
            "contains", "notContains", "beginsWith", "endsWith",
        };

        internal static readonly HashSet<string> TimePeriods = new(StringComparer.Ordinal)
        {
            "today", "yesterday", "tomorrow", "last7Days", "thisWeek", "lastWeek",
            "nextWeek", "thisMonth", "lastMonth", "nextMonth",
        };

        internal static readonly HashSet<string> BlankKinds = new(StringComparer.Ordinal)
        {
            "blanks", "no_blanks", "errors", "no_errors",
        };

        internal static string ValidateSqref(string sqref, string parameterName)
        {
            if (sqref is null)
            {
                throw new ArgumentException("invalid sqref; expected an A1 range or a list of A1 ranges.", parameterName);
            }
            string[] parts = sqref.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0)
            {
                throw new ArgumentException("invalid sqref; expected an A1 range or a list of A1 ranges.", parameterName);
            }
            foreach (string part in parts)
            {
                A1Reference.ParseRangeBounds(part);
            }
            return sqref;
        }

        internal static int? ValidatePriority(int? priority, string parameterName)
        {
            if (priority is not null && priority <= 0)
            {
                throw new ArgumentException("priority must be a positive int.", parameterName);
            }
            return priority;
        }

        internal static string ValidateOperator(string? operatorName)
        {
            if (operatorName is null || !CellIsOperators.Contains(operatorName))
            {
                throw new ArgumentException(
                    $"invalid operator '{operatorName}'; expected one of {string.Join(", ", CellIsOperators.OrderBy(k => k, StringComparer.Ordinal))}.",
                    nameof(operatorName));
            }
            return operatorName;
        }

        internal static string[] NormalizeFormula(IEnumerable<string>? formula)
        {
            if (formula is null)
            {
                throw new ArgumentNullException(nameof(formula));
            }
            string[] result = formula.ToArray();
            if (result.Any(item => item is null))
            {
                throw new ArgumentException("formula entries must be strings.", nameof(formula));
            }
            return result;
        }

        internal static bool IsEmptyFont(Font font)
        {
            return font.Name is null && font.Size is null && font.Bold is null && font.Italic is null
                && font.Strike is null && font.Underline is null && font.VertAlign is null
                && font.Color is null && font.Charset is null && font.Family is null
                && font.Scheme is null && font.Outline is null && font.Shadow is null
                && font.Condense is null && font.Extend is null;
        }

        internal static bool IsSupportedRule(ConditionalFormatRule rule)
            => rule is CellIsRule or FormulaRule or ColorScaleRule or DataBarRule or IconSetRule
                or TopBottomRule or AboveAverageRule or TextRule or DuplicateRule or TimePeriodRule
                or BlanksRule;
    }

    /// <summary>Renders conditional-formatting rules and differential styles as SpreadsheetML.</summary>
    internal static class ConditionalFormattingXml
    {
        internal const string TextTemplateContains = "NOT(ISERROR(SEARCH({t},{c})))";
        internal const string TextTemplateNotContains = "ISERROR(SEARCH({t},{c}))";
        internal const string TextTemplateBeginsWith = "LEFT({c},LEN({t}))={t}";
        internal const string TextTemplateEndsWith = "RIGHT({c},LEN({t}))={t}";

        internal static readonly Dictionary<string, string> TimePeriodFormulas = new(StringComparer.Ordinal)
        {
            ["today"] = "FLOOR({c},1)=TODAY()",
            ["yesterday"] = "FLOOR({c},1)=TODAY()-1",
            ["tomorrow"] = "FLOOR({c},1)=TODAY()+1",
            ["last7Days"] = "AND(TODAY()-FLOOR({c},1)<=6,FLOOR({c},1)<=TODAY())",
            ["thisWeek"] = "AND(TODAY()-ROUNDDOWN({c},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({c},0)-TODAY()<=7-WEEKDAY(TODAY()))",
            ["lastWeek"] = "AND(TODAY()-ROUNDDOWN({c},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({c},0)<(WEEKDAY(TODAY())+7))",
            ["nextWeek"] = "AND(ROUNDDOWN({c},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({c},0)-TODAY()<(15-WEEKDAY(TODAY())))",
            ["thisMonth"] = "AND(MONTH({c})=MONTH(TODAY()),YEAR({c})=YEAR(TODAY()))",
            ["lastMonth"] = "AND(MONTH({c})=MONTH(EDATE(TODAY(),0-1)),YEAR({c})=YEAR(EDATE(TODAY(),0-1)))",
            ["nextMonth"] = "AND(MONTH({c})=MONTH(EDATE(TODAY(),0+1)),YEAR({c})=YEAR(EDATE(TODAY(),0+1)))",
        };

        internal static readonly Dictionary<string, (string Type, string Operator, string Template)> TextRules =
            new(StringComparer.Ordinal)
            {
                ["contains"] = ("containsText", "containsText", TextTemplateContains),
                ["notContains"] = ("notContainsText", "notContains", TextTemplateNotContains),
                ["beginsWith"] = ("beginsWith", "beginsWith", TextTemplateBeginsWith),
                ["endsWith"] = ("endsWith", "endsWith", TextTemplateEndsWith),
            };

        internal static readonly Dictionary<string, (string Type, string Template)> BlankRules =
            new(StringComparer.Ordinal)
            {
                ["blanks"] = ("containsBlanks", "LEN(TRIM({c}))=0"),
                ["no_blanks"] = ("notContainsBlanks", "LEN(TRIM({c}))>0"),
                ["errors"] = ("containsErrors", "ISERROR({c})"),
                ["no_errors"] = ("notContainsErrors", "NOT(ISERROR({c}))"),
            };

        internal static string BuildSheetXml(
            IReadOnlyList<ConditionalFormatRule> rules,
            Func<ConditionalFormatRule, int> claimPriority,
            Func<DifferentialStyle, int> registerDxf)
        {
            if (rules.Count == 0)
            {
                return string.Empty;
            }

            var groups = new List<(string Sqref, List<ConditionalFormatRule> Rules)>();
            var groupIndex = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (ConditionalFormatRule rule in rules)
            {
                if (!groupIndex.TryGetValue(rule.Sqref, out int index))
                {
                    index = groups.Count;
                    groupIndex[rule.Sqref] = index;
                    groups.Add((rule.Sqref, new List<ConditionalFormatRule>()));
                }
                groups[index].Rules.Add(rule);
            }

            var builder = new StringBuilder();
            foreach (var (sqref, groupRules) in groups)
            {
                builder.Append("<conditionalFormatting sqref=\"").Append(EscapeAttribute(sqref)).Append("\">");
                foreach (ConditionalFormatRule rule in groupRules)
                {
                    builder.Append(BuildRuleXml(rule, claimPriority(rule), registerDxf));
                }
                builder.Append("</conditionalFormatting>");
            }
            return builder.ToString();
        }

        private static string BuildRuleXml(ConditionalFormatRule rule, int priority,
            Func<DifferentialStyle, int> registerDxf)
        {
            string stop = rule.StopIfTrueValue == true ? " stopIfTrue=\"1\"" : string.Empty;
            string dxfPart = string.Empty;
            if (rule.DxfStyle is { } dxf)
            {
                dxfPart = $" dxfId=\"{registerDxf(dxf)}\"";
            }

            return rule switch
            {
                CellIsRule cellIs => BuildCellIsXml(cellIs, priority, dxfPart, stop),
                FormulaRule formula => BuildFormulaXml(formula, priority, dxfPart, stop),
                ColorScaleRule colorScale => BuildColorScaleXml(colorScale, priority),
                DataBarRule dataBar => BuildDataBarXml(dataBar, priority),
                IconSetRule iconSet => BuildIconSetXml(iconSet, priority, stop),
                TopBottomRule topBottom => BuildTopBottomXml(topBottom, priority, dxfPart, stop),
                AboveAverageRule aboveAverage => BuildAboveAverageXml(aboveAverage, priority, dxfPart, stop),
                TextRule text => BuildTextXml(text, priority, dxfPart, stop),
                DuplicateRule duplicate => BuildDuplicateXml(duplicate, priority, dxfPart, stop),
                TimePeriodRule timePeriod => BuildTimePeriodXml(timePeriod, priority, dxfPart, stop),
                BlanksRule blanks => BuildBlanksXml(blanks, priority, dxfPart, stop),
                _ => throw new ArgumentException(
                    $"unsupported conditional formatting rule {rule.GetType().Name}."),
            };
        }

        private static string BuildCellIsXml(CellIsRule rule, int priority, string dxfPart, string stop)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule type=\"cellIs\" operator=\"").Append(rule.Operator)
                .Append("\" priority=\"").Append(priority.ToString(CultureInfo.InvariantCulture))
                .Append('"').Append(dxfPart).Append(stop).Append('>');
            foreach (string formula in rule.Formula)
            {
                builder.Append("<formula>").Append(EscapeText(formula)).Append("</formula>");
            }
            builder.Append("</cfRule>");
            return builder.ToString();
        }

        private static string BuildFormulaXml(FormulaRule rule, int priority, string dxfPart, string stop)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule type=\"expression\" priority=\"")
                .Append(priority.ToString(CultureInfo.InvariantCulture)).Append('"')
                .Append(dxfPart).Append(stop).Append('>');
            foreach (string formula in rule.Formula)
            {
                builder.Append("<formula>").Append(EscapeText(formula)).Append("</formula>");
            }
            builder.Append("</cfRule>");
            return builder.ToString();
        }

        private static string BuildColorScaleXml(ColorScaleRule rule, int priority)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule type=\"colorScale\" priority=\"")
                .Append(priority.ToString(CultureInfo.InvariantCulture)).Append("\"><colorScale>");
            FormatObject?[] cfvos = rule.Midpoint is null
                ? new[] { rule.Minimum, rule.Maximum }
                : new[] { rule.Minimum, rule.Midpoint, rule.Maximum };
            for (int i = 0; i < cfvos.Length; i++)
            {
                FormatObject? cfvo = cfvos[i];
                if (cfvo is not null)
                {
                    builder.Append(BuildFormatObjectXml(cfvo));
                }
                else
                {
                    builder.Append(i == 0 ? "<cfvo type=\"min\"/>" : "<cfvo type=\"max\"/>");
                }
            }
            foreach (Color color in rule.Colors)
            {
                builder.Append("<color rgb=\"").Append(ColorArgb(color)).Append("\"/>");
            }
            builder.Append("</colorScale></cfRule>");
            return builder.ToString();
        }

        private static string BuildDataBarXml(DataBarRule rule, int priority)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule type=\"dataBar\" priority=\"")
                .Append(priority.ToString(CultureInfo.InvariantCulture)).Append("\"><dataBar");
            if (rule.MinLength is int minLength)
            {
                builder.Append(" minLength=\"").Append(minLength.ToString(CultureInfo.InvariantCulture)).Append('"');
            }
            if (rule.MaxLength is int maxLength)
            {
                builder.Append(" maxLength=\"").Append(maxLength.ToString(CultureInfo.InvariantCulture)).Append('"');
            }
            if (rule.ShowValue is bool showValue)
            {
                builder.Append(" showValue=\"").Append(showValue ? '1' : '0').Append('"');
            }
            builder.Append('>');
            builder.Append(rule.Minimum is not null ? BuildFormatObjectXml(rule.Minimum) : "<cfvo type=\"min\"/>");
            builder.Append(rule.Maximum is not null ? BuildFormatObjectXml(rule.Maximum) : "<cfvo type=\"max\"/>");
            builder.Append("<color rgb=\"").Append(ColorArgb(rule.Color)).Append("\"/>");
            builder.Append("</dataBar></cfRule>");
            return builder.ToString();
        }

        private static string BuildIconSetXml(IconSetRule rule, int priority, string stop)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule type=\"iconSet\" priority=\"")
                .Append(priority.ToString(CultureInfo.InvariantCulture)).Append('"').Append(stop)
                .Append("><iconSet iconSet=\"").Append(rule.IconStyle).Append('"');
            if (rule.ShowValue is bool showValue)
            {
                builder.Append(" showValue=\"").Append(showValue ? '1' : '0').Append('"');
            }
            if (rule.Percent is bool percent)
            {
                builder.Append(" percent=\"").Append(percent ? '1' : '0').Append('"');
            }
            if (rule.Reverse is bool reverse)
            {
                builder.Append(" reverse=\"").Append(reverse ? '1' : '0').Append('"');
            }
            builder.Append('>');
            foreach (object value in rule.Values)
            {
                builder.Append(BuildFormatObjectXml(new FormatObject(rule.CfvoType, value)));
            }
            builder.Append("</iconSet></cfRule>");
            return builder.ToString();
        }

        private static string BuildTopBottomXml(TopBottomRule rule, int priority, string dxfPart, string stop)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule type=\"top10\" rank=\"").Append(rule.Rank.ToString(CultureInfo.InvariantCulture)).Append('"');
            if (rule.Percent) builder.Append(" percent=\"1\"");
            if (rule.Bottom) builder.Append(" bottom=\"1\"");
            builder.Append(" priority=\"").Append(priority.ToString(CultureInfo.InvariantCulture)).Append('"')
                .Append(dxfPart).Append(stop).Append("/>");
            return builder.ToString();
        }

        private static string BuildAboveAverageXml(AboveAverageRule rule, int priority, string dxfPart, string stop)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule type=\"aboveAverage\"");
            if (rule.Below) builder.Append(" aboveAverage=\"0\"");
            if (rule.EqualAverage) builder.Append(" equalAverage=\"1\"");
            if (rule.StdDev is int stdDev)
            {
                builder.Append(" stdDev=\"").Append(stdDev.ToString(CultureInfo.InvariantCulture)).Append('"');
            }
            builder.Append(" priority=\"").Append(priority.ToString(CultureInfo.InvariantCulture)).Append('"')
                .Append(dxfPart).Append(stop).Append("/>");
            return builder.ToString();
        }

        private static string BuildTextXml(TextRule rule, int priority, string dxfPart, string stop)
        {
            var (type, operatorName, template) = TextRules[rule.Operator];
            string corner = CornerCell(rule.Sqref);
            string quoted = "\"" + rule.Text.Replace("\"", "\"\"") + "\"";
            string formula = template.Replace("{t}", quoted).Replace("{c}", corner);
            return BuildExtraRuleXml(
                $"type=\"{type}\" operator=\"{operatorName}\" text=\"{EscapeAttribute(rule.Text)}\"",
                priority, dxfPart, stop, formula);
        }

        private static string BuildDuplicateXml(DuplicateRule rule, int priority, string dxfPart, string stop)
        {
            string type = rule.Unique ? "uniqueValues" : "duplicateValues";
            return BuildExtraRuleXml($"type=\"{type}\"", priority, dxfPart, stop, null);
        }

        private static string BuildTimePeriodXml(TimePeriodRule rule, int priority, string dxfPart, string stop)
        {
            string corner = CornerCell(rule.Sqref);
            string formula = TimePeriodFormulas[rule.Period].Replace("{c}", corner);
            return BuildExtraRuleXml(
                $"type=\"timePeriod\" timePeriod=\"{rule.Period}\"", priority, dxfPart, stop, formula);
        }

        private static string BuildBlanksXml(BlanksRule rule, int priority, string dxfPart, string stop)
        {
            var (type, template) = BlankRules[rule.Kind];
            string formula = template.Replace("{c}", CornerCell(rule.Sqref));
            return BuildExtraRuleXml($"type=\"{type}\"", priority, dxfPart, stop, formula);
        }

        private static string BuildExtraRuleXml(string attrs, int priority, string dxfPart, string stop,
            string? formula)
        {
            var builder = new StringBuilder();
            builder.Append("<cfRule ").Append(attrs)
                .Append(" priority=\"").Append(priority.ToString(CultureInfo.InvariantCulture)).Append('"')
                .Append(dxfPart).Append(stop);
            if (formula is null)
            {
                builder.Append("/>");
            }
            else
            {
                builder.Append("><formula>").Append(EscapeText(formula)).Append("</formula></cfRule>");
            }
            return builder.ToString();
        }

        private static string BuildFormatObjectXml(FormatObject cfvo)
        {
            var builder = new StringBuilder();
            builder.Append("<cfvo type=\"").Append(cfvo.Type).Append('"');
            if (cfvo.Value is not null)
            {
                builder.Append(" val=\"").Append(EscapeAttribute(cfvo.ValueText())).Append('"');
            }
            builder.Append("/>");
            return builder.ToString();
        }

        internal static string CornerCell(string sqref)
        {
            string firstPart = sqref.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)[0];
            var bounds = A1Reference.ParseRangeBounds(firstPart);
            return $"{UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)}{bounds.FirstRow + 1}";
        }

        private static string ColorArgb(Color color)
        {
            if (color?.Rgb is null)
            {
                throw new ArgumentException("CF colorScale/dataBar colors must be RGB colors.");
            }
            return color.Rgb;
        }

        internal static string EscapeText(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;");

        internal static string EscapeAttribute(string value) => EscapeText(value).Replace("\"", "&quot;");
    }

    /// <summary>
    /// Conditional formats as XLSB records (`BrtBeginConditionalFormatting`,
    /// `BrtBeginCFRule` and the `BrtDXF` payloads they reference), ported from
    /// xlspy's `_xlsb_cf`. Rule formulas are compiled relative to each range's
    /// top-left cell.
    /// </summary>
    internal static class ConditionalFormattingBinary
    {
        private const uint StopIfTrueFlag = 0x02;
        private const uint AboveFlag = 0x04;
        private const uint PercentFlag = 0x08;
        private const uint BottomFlag = 0x10;

        private static readonly Dictionary<string, uint> CellIsCodes = new(StringComparer.Ordinal)
        {
            ["between"] = 1,
            ["notBetween"] = 2,
            ["equal"] = 3,
            ["notEqual"] = 4,
            ["greaterThan"] = 5,
            ["lessThan"] = 6,
            ["greaterThanOrEqual"] = 7,
            ["lessThanOrEqual"] = 8,
        };

        private static readonly Dictionary<string, uint> TextOperatorCodes = new(StringComparer.Ordinal)
        {
            ["contains"] = 0,
            ["notContains"] = 1,
            ["beginsWith"] = 2,
            ["endsWith"] = 3,
        };

        private static readonly Dictionary<string, (uint Template, uint Param)> TimePeriods = new(StringComparer.Ordinal)
        {
            ["today"] = (0x0F, 0),
            ["yesterday"] = (0x11, 1),
            ["tomorrow"] = (0x10, 6),
            ["last7Days"] = (0x12, 2),
            ["thisWeek"] = (0x15, 3),
            ["lastWeek"] = (0x17, 4),
            ["nextWeek"] = (0x16, 7),
            ["thisMonth"] = (0x18, 9),
            ["lastMonth"] = (0x13, 5),
            ["nextMonth"] = (0x14, 8),
        };

        private static readonly Dictionary<string, uint> BlankTemplates = new(StringComparer.Ordinal)
        {
            ["blanks"] = 0x09,
            ["no_blanks"] = 0x0A,
            ["errors"] = 0x0B,
            ["no_errors"] = 0x0C,
        };

        private static readonly Dictionary<string, uint> CfvoCodes = new(StringComparer.Ordinal)
        {
            ["num"] = 1,
            ["min"] = 2,
            ["max"] = 3,
            ["percent"] = 4,
            ["percentile"] = 5,
            ["formula"] = 7,
        };

        private static readonly Dictionary<string, uint> IconSetCodes = new(StringComparer.Ordinal)
        {
            ["3Arrows"] = 0,
            ["3ArrowsGray"] = 1,
            ["3Flags"] = 2,
            ["3TrafficLights1"] = 3,
            ["3TrafficLights2"] = 4,
            ["3Signs"] = 5,
            ["3Symbols"] = 6,
            ["3Symbols2"] = 7,
            ["4Arrows"] = 8,
            ["4ArrowsGray"] = 9,
            ["4RedToBlack"] = 10,
            ["4Rating"] = 11,
            ["4TrafficLights"] = 12,
            ["5Arrows"] = 13,
            ["5ArrowsGray"] = 14,
            ["5Rating"] = 15,
            ["5Quarters"] = 16,
        };

        private static readonly Dictionary<string, byte> PatternCodes = new(StringComparer.Ordinal)
        {
            ["none"] = 0,
            ["solid"] = 1,
            ["mediumGray"] = 2,
            ["darkGray"] = 3,
            ["lightGray"] = 4,
            ["darkHorizontal"] = 5,
            ["darkVertical"] = 6,
            ["darkDown"] = 7,
            ["darkUp"] = 8,
            ["darkGrid"] = 9,
            ["darkTrellis"] = 10,
            ["lightHorizontal"] = 11,
            ["lightVertical"] = 12,
            ["lightDown"] = 13,
            ["lightUp"] = 14,
            ["lightGrid"] = 15,
            ["lightTrellis"] = 16,
            ["gray125"] = 17,
            ["gray0625"] = 18,
        };

        private static readonly Dictionary<string, ushort> BorderCodes = new(StringComparer.Ordinal)
        {
            ["none"] = 0x00,
            ["thin"] = 0x01,
            ["medium"] = 0x02,
            ["dashed"] = 0x03,
            ["dotted"] = 0x04,
            ["thick"] = 0x05,
            ["double"] = 0x06,
            ["hair"] = 0x07,
            ["mediumDashed"] = 0x08,
            ["dashDot"] = 0x09,
            ["mediumDashDot"] = 0x0A,
            ["dashDotDot"] = 0x0B,
            ["mediumDashDotDot"] = 0x0C,
            ["slantDashDot"] = 0x0D,
        };

        private static readonly Dictionary<string, byte> HorizontalCodes = new(StringComparer.Ordinal)
        {
            ["general"] = 0,
            ["left"] = 1,
            ["center"] = 2,
            ["right"] = 3,
            ["fill"] = 4,
            ["justify"] = 5,
            ["centerContinuous"] = 6,
            ["distributed"] = 7,
        };

        private static readonly Dictionary<string, ushort> UnderlineCodes = new(StringComparer.Ordinal)
        {
            ["single"] = 0x01,
            ["double"] = 0x02,
            ["singleAccounting"] = 0x21,
            ["doubleAccounting"] = 0x22,
        };

        private static readonly byte[] AutoColor = { 0x01, 0x40, 0, 0, 0, 0, 0, 0 };

        private static UnsupportedFeatureException Unsupported(string name)
            => new($"{name} is not supported in XLSB conditional formats; use XlsxWriter for it");

        public static byte[] BuildConditionalFormatsBin(
            IReadOnlyList<ConditionalFormatRule> rules,
            XlsbFormulaContext context,
            Func<ConditionalFormatRule, int> claimPriority,
            Func<DifferentialStyle?, int> registerDxf)
        {
            var groups = new List<(string Sqref, List<ConditionalFormatRule> Rules)>();
            var groupIndex = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (ConditionalFormatRule rule in rules)
            {
                if (!groupIndex.TryGetValue(rule.Sqref, out int index))
                {
                    index = groups.Count;
                    groupIndex[rule.Sqref] = index;
                    groups.Add((rule.Sqref, new List<ConditionalFormatRule>()));
                }
                groups[index].Rules.Add(rule);
            }

            using var output = new MemoryStream();
            foreach (var (sqref, groupRules) in groups)
            {
                if (groupRules.Count == 0)
                {
                    continue;
                }
                string[] parts = sqref.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
                var ranges = parts.Select(part => A1Reference.ParseRangeBounds(part)).ToArray();
                using (var head = new MemoryStream())
                {
                    WriteUInt32(head, (uint)groupRules.Count);
                    WriteUInt32(head, 0); // fPivot
                    WriteUInt32(head, (uint)ranges.Length);
                    foreach (var range in ranges)
                    {
                        WriteUInt32(head, (uint)range.FirstRow);
                        WriteUInt32(head, (uint)range.LastRow);
                        WriteUInt32(head, (uint)range.FirstColumn);
                        WriteUInt32(head, (uint)range.LastColumn);
                    }
                    TableRules.WriteBrtRecord(output, 0x1CD, head.ToArray());
                }
                foreach (ConditionalFormatRule rule in groupRules)
                {
                    int priority = claimPriority(rule);
                    int dxfId = rule is ColorScaleRule or DataBarRule or IconSetRule ? -1 : registerDxf(rule.DxfStyle);
                    output.Write(BuildRuleBin(rule, priority, dxfId, context));
                }
                TableRules.WriteBrtRecord(output, 0x1CE, Array.Empty<byte>());
            }
            return output.ToArray();
        }

        private static byte[] BuildRuleBin(
            ConditionalFormatRule rule, int priority, int dxfId, XlsbFormulaContext context)
        {
            string firstPart = rule.Sqref.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)[0];
            var bounds = A1Reference.ParseRangeBounds(firstPart);
            int firstColumn = bounds.FirstColumn;
            int firstRow = bounds.FirstRow;
            string corner = ConditionalFormattingXml.CornerCell(rule.Sqref);

            using var output = new MemoryStream();
            if (rule is ColorScaleRule or DataBarRule or IconSetRule)
            {
                uint kind = rule is ColorScaleRule ? 3u : rule is DataBarRule ? 4u : 6u;
                uint template = kind switch { 3u => 0x02u, 4u => 0x03u, _ => 0x04u };
                using var payload = new MemoryStream();
                WriteUInt32(payload, kind);
                WriteUInt32(payload, template);
                WriteInt32(payload, -1);
                WriteUInt32(payload, (uint)priority);
                WriteUInt32(payload, 0);
                WriteUInt32(payload, 0);
                WriteUInt32(payload, 0);
                WriteUInt16(payload, 0);
                WriteUInt32(payload, 0);
                WriteUInt32(payload, 0);
                WriteUInt32(payload, 0);
                WriteInt32(payload, -1);
                TableRules.WriteBrtRecord(output, 0x1CF, payload.ToArray());
                output.Write(BuildScaleRecords(rule, context, firstColumn, firstRow));
                TableRules.WriteBrtRecord(output, 0x1D0, Array.Empty<byte>());
                return output.ToArray();
            }

            uint flags = rule.StopIfTrueValue == true ? StopIfTrueFlag : 0;
            uint ruleKind;
            uint ruleTemplate;
            uint param;
            IReadOnlyList<string> formulas;
            string? text = null;
            switch (rule)
            {
                case CellIsRule cellIs:
                    if (!CellIsCodes.TryGetValue(cellIs.Operator, out uint cellIsCode))
                    {
                        throw Unsupported($"CellIsRule operator '{cellIs.Operator}'");
                    }
                    ruleKind = 1;
                    ruleTemplate = 0;
                    param = cellIsCode;
                    formulas = cellIs.Formula;
                    break;
                case FormulaRule formulaRule:
                    ruleKind = 2;
                    ruleTemplate = 0x01;
                    param = 0;
                    formulas = formulaRule.Formula;
                    break;
                case TopBottomRule topBottom:
                    if (topBottom.Percent) flags |= PercentFlag;
                    if (topBottom.Bottom) flags |= BottomFlag;
                    ruleKind = 5;
                    ruleTemplate = 0x05;
                    param = (uint)topBottom.Rank;
                    formulas = Array.Empty<string>();
                    break;
                case AboveAverageRule aboveAverage:
                    ruleTemplate = (aboveAverage.Below, aboveAverage.EqualAverage) switch
                    {
                        (false, false) => 0x19u,
                        (true, false) => 0x1Au,
                        (false, true) => 0x1Du,
                        _ => 0x1Eu,
                    };
                    if (!aboveAverage.Below)
                    {
                        flags |= AboveFlag;
                    }
                    ruleKind = 2;
                    param = (uint)(aboveAverage.StdDev ?? 0);
                    formulas = Array.Empty<string>();
                    break;
                case DuplicateRule duplicate:
                    ruleKind = 2;
                    ruleTemplate = duplicate.Unique ? 0x07u : 0x1Bu;
                    param = 0;
                    formulas = Array.Empty<string>();
                    break;
                case TextRule textRule:
                    {
                        string quoted = "\"" + textRule.Text.Replace("\"", "\"\"") + "\"";
                        string[][] templates =
                        [
                            [ConditionalFormattingXml.TextTemplateContains],
                            [ConditionalFormattingXml.TextTemplateNotContains],
                            [ConditionalFormattingXml.TextTemplateBeginsWith],
                            [ConditionalFormattingXml.TextTemplateEndsWith],
                        ];
                        string template = textRule.Operator switch
                        {
                            "contains" => templates[0][0].Replace("{t}", quoted).Replace("{c}", corner),
                            "notContains" => templates[1][0].Replace("{t}", quoted).Replace("{c}", corner),
                            "beginsWith" => templates[2][0].Replace("{t}", quoted).Replace("{c}", corner),
                            _ => templates[3][0].Replace("{t}", quoted).Replace("{c}", corner),
                        };
                        ruleKind = 2;
                        ruleTemplate = 0x08;
                        param = TextOperatorCodes[textRule.Operator];
                        formulas = [template];
                        text = textRule.Text;
                    }
                    break;
                case TimePeriodRule timePeriod:
                    {
                        var (template, periodParam) = TimePeriods[timePeriod.Period];
                        ruleKind = 2;
                        ruleTemplate = template;
                        param = periodParam;
                        formulas = [ConditionalFormattingXml.TimePeriodFormulas[timePeriod.Period].Replace("{c}", corner)];
                    }
                    break;
                case BlanksRule blanks:
                    ruleKind = 2;
                    ruleTemplate = BlankTemplates[blanks.Kind];
                    param = 0;
                    formulas = [ConditionalFormattingXml.BlankRules[blanks.Kind].Template.Replace("{c}", corner)];
                    break;
                default:
                    throw new UnsupportedFeatureException(
                        $"unsupported conditional formatting rule {rule.GetType().Name}");
            }

            var compiled = new List<byte[]>();
            var sizes = new List<uint>();
            foreach (string formula in formulas)
            {
                compiled.Add(CompileCfFormula(formula, context, firstColumn, firstRow, out uint size));
                sizes.Add(size);
            }
            while (sizes.Count < 3)
            {
                sizes.Add(0);
            }

            using (var payload = new MemoryStream())
            {
                WriteUInt32(payload, ruleKind);
                WriteUInt32(payload, ruleTemplate);
                WriteInt32(payload, dxfId);
                WriteUInt32(payload, (uint)priority);
                WriteUInt32(payload, param);
                WriteUInt32(payload, 0);
                WriteUInt32(payload, 0);
                WriteUInt16(payload, (ushort)flags);
                foreach (uint size in sizes.Take(3))
                {
                    WriteUInt32(payload, size);
                }
                if (text is null)
                {
                    WriteUInt32(payload, 0xFFFFFFFFu);
                }
                else
                {
                    byte[] wide = XlsbFormulaContext.WideString(text);
                    payload.Write(wide, 0, wide.Length);
                }
                foreach (byte[] formulaBytes in compiled)
                {
                    payload.Write(formulaBytes, 0, formulaBytes.Length);
                }
                TableRules.WriteBrtRecord(output, 0x1CF, payload.ToArray());
            }
            TableRules.WriteBrtRecord(output, 0x1D0, Array.Empty<byte>());
            return output.ToArray();
        }

        private static byte[] CompileCfFormula(
            string formula, XlsbFormulaContext context, int originColumn, int originRow, out uint size)
        {
            var stats = new XlsbCompileStats();
            byte[] parsed = XlsbFormulaCompiler.Compile(
                formula,
                context,
                sheet: null,
                originColumn: originColumn,
                originRow: originRow,
                cellRelative: true,
                stats: stats);
            size = BitConverter.ToUInt32(parsed, 0) + 2u * (uint)stats.References;
            return parsed;
        }

        private static byte[] BuildScaleRecords(
            ConditionalFormatRule rule, XlsbFormulaContext context, int originColumn, int originRow)
        {
            using var output = new MemoryStream();
            switch (rule)
            {
                case ColorScaleRule colorScale:
                    TableRules.WriteBrtRecord(output, 0x1D5, Array.Empty<byte>());
                    WriteCfvo(output, colorScale.Minimum, "min", null, context, originColumn, originRow, gte: false);
                    if (colorScale.Midpoint is not null)
                    {
                        WriteCfvo(output, colorScale.Midpoint, "percentile", 50, context, originColumn, originRow, gte: false);
                    }
                    WriteCfvo(output, colorScale.Maximum, "max", null, context, originColumn, originRow, gte: false);
                    foreach (Color color in colorScale.Colors)
                    {
                        TableRules.WriteBrtRecord(output, 0x234, ScaleColor(color));
                    }
                    TableRules.WriteBrtRecord(output, 0x1D6, Array.Empty<byte>());
                    break;
                case DataBarRule dataBar:
                    {
                        byte showValue = dataBar.ShowValue == false ? (byte)0 : (byte)1;
                        byte[] head = { (byte)(dataBar.MinLength ?? 10), (byte)(dataBar.MaxLength ?? 90), showValue };
                        TableRules.WriteBrtRecord(output, 0x1D3, head);
                        WriteCfvo(output, dataBar.Minimum, "min", null, context, originColumn, originRow, gte: false);
                        WriteCfvo(output, dataBar.Maximum, "max", null, context, originColumn, originRow, gte: false);
                        TableRules.WriteBrtRecord(output, 0x234, ScaleColor(dataBar.Color));
                        TableRules.WriteBrtRecord(output, 0x1D4, Array.Empty<byte>());
                    }
                    break;
                case IconSetRule iconSet:
                    {
                        byte flags = (byte)((iconSet.ShowValue == false ? 0x02 : 0) | (iconSet.Reverse == true ? 0x04 : 0));
                        using var head = new MemoryStream();
                        WriteUInt32(head, IconSetCodes[iconSet.IconStyle]);
                        WriteUInt16(head, flags);
                        TableRules.WriteBrtRecord(output, 0x1D1, head.ToArray());
                        foreach (object value in iconSet.Values)
                        {
                            TableRules.WriteBrtRecord(output, 0x1D7,
                                CfvoPayload(iconSet.CfvoType, value, context, originColumn, originRow, gte: true));
                        }
                        TableRules.WriteBrtRecord(output, 0x1D2, Array.Empty<byte>());
                    }
                    break;
            }
            return output.ToArray();
        }

        private static byte[] ScaleColor(Color color)
        {
            byte[] data = CfColorRecord(color);
            if (data[0] == 0x05)
            {
                data[7] = 0xFF;
            }
            return data;
        }

        private static void WriteCfvo(
            Stream output, FormatObject? item, string defaultKind, object? defaultValue,
            XlsbFormulaContext context, int originColumn, int originRow, bool gte)
        {
            byte[] payload = item is null
                ? CfvoPayload(defaultKind, defaultValue, context, originColumn, originRow, gte)
                : CfvoPayload(item.Type, item.Value, context, originColumn, originRow, gte);
            TableRules.WriteBrtRecord(output, 0x1D7, payload);
        }

        private static byte[] CfvoPayload(
            string kind, object? value, XlsbFormulaContext context, int originColumn, int originRow, bool gte)
        {
            uint code = CfvoCodes[kind];
            byte[] formula = Array.Empty<byte>();
            double number = 0;
            uint size = 0;
            if (kind == "formula")
            {
                if (value is null)
                {
                    throw new ArgumentException("a formula threshold needs a formula");
                }
                string text = value.ToString()!;
                string body = text.StartsWith('=') ? text[1..] : text;
                formula = CompileCfFormula(body, context, originColumn, originRow, out uint formulaSize);
                size = formulaSize;
            }
            else if (kind is not ("min" or "max"))
            {
                if (value is null)
                {
                    throw new ArgumentException($"CFVO type '{kind}' needs a value");
                }
                number = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            }
            using var payload = new MemoryStream();
            WriteUInt32(payload, code);
            Span<byte> numberBytes = stackalloc byte[8];
            BinaryPrimitives.WriteDoubleLittleEndian(numberBytes, number);
            payload.Write(numberBytes);
            WriteUInt32(payload, gte ? 1u : 0u);
            WriteUInt32(payload, gte ? 1u : 0u);
            WriteUInt32(payload, size);
            payload.Write(formula, 0, formula.Length);
            return payload.ToArray();
        }

        /// <summary>Builds the `BrtDXF` payload for a differential style.</summary>
        public static byte[] BuildDxfPayload(DifferentialStyle dxf, Func<string, int> registerNumberFormat)
        {
            var props = new List<(double SortKey, byte[] Data)>();
            void AddProp(ushort kind, byte[] data)
            {
                using var prop = new MemoryStream();
                WriteProp(prop, kind, data);
                props.Add((kind, prop.ToArray()));
            }

            if (dxf.Font is { } font)
            {
                foreach (string name in new[] { "vertAlign", "charset", "family", "scheme", "outline", "shadow", "condense", "extend" })
                {
                    object? present = name switch
                    {
                        "vertAlign" => font.VertAlign,
                        "charset" => font.Charset,
                        "family" => font.Family,
                        "scheme" => font.Scheme,
                        "outline" => font.Outline,
                        "shadow" => font.Shadow,
                        "condense" => font.Condense,
                        _ => font.Extend,
                    };
                    if (present is not null)
                    {
                        throw Unsupported($"Font.{name}");
                    }
                }
                if (font.Color is not null)
                {
                    AddProp(0x05, CfColorRecord(font.Color));
                }
                if (font.Name is not null)
                {
                    AddProp(0x18, EncodeWideText(font.Name));
                }
                if (font.Bold is not null)
                {
                    AddProp(0x19, UInt16Bytes(font.Bold.Value ? (ushort)700 : (ushort)400));
                }
                if (font.Underline is not null)
                {
                    ushort code = font.Underline == "none" ? (ushort)0 : UnderlineCodes[font.Underline];
                    AddProp(0x1A, UInt16Bytes(code));
                }
                if (font.Italic is not null)
                {
                    AddProp(0x1C, new[] { (byte)(font.Italic.Value ? 1 : 0) });
                }
                if (font.Strike is not null)
                {
                    AddProp(0x1D, new[] { (byte)(font.Strike.Value ? 1 : 0) });
                }
                if (font.Size is not null)
                {
                    AddProp(0x24, UInt32Bytes((uint)Math.Round(font.Size.Value * 20)));
                }
            }

            if (dxf.Fill is { } fill)
            {
                if (fill is GradientFill)
                {
                    throw Unsupported("GradientFill");
                }
                var pattern = (PatternFill)fill;
                if (pattern.FillType is not null)
                {
                    AddProp(0x00, new[] { PatternCodes[pattern.FillType] });
                }
                if (pattern.StartColor is not null)
                {
                    AddProp(0x01, CfColorRecord(pattern.StartColor));
                }
                Color? background = pattern.EndColor
                    ?? (pattern.FillType == "solid" ? pattern.StartColor : null);
                if (background is not null)
                {
                    AddProp(0x02, CfColorRecord(background));
                }
            }

            if (dxf.Border is { } border)
            {
                foreach (var (name, side) in new (string, Side?)[]
                {
                    ("diagonal", border.Diagonal),
                    ("vertical", border.Vertical),
                    ("horizontal", border.Horizontal),
                    ("start", border.Start),
                    ("end", border.End),
                })
                {
                    if (side is not null)
                    {
                        throw Unsupported($"Border.{name}");
                    }
                }
                foreach (var (side, kind) in new (Side?, ushort)[]
                {
                    (border.Top, 0x06),
                    (border.Bottom, 0x07),
                    (border.Left, 0x08),
                    (border.Right, 0x09),
                })
                {
                    byte[] color = side?.Color is null ? AutoColor : CfColorRecord(side.Color);
                    ushort styleCode = BorderCodes[side?.Style ?? "none"];
                    using var data = new MemoryStream();
                    data.Write(color, 0, color.Length);
                    byte[] styleBytes = UInt16Bytes(styleCode);
                    data.Write(styleBytes, 0, styleBytes.Length);
                    AddProp(kind, data.ToArray());
                }
            }

            if (dxf.Alignment is { } alignment)
            {
                foreach (var (name, present) in new (string, object?)[]
                {
                    ("vertical", alignment.Vertical),
                    ("shrink_to_fit", alignment.ShrinkToFit),
                    ("indent", alignment.Indent),
                    ("text_rotation", alignment.TextRotation),
                    ("relative_indent", alignment.RelativeIndent),
                    ("justify_last_line", alignment.JustifyLastLine),
                    ("reading_order", alignment.ReadingOrder),
                })
                {
                    if (present is not null)
                    {
                        throw Unsupported($"Alignment.{name}");
                    }
                }
                if (alignment.Horizontal is not null)
                {
                    AddProp(0x0F, new[] { HorizontalCodes[alignment.Horizontal] });
                }
                if (alignment.WrapText is not null)
                {
                    AddProp(0x14, new[] { (byte)(alignment.WrapText.Value ? 1 : 0) });
                }
            }

            if (dxf.Protection is { } protection)
            {
                if (protection.Locked is not null)
                {
                    AddProp(0x2B, new[] { (byte)(protection.Locked.Value ? 1 : 0) });
                }
                if (protection.Hidden is not null)
                {
                    AddProp(0x2C, new[] { (byte)(protection.Hidden.Value ? 1 : 0) });
                }
            }

            if (dxf.NumberFormat is not null)
            {
                int formatId = registerNumberFormat(dxf.NumberFormat);
                // Excel writes the format id (0x29) right before the format string (0x26).
                using var idProp = new MemoryStream();
                WriteUInt16(idProp, 0x29);
                WriteUInt16(idProp, 6);
                WriteUInt16(idProp, (ushort)formatId);
                props.Add((0x29 - 0.5, idProp.ToArray()));
                AddProp(0x26, EncodeWideText(dxf.NumberFormat));
            }

            props.Sort((left, right) => left.SortKey.CompareTo(right.SortKey));
            using var payload = new MemoryStream();
            WriteUInt16(payload, 0x8000);
            WriteUInt16(payload, 0);
            WriteUInt16(payload, (ushort)props.Count);
            foreach (var (_, data) in props)
            {
                payload.Write(data, 0, data.Length);
            }
            return payload.ToArray();
        }

        private static byte[] CfColorRecord(Color? color)
        {
            if (color?.Rgb is { } rgb)
            {
                byte[] argb = Convert.FromHexString(rgb);
                return new byte[] { 0x05, 0xFF, 0, 0, argb[1], argb[2], argb[3], argb[0] };
            }
            if (color?.Theme is { } theme)
            {
                short scaled = color.Tint is null
                    ? (short)0
                    : (short)Math.Clamp(Math.Round(color.Tint.Value * 32767), -32768, 32767);
                byte[] result = new byte[8];
                result[0] = 0x07;
                result[1] = (byte)theme;
                BinaryPrimitives.WriteInt16LittleEndian(result.AsSpan(2, 2), scaled);
                result[7] = 0xFF;
                return result;
            }
            if (color?.Indexed is { } indexed)
            {
                return new byte[] { 0x03, (byte)indexed, 0, 0, 0, 0, 0, 0xFF };
            }
            return new byte[8];
        }

        private static byte[] EncodeWideText(string value)
        {
            byte[] encoded = System.Text.Encoding.Unicode.GetBytes(value);
            using var result = new MemoryStream();
            WriteUInt16(result, (ushort)(encoded.Length / 2));
            result.Write(encoded, 0, encoded.Length);
            return result.ToArray();
        }

        private static byte[] UInt16Bytes(ushort value)
        {
            byte[] bytes = new byte[2];
            BinaryPrimitives.WriteUInt16LittleEndian(bytes, value);
            return bytes;
        }

        private static byte[] UInt32Bytes(uint value)
        {
            byte[] bytes = new byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
            return bytes;
        }

        private static void WriteProp(Stream stream, ushort kind, byte[] data)
        {
            WriteUInt16(stream, kind);
            WriteUInt16(stream, (ushort)(4 + data.Length));
            stream.Write(data, 0, data.Length);
        }

        private static void WriteUInt16(Stream stream, ushort value)
        {
            Span<byte> bytes = stackalloc byte[2];
            BinaryPrimitives.WriteUInt16LittleEndian(bytes, value);
            stream.Write(bytes);
        }

        private static void WriteInt32(Stream stream, int value)
        {
            Span<byte> bytes = stackalloc byte[4];
            BinaryPrimitives.WriteInt32LittleEndian(bytes, value);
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
