using System;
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
        private const string TextTemplateContains = "NOT(ISERROR(SEARCH({t},{c})))";
        private const string TextTemplateNotContains = "ISERROR(SEARCH({t},{c}))";
        private const string TextTemplateBeginsWith = "LEFT({c},LEN({t}))={t}";
        private const string TextTemplateEndsWith = "RIGHT({c},LEN({t}))={t}";

        private static readonly Dictionary<string, string> TimePeriodFormulas = new(StringComparer.Ordinal)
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

        private static readonly Dictionary<string, (string Type, string Operator, string Template)> TextRules =
            new(StringComparer.Ordinal)
            {
                ["contains"] = ("containsText", "containsText", TextTemplateContains),
                ["notContains"] = ("notContainsText", "notContains", TextTemplateNotContains),
                ["beginsWith"] = ("beginsWith", "beginsWith", TextTemplateBeginsWith),
                ["endsWith"] = ("endsWith", "endsWith", TextTemplateEndsWith),
            };

        private static readonly Dictionary<string, (string Type, string Template)> BlankRules =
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

        private static string CornerCell(string sqref)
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
}
