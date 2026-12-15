using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks
{
    /// <summary>
    /// A workbook defined name (global, or scoped to a worksheet), mirroring
    /// xlspy's <c>DefinedName</c>. Set names on a writer with
    /// <see cref="ExcelWriter.SetDefinedName"/>; names scoped by sheet title are
    /// resolved against the workbook's sheets when the file is saved.
    /// </summary>
    public sealed class DefinedName
    {
        private static readonly Regex NamePattern =
            new(@"\A(?:[^\W\d][\w.]*|\\[\w.]*)\z", RegexOptions.CultureInvariant);
        private static readonly Regex R1C1Pattern =
            new(@"\A[Rr][1-9]\d*[Cc][1-9]\d*\z", RegexOptions.CultureInvariant);

        public DefinedName(
            string name,
            string formula,
            string? scope = null,
            int? localSheetId = null,
            bool? hidden = null,
            string? comment = null)
        {
            if (name is null)
            {
                throw new ArgumentNullException(nameof(name));
            }
            if (!NamePattern.IsMatch(name))
            {
                throw new ArgumentException("invalid defined name", nameof(name));
            }
            if (name.Length > 255
                || name.Equals("R", StringComparison.OrdinalIgnoreCase)
                || name.Equals("C", StringComparison.OrdinalIgnoreCase)
                || name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("reserved or oversized defined name", nameof(name));
            }

            bool isCellReference = true;
            try
            {
                A1Reference.ParseRangeBounds(name);
            }
            catch (ArgumentException)
            {
                isCellReference = false;
            }
            if (isCellReference)
            {
                throw new ArgumentException("defined name must not be a cell reference", nameof(name));
            }
            if (R1C1Pattern.IsMatch(name))
            {
                throw new ArgumentException("defined name must not be an R1C1 reference", nameof(name));
            }

            if (formula is null)
            {
                throw new ArgumentNullException(nameof(formula));
            }
            XmlTextRules.CheckXmlText(formula, "defined name formula", nameof(formula));
            string normalizedFormula = formula.Length > 0 && formula[0] == '=' ? formula[1..] : formula;
            if (normalizedFormula.Length == 0)
            {
                throw new ArgumentException("defined name formula must not be empty", nameof(formula));
            }

            if (localSheetId is < 0)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(localSheetId), localSheetId, "localSheetId must be a non-negative int or None");
            }
            if (comment is not null)
            {
                XmlTextRules.CheckXmlText(comment, "defined name comment", nameof(comment));
            }

            Name = name;
            Formula = normalizedFormula;
            Scope = scope;
            LocalSheetId = localSheetId;
            Hidden = hidden;
            Comment = comment;
        }

        public string Name { get; }

        /// <summary>The formula/reference text without a leading <c>=</c>.</summary>
        public string Formula { get; }

        /// <summary>openpyxl's name for <see cref="Formula"/>.</summary>
        public string AttrText => Formula;

        /// <summary>Worksheet title the name is local to, or <c>null</c> for a global name.</summary>
        public string? Scope { get; }

        /// <summary>Zero-based worksheet index for a local name, or <c>null</c>.</summary>
        public int? LocalSheetId { get; }

        public bool? Hidden { get; }

        public string? Comment { get; }

        /// <summary>
        /// Formats the <c>&lt;definedName&gt;</c> element. <paramref name="sheets"/>
        /// are the workbook's sheet titles in order; a sheet-scoped name resolves
        /// to its position there and throws <see cref="KeyNotFoundException"/> when
        /// the sheet does not exist.
        /// </summary>
        public string ToXml(IReadOnlyList<string> sheets)
        {
            ArgumentNullException.ThrowIfNull(sheets);
            string scopeAttribute = string.Empty;
            if (Scope is not null)
            {
                int index = -1;
                for (int i = 0; i < sheets.Count; i++)
                {
                    if (string.Equals(sheets[i], Scope, StringComparison.Ordinal))
                    {
                        index = i;
                        break;
                    }
                }
                if (index < 0)
                {
                    throw new KeyNotFoundException($"Worksheet not found: {Scope}");
                }
                scopeAttribute = $" localSheetId=\"{index.ToString(CultureInfo.InvariantCulture)}\"";
            }
            else if (LocalSheetId is int localSheetId)
            {
                scopeAttribute = $" localSheetId=\"{localSheetId.ToString(CultureInfo.InvariantCulture)}\"";
            }

            string hidden = Hidden == true ? " hidden=\"1\"" : string.Empty;
            string comment = string.IsNullOrEmpty(Comment)
                ? string.Empty
                : $" comment=\"{EscapeAttribute(Comment!)}\"";
            return $"<definedName name=\"{EscapeAttribute(Name)}\"{scopeAttribute}{hidden}{comment}>"
                + $"{ExcelWriter.EscapeXmlText(Formula)}</definedName>";
        }

        private static string EscapeAttribute(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;")
            .Replace("\"", "&quot;")
            .Replace("\n", "&#10;")
            .Replace("\r", "&#13;");
    }
}
