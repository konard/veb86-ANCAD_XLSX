using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace AncadXlsx.Core.Internal;

/// <summary>
/// Text-level rewriting of A1 formulas: renaming sheets in references, replacing text inside string
/// literals and growing ranges that end at a template row. String literals are never treated as references.
/// </summary>
internal static class FormulaRewriter
{
    // Sheet prefix of a reference: 'Quoted name'! or UnquotedName!
    private static readonly Regex SheetPrefixRegex = new(
        @"(?<![\p{L}\p{N}_.\\])(?<sheet>'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.]*)!",
        RegexOptions.CultureInvariant);

    // Area reference A1:B2 with optional sheet prefix.
    private static readonly Regex AreaRegex = new(
        @"(?<![\p{L}\p{N}_.\\$])(?:(?<sheet>'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.]*)!)?(?<c1>\$?[A-Za-z]{1,3})(?<r1>\$?\d+):(?<c2>\$?[A-Za-z]{1,3})(?<r2>\$?)(?<r2n>\d+)(?![\p{L}\p{N}_(!])",
        RegexOptions.CultureInvariant);

    /// <summary>
    /// Renames sheets referenced in <paramref name="formula"/> and maps the content of string literals.
    /// </summary>
    /// <param name="formula">A1 formula (with or without leading <c>=</c>).</param>
    /// <param name="sheetMap">Returns the new sheet name or <see langword="null"/> to keep the reference.</param>
    /// <param name="literalMap">Maps the unescaped content of each string literal (optional).</param>
    public static string Rewrite(string formula, Func<string, string?> sheetMap, Func<string, string>? literalMap = null)
    {
        var sb = new StringBuilder(formula.Length + 16);
        foreach (var (text, isLiteral) in Split(formula))
        {
            if (isLiteral)
            {
                if (literalMap is null || text.Length < 2 || text[text.Length - 1] != '"')
                {
                    sb.Append(text);
                }
                else
                {
                    var content = text.Substring(1, text.Length - 2).Replace("\"\"", "\"");
                    sb.Append('"').Append(literalMap(content).Replace("\"", "\"\"")).Append('"');
                }

                continue;
            }

            sb.Append(SheetPrefixRegex.Replace(text, match =>
            {
                var name = UnquoteSheet(match.Groups["sheet"].Value);
                var mapped = sheetMap(name);
                return mapped is null ? match.Value : QuoteSheet(mapped) + "!";
            }));
        }

        return sb.ToString();
    }

    /// <summary>
    /// Grows every area reference to <paramref name="targetSheet"/> whose last row equals <paramref name="templateRow"/>
    /// (and first row is not below it) so that it ends at <paramref name="lastRow"/>.
    /// </summary>
    /// <param name="formula">A1 formula.</param>
    /// <param name="formulaSheet">Sheet that contains the formula (used for references without a sheet prefix).</param>
    /// <param name="targetSheet">Sheet where rows were inserted.</param>
    /// <param name="templateRow">Row number of the template row.</param>
    /// <param name="lastRow">Last row of the generated block.</param>
    public static string ExpandAreasEndingAt(string formula, string formulaSheet, string targetSheet, int templateRow, int lastRow)
    {
        var templateRowText = templateRow.ToString(CultureInfo.InvariantCulture);
        if (formula.IndexOf(':') < 0 || formula.IndexOf(templateRowText, StringComparison.Ordinal) < 0)
        {
            return formula;
        }

        var sb = new StringBuilder(formula.Length + 8);
        foreach (var (text, isLiteral) in Split(formula))
        {
            if (isLiteral)
            {
                sb.Append(text);
                continue;
            }

            sb.Append(AreaRegex.Replace(text, match =>
            {
                var sheetGroup = match.Groups["sheet"];
                var sheet = sheetGroup.Success ? UnquoteSheet(sheetGroup.Value) : formulaSheet;
                if (!string.Equals(sheet, targetSheet, StringComparison.OrdinalIgnoreCase))
                {
                    return match.Value;
                }

                var r1 = int.Parse(match.Groups["r1"].Value.TrimStart('$'), CultureInfo.InvariantCulture);
                var r2 = int.Parse(match.Groups["r2n"].Value, CultureInfo.InvariantCulture);
                if (r2 != templateRow || r1 > templateRow)
                {
                    return match.Value;
                }

                var r2Group = match.Groups["r2n"];
                var start = r2Group.Index - match.Index;
                return match.Value.Substring(0, start)
                    + lastRow.ToString(CultureInfo.InvariantCulture)
                    + match.Value.Substring(start + r2Group.Length);
            }));
        }

        return sb.ToString();
    }

    /// <summary>Quotes a sheet name for use in a formula.</summary>
    public static string QuoteSheet(string name) => "'" + name.Replace("'", "''") + "'";

    private static string UnquoteSheet(string sheet) =>
        sheet.Length >= 2 && sheet[0] == '\'' && sheet[sheet.Length - 1] == '\''
            ? sheet.Substring(1, sheet.Length - 2).Replace("''", "'")
            : sheet;

    /// <summary>Splits a formula into string literals and other text.</summary>
    private static System.Collections.Generic.IEnumerable<(string Text, bool IsLiteral)> Split(string formula)
    {
        var start = 0;
        var i = 0;
        var inQuotedSheet = false;
        while (i < formula.Length)
        {
            var ch = formula[i];
            if (inQuotedSheet)
            {
                if (ch == '\'')
                {
                    if (i + 1 < formula.Length && formula[i + 1] == '\'')
                    {
                        i += 2;
                        continue;
                    }

                    inQuotedSheet = false;
                }

                i++;
                continue;
            }

            if (ch == '\'')
            {
                inQuotedSheet = true;
                i++;
                continue;
            }

            if (ch == '"')
            {
                if (i > start)
                {
                    yield return (formula.Substring(start, i - start), false);
                }

                var end = i + 1;
                while (end < formula.Length)
                {
                    if (formula[end] == '"')
                    {
                        if (end + 1 < formula.Length && formula[end + 1] == '"')
                        {
                            end += 2;
                            continue;
                        }

                        break;
                    }

                    end++;
                }

                end = Math.Min(end, formula.Length - 1);
                yield return (formula.Substring(i, end - i + 1), true);
                i = end + 1;
                start = i;
                continue;
            }

            i++;
        }

        if (start < formula.Length)
        {
            yield return (formula.Substring(start), false);
        }
    }
}
