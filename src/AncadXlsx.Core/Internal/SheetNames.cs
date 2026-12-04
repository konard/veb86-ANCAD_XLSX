using System;
using System.Linq;
using System.Text;
using ClosedXML.Excel;

namespace AncadXlsx.Core.Internal;

/// <summary>Helpers for Excel worksheet names.</summary>
internal static class SheetNames
{
    public const int MaxLength = 31;
    private static readonly char[] InvalidChars = { '[', ']', ':', '*', '?', '/', '\\' };

    /// <summary>Finds a worksheet by name (case-insensitive, like Excel).</summary>
    public static IXLWorksheet? Find(IXLWorkbook workbook, string name) =>
        workbook.Worksheets.FirstOrDefault(ws => string.Equals(ws.Name, name.Trim(), StringComparison.OrdinalIgnoreCase));

    /// <summary>Makes <paramref name="name"/> a valid worksheet name that is unique in <paramref name="workbook"/>.</summary>
    public static string MakeValidUnique(IXLWorkbook workbook, string name)
    {
        var sb = new StringBuilder(name.Length);
        foreach (var ch in name)
        {
            sb.Append(Array.IndexOf(InvalidChars, ch) >= 0 || char.IsControl(ch) ? '_' : ch);
        }

        var valid = sb.ToString().Trim().Trim('\'');
        if (valid.Length == 0)
        {
            valid = "Sheet";
        }

        if (valid.Length > MaxLength)
        {
            valid = valid.Substring(0, MaxLength);
        }

        var candidate = valid;
        for (var i = 2; Find(workbook, candidate) is not null; i++)
        {
            var suffix = " (" + i + ")";
            var baseLength = Math.Min(valid.Length, MaxLength - suffix.Length);
            candidate = valid.Substring(0, baseLength) + suffix;
        }

        return candidate;
    }

    /// <summary>Simple wildcard match (<c>*</c> and <c>?</c>), case-insensitive.</summary>
    public static bool WildcardMatch(string text, string pattern)
    {
        var regex = "^" + System.Text.RegularExpressions.Regex.Escape(pattern).Replace("\\*", ".*").Replace("\\?", ".") + "$";
        return System.Text.RegularExpressions.Regex.IsMatch(
            text,
            regex,
            System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
    }
}
