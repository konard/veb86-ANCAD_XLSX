using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace AncadXlsx.Core.Internal;

/// <summary>Parses the <c>&lt;zquery ...&gt;</c> / <c>&lt;/zquery&gt;</c> tags and <c>name="value"</c> attributes.</summary>
internal static class TagParser
{
    public const string ZQueryStartPrefix = "<zquery";
    public const string ZQueryEnd = "</zquery>";

    private static readonly Regex AttributeRegex = new(
        @"(?<name>[\p{L}_][\p{L}\p{N}_\-\.]*)\s*=\s*(?:""(?<v>[^""]*)""|'(?<v>[^']*)'|(?<v>[^\s""'>]+))",
        RegexOptions.CultureInvariant);

    /// <summary>Returns <see langword="true"/> when <paramref name="text"/> is an opening <c>&lt;zquery ...&gt;</c> tag.</summary>
    public static bool TryParseZQueryStart(string? text, out Dictionary<string, string> attributes)
    {
        attributes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (text is null)
        {
            return false;
        }

        var trimmed = text.Trim();
        if (!trimmed.StartsWith(ZQueryStartPrefix, StringComparison.OrdinalIgnoreCase)
            || trimmed.Length == ZQueryStartPrefix.Length)
        {
            return false;
        }

        var next = trimmed[ZQueryStartPrefix.Length];
        if (!char.IsWhiteSpace(next) && next != '>' && next != '/')
        {
            return false;
        }

        attributes = ParseAttributes(trimmed.Substring(ZQueryStartPrefix.Length));
        return true;
    }

    /// <summary>Returns <see langword="true"/> when <paramref name="text"/> is the closing <c>&lt;/zquery&gt;</c> tag.</summary>
    public static bool IsZQueryEnd(string? text) =>
        text is not null && string.Equals(text.Trim(), ZQueryEnd, StringComparison.OrdinalIgnoreCase);

    /// <summary>Parses <c>name="value"</c>, <c>name='value'</c> and <c>name=value</c> pairs (names are case-insensitive).</summary>
    public static Dictionary<string, string> ParseAttributes(string text)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (Match match in AttributeRegex.Matches(text))
        {
            result[match.Groups["name"].Value] = match.Groups["v"].Value;
        }

        return result;
    }

    /// <summary>Parses a boolean attribute value (<c>true/false</c>, <c>1/0</c>, <c>yes/no</c>, <c>да/нет</c>).</summary>
    public static bool? ParseBool(string? value)
    {
        if (value is null)
        {
            return null;
        }

        switch (value.Trim().ToLowerInvariant())
        {
            case "true":
            case "1":
            case "yes":
            case "y":
            case "да":
            case "истина":
                return true;
            case "false":
            case "0":
            case "no":
            case "n":
            case "нет":
            case "ложь":
                return false;
            default:
                return null;
        }
    }
}
