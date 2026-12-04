using System;
using System.Data;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace AncadXlsx.Core.Internal;

/// <summary>Resolves <c>{{VarName}}</c>, <c>{{Table.Column}}</c> and <c>{{Current.Column}}</c> placeholders.</summary>
internal sealed class ScalarResolver
{
    internal static readonly Regex PlaceholderRegex = new(@"\{\{\s*(?<expr>[^{}]+?)\s*\}\}", RegexOptions.CultureInvariant);

    private readonly RenderState _state;
    private readonly SheetContext? _context;

    public ScalarResolver(RenderState state, SheetContext? context)
    {
        _state = state;
        _context = context;
    }

    /// <summary>Replaces placeholders in every text cell of <paramref name="worksheet"/>.</summary>
    public void Apply(IXLWorksheet worksheet)
    {
        foreach (var cell in worksheet.CellsUsed(XLCellsUsedOptions.Contents))
        {
            if (cell.HasFormula || !cell.Value.IsText)
            {
                continue;
            }

            var text = cell.Value.GetText();
            if (text.IndexOf("{{", StringComparison.Ordinal) < 0)
            {
                continue;
            }

            var location = worksheet.Name + "!" + cell.Address.ToStringRelative();
            var single = PlaceholderRegex.Match(text);
            if (single.Success && single.Index == 0 && single.Length == text.Length)
            {
                var expr = single.Groups["expr"].Value;
                SplitFormat(expr, out var name, out var format);
                if (TryResolve(name, location, out var value))
                {
                    cell.Value = format is null
                        ? CellValues.ToCellValue(value)
                        : CellValues.ToText(value, _state.Culture, format);
                }
                else
                {
                    cell.Value = Blank.Value;
                }

                continue;
            }

            cell.Value = ReplaceInText(text, location);
        }
    }

    /// <summary>Replaces every placeholder in <paramref name="text"/> with its text value.</summary>
    public string ReplaceInText(string text, string location) =>
        PlaceholderRegex.Replace(text, match =>
        {
            SplitFormat(match.Groups["expr"].Value, out var name, out var format);
            return TryResolve(name, location, out var value) ? CellValues.ToText(value, _state.Culture, format) : string.Empty;
        });

    private static void SplitFormat(string expr, out string name, out string? format)
    {
        var colon = expr.IndexOf(':');
        if (colon < 0)
        {
            name = expr.Trim();
            format = null;
        }
        else
        {
            name = expr.Substring(0, colon).Trim();
            format = expr.Substring(colon + 1);
        }
    }

    /// <summary>Resolves a placeholder name. Unresolved names produce a warning.</summary>
    public bool TryResolve(string name, string location, out object? value)
    {
        if (_state.Variables.TryGetValue(name, out value))
        {
            return true;
        }

        var dot = name.IndexOf('.');
        if (dot < 0)
        {
            if (_context is not null)
            {
                if (string.Equals(name, "key", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(name, _context.TagName, StringComparison.OrdinalIgnoreCase))
                {
                    value = _context.Key;
                    return true;
                }

                if (_context.Row is not null && TryGetColumn(_context.Row, name, out value))
                {
                    return true;
                }
            }

            _state.Warnings.Add($"{location}: неизвестная переменная {{{{{name}}}}} (unknown variable).");
            value = null;
            return false;
        }

        var prefix = name.Substring(0, dot).Trim();
        var column = name.Substring(dot + 1).Trim();
        var table = _state.FindTable(prefix);

        if (_context?.Row is not null && IsContextPrefix(prefix, table))
        {
            if (TryGetColumn(_context.Row, column, out value))
            {
                return true;
            }

            _state.Warnings.Add($"{location}: в таблице '{_context.Row.Table.TableName}' нет колонки '{column}' ({{{{{name}}}}}; unknown column).");
            return false;
        }

        if (table is null)
        {
            _state.Warnings.Add(_context is null && prefix.StartsWith("Current", StringComparison.OrdinalIgnoreCase)
                ? $"{location}: {{{{{name}}}}} — нет текущей строки контекста (лист не клонирован по <tag>SET; no current row)."
                : $"{location}: неизвестная таблица '{prefix}' в {{{{{name}}}}} (unknown table).");
            value = null;
            return false;
        }

        if (!table.Columns.Contains(column))
        {
            _state.Warnings.Add($"{location}: в таблице '{table.TableName}' нет колонки '{column}' ({{{{{name}}}}}; unknown column).");
            value = null;
            return false;
        }

        if (table.Rows.Count == 0)
        {
            _state.Warnings.Add($"{location}: таблица '{table.TableName}' пуста, {{{{{name}}}}} заменено пустым значением (empty table).");
            value = null;
            return false;
        }

        value = table.Rows[0][column];
        return true;
    }

    private bool IsContextPrefix(string prefix, DataTable? table)
    {
        if (_context is null)
        {
            return false;
        }

        if (string.Equals(prefix, _context.TagName, StringComparison.OrdinalIgnoreCase)
            || (_context.SourceTable is not null && string.Equals(prefix, _context.SourceTable, StringComparison.OrdinalIgnoreCase)))
        {
            return true;
        }

        return table is null && prefix.StartsWith("Current", StringComparison.OrdinalIgnoreCase);
    }

    private static bool TryGetColumn(DataRow row, string column, out object? value)
    {
        if (row.Table.Columns.Contains(column))
        {
            value = row[column];
            return true;
        }

        value = null;
        return false;
    }
}
