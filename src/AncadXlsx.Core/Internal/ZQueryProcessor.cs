using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace AncadXlsx.Core.Internal;

/// <summary>Expands <c>&lt;zquery source="..."&gt; ... &lt;/zquery&gt;</c> row blocks of a worksheet.</summary>
internal sealed class ZQueryProcessor
{
    // {row}, {index}, {firstRow}, {lastRow}, {key} or {ColumnName} inside template cells.
    private static readonly Regex RowPlaceholderRegex = new(@"(?<!\{)\{(?<name>[^{}]+)\}(?!\})", RegexOptions.CultureInvariant);

    private readonly RenderState _state;
    private readonly SheetContext? _context;

    public ZQueryProcessor(RenderState state, SheetContext? context)
    {
        _state = state;
        _context = context;
    }

    private enum BindingKind
    {
        /// <summary>Cell is kept as copied from the template row (empty cell, native formula, constant).</summary>
        Keep,

        /// <summary>Cell receives the value of a data column.</summary>
        Column,

        /// <summary>Text starting with '=' that contains placeholders: becomes a formula per row.</summary>
        FormulaTemplate,

        /// <summary>Text with {Column} placeholders: becomes text per row.</summary>
        TextTemplate,

        /// <summary>Unknown column: cell is cleared.</summary>
        Clear,
    }

    private sealed class Binding
    {
        public Binding(int column, BindingKind kind, string text)
        {
            ColumnNumber = column;
            Kind = kind;
            Text = text;
        }

        public int ColumnNumber { get; }

        public BindingKind Kind { get; }

        /// <summary>Data column name or template text.</summary>
        public string Text { get; }
    }

    private sealed class Block
    {
        public Block(int row, int startColumn, Dictionary<string, string> attributes)
        {
            Row = row;
            StartColumn = startColumn;
            Attributes = attributes;
        }

        public int Row { get; }

        public int StartColumn { get; }

        public Dictionary<string, string> Attributes { get; }
    }

    /// <summary>Processes every block of <paramref name="worksheet"/> (bottom-up, so earlier blocks keep their rows).</summary>
    public void Apply(IXLWorksheet worksheet)
    {
        var blocks = new List<Block>();
        foreach (var cell in worksheet.CellsUsed(XLCellsUsedOptions.Contents))
        {
            if (!cell.HasFormula && cell.Value.IsText && TagParser.TryParseZQueryStart(cell.Value.GetText(), out var attributes))
            {
                blocks.Add(new Block(cell.Address.RowNumber, cell.Address.ColumnNumber, attributes));
            }
        }

        var processedRows = new HashSet<int>();
        foreach (var block in blocks.OrderByDescending(b => b.Row).ThenBy(b => b.StartColumn))
        {
            if (!processedRows.Add(block.Row))
            {
                _state.Warnings.Add($"{worksheet.Name}!{XLHelper.GetColumnLetterFromNumber(block.StartColumn)}{block.Row}: второй тег <zquery> в одной строке не поддерживается и пропущен (only one <zquery> per row).");
                continue;
            }

            ProcessBlock(worksheet, block);
        }
    }

    private void ProcessBlock(IXLWorksheet ws, Block block)
    {
        var templateRow = block.Row;
        var location = $"{ws.Name}!{XLHelper.GetColumnLetterFromNumber(block.StartColumn)}{templateRow}";
        var endColumn = FindEndColumn(ws, templateRow, block.StartColumn);
        var hasEndTag = endColumn > 0;
        if (!hasEndTag)
        {
            _state.Warnings.Add($"{location}: не найден закрывающий тег </zquery> в строке {templateRow}; используется вся строка (missing </zquery>).");
            endColumn = Math.Max(ws.Row(templateRow).LastCellUsed()?.Address.ColumnNumber ?? block.StartColumn, block.StartColumn) + 1;
        }

        var hideTags = TagParser.ParseBool(Get(block.Attributes, "hideTags")) ?? false;
        var onEmpty = (Get(block.Attributes, "onEmpty") ?? "delete").Trim().ToLowerInvariant();
        if (onEmpty != "delete" && onEmpty != "clear")
        {
            _state.Warnings.Add($"{location}: неизвестное значение onEmpty=\"{onEmpty}\", используется \"delete\" (expected delete|clear).");
            onEmpty = "delete";
        }

        var table = ResolveTable(block, location);
        var rows = table is null ? new List<DataRow>() : SelectRows(table, block, location);
        var bindings = BuildBindings(ws, templateRow, block.StartColumn, endColumn, table, location);
        var tagColumns = hasEndTag ? new[] { block.StartColumn, endColumn } : new[] { block.StartColumn };

        Trace.Verbose($"zquery {location}: source={table?.TableName ?? "?"}, rows={rows.Count}, columns {block.StartColumn}..{endColumn}");

        if (rows.Count == 0)
        {
            if (onEmpty == "delete")
            {
                ws.Row(templateRow).Delete();
            }
            else
            {
                foreach (var binding in bindings.Where(b => b.Kind != BindingKind.Keep))
                {
                    ws.Cell(templateRow, binding.ColumnNumber).Clear(XLClearOptions.Contents);
                }

                ClearTags(ws, templateRow, templateRow, tagColumns, hideTags);
            }

            return;
        }

        // Template text formulas without placeholders become real formulas, so copying shifts their references.
        foreach (var binding in bindings.Where(b => b.Kind == BindingKind.Keep))
        {
            var cell = ws.Cell(templateRow, binding.ColumnNumber);
            if (!cell.HasFormula && cell.Value.IsText && IsTextFormula(cell.Value.GetText()))
            {
                SetFormula(cell, cell.Value.GetText(), location);
            }
        }

        var lastRow = templateRow + rows.Count - 1;
        if (rows.Count > 1)
        {
            ws.Row(templateRow).InsertRowsBelow(rows.Count - 1);
            var source = ws.Row(templateRow);
            for (var r = templateRow + 1; r <= lastRow; r++)
            {
                source.CopyTo(ws.Row(r));
            }

            ExpandAreasEndingAtTemplateRow(ws, templateRow, lastRow);
        }

        for (var i = 0; i < rows.Count; i++)
        {
            FillRow(ws, templateRow + i, i, rows[i], bindings, templateRow, lastRow, location);
        }

        ClearTags(ws, templateRow, lastRow, tagColumns, hideTags);
        _state.InsertedRows += rows.Count;
    }

    private static string? Get(Dictionary<string, string> attributes, string name) =>
        attributes.TryGetValue(name, out var value) ? value : null;

    private static int FindEndColumn(IXLWorksheet ws, int row, int startColumn)
    {
        var last = ws.Row(row).LastCellUsed()?.Address.ColumnNumber ?? 0;
        for (var c = startColumn + 1; c <= last; c++)
        {
            var cell = ws.Cell(row, c);
            if (!cell.HasFormula && cell.Value.IsText && TagParser.IsZQueryEnd(cell.Value.GetText()))
            {
                return c;
            }
        }

        return 0;
    }

    private DataTable? ResolveTable(Block block, string location)
    {
        var source = Get(block.Attributes, "source");
        if (string.IsNullOrWhiteSpace(source))
        {
            _state.Warnings.Add($"{location}: в теге <zquery> не указан атрибут source (missing source).");
            return null;
        }

        var table = _state.FindTable(source!);
        if (table is null)
        {
            _state.Warnings.Add($"{location}: неизвестная таблица source=\"{source}\" (unknown table).");
        }

        return table;
    }

    private List<DataRow> SelectRows(DataTable table, Block block, string location)
    {
        var filter = SubstituteKey(Get(block.Attributes, "filter"), escapeQuotes: true);
        var sort = SubstituteKey(Get(block.Attributes, "sort"), escapeQuotes: false);
        try
        {
            var view = new DataView(table, filter ?? string.Empty, sort ?? string.Empty, DataViewRowState.CurrentRows);
            var result = new List<DataRow>(view.Count);
            foreach (DataRowView rowView in view)
            {
                result.Add(rowView.Row);
            }

            return result;
        }
        catch (Exception ex) when (ex is EvaluateException or SyntaxErrorException or IndexOutOfRangeException or ArgumentException or InvalidExpressionException)
        {
            _state.Warnings.Add($"{location}: ошибка в filter/sort для таблицы '{table.TableName}': {ex.Message} (invalid filter or sort).");
            return new List<DataRow>();
        }
    }

    private string? SubstituteKey(string? text, bool escapeQuotes)
    {
        if (text is null || _context is null)
        {
            return text;
        }

        var key = escapeQuotes ? _context.Key.Replace("'", "''") : _context.Key;
        return Regex.Replace(text, @"\{key\}", key.Replace("$", "$$"), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    private List<Binding> BuildBindings(IXLWorksheet ws, int row, int startColumn, int endColumn, DataTable? table, string location)
    {
        var bindings = new List<Binding>();
        for (var c = startColumn + 1; c < endColumn; c++)
        {
            var cell = ws.Cell(row, c);
            if (cell.HasFormula || !cell.Value.IsText)
            {
                bindings.Add(new Binding(c, BindingKind.Keep, string.Empty));
                continue;
            }

            var text = cell.Value.GetText();
            var trimmed = text.Trim();
            if (trimmed.Length == 0)
            {
                bindings.Add(new Binding(c, BindingKind.Keep, string.Empty));
            }
            else if (IsTextFormula(trimmed))
            {
                bindings.Add(new Binding(c, RowPlaceholderRegex.IsMatch(trimmed) ? BindingKind.FormulaTemplate : BindingKind.Keep, trimmed));
            }
            else if (table is not null && table.Columns.Contains(trimmed))
            {
                bindings.Add(new Binding(c, BindingKind.Column, table.Columns[trimmed]!.ColumnName));
            }
            else if (RowPlaceholderRegex.IsMatch(text))
            {
                bindings.Add(new Binding(c, BindingKind.TextTemplate, text));
            }
            else
            {
                if (table is not null)
                {
                    _state.Warnings.Add($"{ws.Name}!{XLHelper.GetColumnLetterFromNumber(c)}{row}: в таблице '{table.TableName}' нет колонки '{trimmed}' (unknown column).");
                }

                bindings.Add(new Binding(c, BindingKind.Clear, text));
            }
        }

        return bindings;
    }

    private static bool IsTextFormula(string text) => text.Length > 1 && text[0] == '=';

    private void FillRow(IXLWorksheet ws, int rowNumber, int index, DataRow dataRow, List<Binding> bindings, int firstRow, int lastRow, string location)
    {
        foreach (var binding in bindings)
        {
            var cell = ws.Cell(rowNumber, binding.ColumnNumber);
            switch (binding.Kind)
            {
                case BindingKind.Column:
                    cell.Value = CellValues.ToCellValue(dataRow[binding.Text]);
                    break;
                case BindingKind.FormulaTemplate:
                    SetFormula(cell, ExpandPlaceholders(binding.Text, rowNumber, index, dataRow, firstRow, lastRow, forFormula: true), location);
                    break;
                case BindingKind.TextTemplate:
                    cell.Value = ExpandPlaceholders(binding.Text, rowNumber, index, dataRow, firstRow, lastRow, forFormula: false);
                    break;
                case BindingKind.Clear:
                    cell.Clear(XLClearOptions.Contents);
                    break;
            }
        }
    }

    private string ExpandPlaceholders(string text, int rowNumber, int index, DataRow dataRow, int firstRow, int lastRow, bool forFormula) =>
        RowPlaceholderRegex.Replace(text, match =>
        {
            var name = match.Groups["name"].Value.Trim();
            switch (name.ToLowerInvariant())
            {
                case "row":
                    return rowNumber.ToString(CultureInfo.InvariantCulture);
                case "index":
                    return (index + 1).ToString(CultureInfo.InvariantCulture);
                case "firstrow":
                    return firstRow.ToString(CultureInfo.InvariantCulture);
                case "lastrow":
                    return lastRow.ToString(CultureInfo.InvariantCulture);
                case "key" when _context is not null:
                    return _context.Key;
            }

            if (dataRow.Table.Columns.Contains(name))
            {
                var value = dataRow[name];
                if (!forFormula)
                {
                    return CellValues.ToText(value, _state.Culture);
                }

                // Inside a formula: numbers and booleans as literals, everything else as a string literal.
                return value switch
                {
                    DBNull or null => "\"\"",
                    bool b => b ? "TRUE" : "FALSE",
                    IConvertible convertible when IsNumeric(value) => Convert.ToDouble(convertible, CultureInfo.InvariantCulture).ToString("R", CultureInfo.InvariantCulture),
                    _ => "\"" + CellValues.ToText(value, _state.Culture).Replace("\"", "\"\"") + "\"",
                };
            }

            return match.Value;
        });

    private static bool IsNumeric(object value) =>
        value is byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal;

    private void SetFormula(IXLCell cell, string text, string location)
    {
        var formula = text.Trim();
        if (formula.StartsWith("=", StringComparison.Ordinal))
        {
            formula = formula.Substring(1);
        }

        try
        {
            cell.FormulaA1 = formula;
        }
        catch (Exception ex)
        {
            _state.Warnings.Add($"{location}: ошибка в формуле Excel '={formula}' в {cell.Address.ToStringRelative()}: {ex.Message} (invalid formula).");
            cell.Value = "=" + formula;
        }
    }

    private static void ClearTags(IXLWorksheet ws, int firstRow, int lastRow, int[] tagColumns, bool hideTags)
    {
        foreach (var column in tagColumns)
        {
            for (var r = hideTags ? firstRow + 1 : firstRow; r <= lastRow; r++)
            {
                ws.Cell(r, column).Clear(XLClearOptions.Contents);
            }

            if (hideTags)
            {
                ws.Column(column).Hide();
            }
        }
    }

    /// <summary>
    /// Areas that ended exactly at the template row (for example <c>SUM(F10:F10)</c>) grow to cover the
    /// generated rows. Areas that span the insertion point are already adjusted by ClosedXML.
    /// </summary>
    private static void ExpandAreasEndingAtTemplateRow(IXLWorksheet ws, int templateRow, int lastRow)
    {
        foreach (var sheet in ws.Workbook.Worksheets)
        {
            var sameSheet = ReferenceEquals(sheet, ws) || sheet.Name == ws.Name;
            foreach (var cell in sheet.CellsUsed(XLCellsUsedOptions.Contents))
            {
                if (!cell.HasFormula)
                {
                    continue;
                }

                var row = cell.Address.RowNumber;
                if (sameSheet && row >= templateRow && row <= lastRow)
                {
                    continue;
                }

                var formula = cell.FormulaA1;
                var expanded = FormulaRewriter.ExpandAreasEndingAt(formula, sheet.Name, ws.Name, templateRow, lastRow);
                if (!string.Equals(formula, expanded, StringComparison.Ordinal))
                {
                    cell.FormulaA1 = expanded;
                }
            }
        }
    }
}
