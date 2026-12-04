using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace AncadXlsx.Core.Internal;

/// <summary>Configuration read from a <c>&lt;tag&gt;SET</c> worksheet.</summary>
internal sealed class SheetSetConfig
{
    public SheetSetConfig(IXLWorksheet sheet, string tag)
    {
        Sheet = sheet;
        Tag = tag;
    }

    public IXLWorksheet Sheet { get; }

    /// <summary>Tag with angle brackets, e.g. <c>&lt;panel&gt;</c>.</summary>
    public string Tag { get; }

    /// <summary>Template worksheets (in the order they are listed).</summary>
    public List<IXLWorksheet> Templates { get; } = new();

    public string? Source { get; set; }

    public string? Key { get; set; }

    public string? Filter { get; set; }

    public string? Sort { get; set; }

    public string Alias { get; set; } = string.Empty;
}

/// <summary>Reads <c>&lt;tag&gt;SET</c> worksheets and clones template worksheets.</summary>
internal sealed class SheetSetProcessor
{
    public const string WorkbookSetName = "<workbook>SET";

    private static readonly Regex SetSheetRegex = new(@"^(?<tag><[^<>]+>).*SET$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    private readonly RenderState _state;

    public SheetSetProcessor(RenderState state)
    {
        _state = state;
    }

    /// <summary>Returns <see langword="true"/> if <paramref name="name"/> is a <c>&lt;tag&gt;SET</c> sheet name (not <c>&lt;workbook&gt;SET</c>).</summary>
    public static bool IsSheetSetName(string name, out string tag)
    {
        tag = string.Empty;
        if (string.Equals(name, WorkbookSetName, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var match = SetSheetRegex.Match(name);
        if (!match.Success)
        {
            return false;
        }

        tag = match.Groups["tag"].Value;
        return true;
    }

    /// <summary>Reads the configuration of every <c>&lt;tag&gt;SET</c> sheet of the workbook.</summary>
    public List<SheetSetConfig> ReadConfigs(IXLWorkbook workbook)
    {
        var result = new List<SheetSetConfig>();
        foreach (var sheet in workbook.Worksheets.ToList())
        {
            if (IsSheetSetName(sheet.Name, out var tag))
            {
                result.Add(ReadConfig(workbook, sheet, tag));
            }
        }

        return result;
    }

    private SheetSetConfig ReadConfig(IXLWorkbook workbook, IXLWorksheet sheet, string tag)
    {
        var config = new SheetSetConfig(sheet, tag);
        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
        for (var r = 1; r <= lastRow; r++)
        {
            var a = CellText(sheet.Cell(r, 1));
            if (a.Length == 0)
            {
                continue;
            }

            var location = $"{sheet.Name}!A{r}";
            if (a.IndexOf(tag, StringComparison.OrdinalIgnoreCase) >= 0 && a.IndexOf('=') < 0)
            {
                var template = SheetNames.Find(workbook, a);
                if (template is null)
                {
                    _state.Warnings.Add($"{location}: эталонный лист '{a}' не найден в шаблоне (template sheet not found).");
                }
                else if (!config.Templates.Contains(template))
                {
                    config.Templates.Add(template);
                }

                continue;
            }

            var cellB = sheet.Cell(r, 2);
            var b = string.Equals(a, "alias", StringComparison.OrdinalIgnoreCase) && !cellB.HasFormula && cellB.Value.IsText
                ? cellB.Value.GetText() // keep spaces of the alias, e.g. "Проект "
                : CellText(cellB);
            if (!TrySetOption(config, a, b))
            {
                var attributes = TagParser.ParseAttributes(a);
                if (attributes.Count == 0)
                {
                    _state.Warnings.Add($"{location}: строка '{a}' не распознана (expected a template sheet name with {tag} or key/value settings).");
                    continue;
                }

                foreach (var pair in attributes)
                {
                    if (!TrySetOption(config, pair.Key, pair.Value))
                    {
                        _state.Warnings.Add($"{location}: неизвестный атрибут '{pair.Key}' (supported: source, key, filter, sort, alias).");
                    }
                }
            }
        }

        if (config.Templates.Count == 0)
        {
            _state.Warnings.Add($"{sheet.Name}: не указаны эталонные листы, содержащие {tag} (no template sheets listed in column A).");
        }

        return config;
    }

    private static bool TrySetOption(SheetSetConfig config, string name, string value)
    {
        switch (name.Trim().ToLowerInvariant())
        {
            case "source":
                config.Source = value.Trim();
                return true;
            case "key":
                config.Key = value.Trim();
                return true;
            case "filter":
                config.Filter = value;
                return true;
            case "sort":
                config.Sort = value;
                return true;
            case "alias":
                config.Alias = value;
                return true;
            default:
                return false;
        }
    }

    internal static string CellText(IXLCell cell)
    {
        if (cell.HasFormula)
        {
            return string.Empty;
        }

        var value = cell.Value;
        return value.IsBlank ? string.Empty : value.ToString(CultureInfo.InvariantCulture).Trim();
    }

    /// <summary>A cloned worksheet together with its context.</summary>
    internal sealed class ClonedSheet
    {
        public ClonedSheet(IXLWorksheet sheet, SheetContext context, Dictionary<string, string> sheetMap)
        {
            Sheet = sheet;
            Context = context;
            SheetMap = sheetMap;
        }

        public IXLWorksheet Sheet { get; }

        public SheetContext Context { get; }

        /// <summary>Template sheet name → clone name for the same object (case-insensitive).</summary>
        public Dictionary<string, string> SheetMap { get; }
    }

    /// <summary>Clones the templates of <paramref name="config"/>. Formulas are rewritten, tags are not processed yet.</summary>
    public List<ClonedSheet> Clone(IXLWorkbook workbook, SheetSetConfig config, IReadOnlyCollection<IXLWorksheet> regularSheets)
    {
        var result = new List<ClonedSheet>();
        if (config.Templates.Count == 0)
        {
            return result;
        }

        var objects = GetObjects(config);
        var position = config.Templates.Min(t => t.Position);
        foreach (var (key, row) in objects)
        {
            var context = new SheetContext(config.Tag, key, row, row?.Table.TableName);
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var clones = new List<IXLWorksheet>();
            foreach (var template in config.Templates)
            {
                var wanted = ReplaceIgnoreCase(template.Name, config.Tag, key);
                var name = SheetNames.MakeValidUnique(workbook, wanted);
                if (!string.Equals(name, wanted, StringComparison.Ordinal))
                {
                    _state.Warnings.Add($"{config.Sheet.Name}: имя листа '{wanted}' недопустимо или занято, создан лист '{name}' (sheet renamed).");
                }

                var clone = template.CopyTo(name, position++);
                clone.Visibility = XLWorksheetVisibility.Visible;
                map[template.Name] = name;
                clones.Add(clone);
                _state.GeneratedSheets++;
                Trace.Verbose($"{config.Sheet.Name}: '{template.Name}' -> '{name}'");
            }

            for (var i = 0; i < clones.Count; i++)
            {
                var clone = clones[i];
                RewriteClone(config.Templates[i], clone, context, map);
                result.Add(new ClonedSheet(clone, context, map));
            }

            // Single clone mode: formulas of ordinary sheets that point to a template now point to its only copy.
            if (row is null)
            {
                foreach (var sheet in regularSheets)
                {
                    RewriteFormulas(sheet, map, literalMap: null);
                }
            }
        }

        return result;
    }

    private List<(string Key, DataRow? Row)> GetObjects(SheetSetConfig config)
    {
        var objects = new List<(string, DataRow?)>();
        if (string.IsNullOrWhiteSpace(config.Source))
        {
            objects.Add((config.Alias, null));
            return objects;
        }

        var table = _state.FindTable(config.Source!);
        if (table is null)
        {
            _state.Warnings.Add($"{config.Sheet.Name}: неизвестная таблица source=\"{config.Source}\" (unknown table).");
            return objects;
        }

        string keyColumn;
        if (string.IsNullOrWhiteSpace(config.Key))
        {
            if (table.Columns.Count == 0)
            {
                _state.Warnings.Add($"{config.Sheet.Name}: таблица '{table.TableName}' не содержит колонок (no columns).");
                return objects;
            }

            keyColumn = table.Columns[0].ColumnName;
        }
        else if (table.Columns.Contains(config.Key!))
        {
            keyColumn = table.Columns[config.Key!]!.ColumnName;
        }
        else
        {
            _state.Warnings.Add($"{config.Sheet.Name}: в таблице '{table.TableName}' нет колонки key=\"{config.Key}\" (unknown column).");
            return objects;
        }

        DataView view;
        try
        {
            view = new DataView(table, config.Filter ?? string.Empty, config.Sort ?? string.Empty, DataViewRowState.CurrentRows);
        }
        catch (Exception ex) when (ex is EvaluateException or SyntaxErrorException or IndexOutOfRangeException or ArgumentException or InvalidExpressionException)
        {
            _state.Warnings.Add($"{config.Sheet.Name}: ошибка в filter/sort для таблицы '{table.TableName}': {ex.Message} (invalid filter or sort).");
            return objects;
        }

        foreach (DataRowView rowView in view)
        {
            var key = CellValues.ToText(rowView.Row[keyColumn], _state.Culture).Trim();
            if (key.Length == 0)
            {
                _state.Warnings.Add($"{config.Sheet.Name}: пустое значение ключа '{keyColumn}' в таблице '{table.TableName}', строка пропущена (empty key).");
                continue;
            }

            objects.Add((key, rowView.Row));
        }

        return objects;
    }

    private static void RewriteClone(IXLWorksheet template, IXLWorksheet clone, SheetContext context, Dictionary<string, string> map)
    {
        // Formulas are taken from the template as written: Worksheet.CopyTo round-trips them through R1C1,
        // which collapses one-cell areas (SUM(C5:C5) -> SUM(C5)) that zquery blocks must be able to grow.
        foreach (var source in template.CellsUsed(XLCellsUsedOptions.Contents))
        {
            if (!source.HasFormula || source.HasArrayFormula)
            {
                continue;
            }

            var rewritten = FormulaRewriter.Rewrite(
                source.FormulaA1,
                name => map.TryGetValue(name, out var mapped) ? mapped : null,
                literal => ReplaceIgnoreCase(literal, context.Tag, context.Key));
            clone.Cell(source.Address.RowNumber, source.Address.ColumnNumber).FormulaA1 = rewritten;
        }

        foreach (var cell in clone.CellsUsed(XLCellsUsedOptions.Contents))
        {
            if (!cell.HasFormula && cell.Value.IsText)
            {
                var text = cell.Value.GetText();
                if (text.IndexOf(context.Tag, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    cell.Value = ReplaceIgnoreCase(text, context.Tag, context.Key);
                }
            }
        }
    }

    internal static void RewriteFormulas(IXLWorksheet sheet, Dictionary<string, string> map, Func<string, string>? literalMap)
    {
        foreach (var cell in sheet.CellsUsed(XLCellsUsedOptions.Contents))
        {
            if (!cell.HasFormula)
            {
                continue;
            }

            var formula = cell.FormulaA1;
            var rewritten = FormulaRewriter.Rewrite(formula, name => map.TryGetValue(name, out var mapped) ? mapped : null, literalMap);
            if (!string.Equals(formula, rewritten, StringComparison.Ordinal))
            {
                cell.FormulaA1 = rewritten;
            }
        }
    }

    internal static string ReplaceIgnoreCase(string text, string oldValue, string newValue)
    {
        if (oldValue.Length == 0)
        {
            return text;
        }

        var index = text.IndexOf(oldValue, StringComparison.OrdinalIgnoreCase);
        if (index < 0)
        {
            return text;
        }

        var sb = new System.Text.StringBuilder(text.Length);
        var start = 0;
        while (index >= 0)
        {
            sb.Append(text, start, index - start).Append(newValue);
            start = index + oldValue.Length;
            index = text.IndexOf(oldValue, start, StringComparison.OrdinalIgnoreCase);
        }

        sb.Append(text, start, text.Length - start);
        return sb.ToString();
    }
}
