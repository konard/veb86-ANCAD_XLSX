using System.Collections.Generic;
using ClosedXML.Excel;

namespace AncadXlsx.Core.Internal;

/// <summary>Settings from the <c>&lt;workbook&gt;SET</c> worksheet (column A — key, column B — value).</summary>
internal sealed class WorkbookSettings
{
    public string? Suffix { get; private set; }

    public bool? Recalculate { get; private set; }

    public List<string> Hide { get; } = new();

    public List<string> Delete { get; } = new();

    public static WorkbookSettings Read(IXLWorkbook workbook, WarningCollector warnings)
    {
        var settings = new WorkbookSettings();
        var sheet = SheetNames.Find(workbook, SheetSetProcessor.WorkbookSetName);
        if (sheet is null)
        {
            return settings;
        }

        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
        for (var r = 1; r <= lastRow; r++)
        {
            var key = SheetSetProcessor.CellText(sheet.Cell(r, 1));
            if (key.Length == 0)
            {
                continue;
            }

            var cellB = sheet.Cell(r, 2);
            var value = cellB.HasFormula ? cellB.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) : SheetSetProcessor.CellText(cellB);
            switch (key.ToLowerInvariant())
            {
                case "suffix":
                    settings.Suffix = value;
                    break;
                case "hide":
                    AddIfNotEmpty(settings.Hide, value);
                    break;
                case "delete":
                    AddIfNotEmpty(settings.Delete, value);
                    break;
                case "recalculate":
                    var flag = TagParser.ParseBool(value);
                    if (flag is null)
                    {
                        warnings.Add($"{sheet.Name}!B{r}: значение recalculate='{value}' не распознано (expected true/false).");
                    }
                    else
                    {
                        settings.Recalculate = flag;
                    }

                    break;
                default:
                    warnings.Add($"{sheet.Name}!A{r}: неизвестный ключ '{key}' (supported: suffix, hide, delete, recalculate).");
                    break;
            }
        }

        return settings;
    }

    private static void AddIfNotEmpty(List<string> list, string value)
    {
        if (value.Length > 0)
        {
            list.Add(value);
        }
    }
}
