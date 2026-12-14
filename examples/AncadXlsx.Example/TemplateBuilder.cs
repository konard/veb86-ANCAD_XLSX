using ClosedXML.Excel;

namespace AncadXlsx.Example;

/// <summary>
/// Builds the reference template <c>examples/templates/panel-report.xlsx</c> (modelled on the
/// <c>uzvmodeltoxlsx</c> export of ZCAD): a title sheet, data sheets filled by <c>&lt;zquery&gt;</c>,
/// a per-panel calculation sheet cloned by <c>&lt;panel&gt;SET</c>, a single-mode cable log cloned by
/// <c>&lt;all&gt;SET</c> and the <c>&lt;workbook&gt;SET</c> settings sheet.
/// The template is committed to the repository; this builder only keeps it reproducible.
/// </summary>
internal static class TemplateBuilder
{
    public static void Save(string path)
    {
        using var wb = new XLWorkbook();
        BuildTitle(wb.AddWorksheet("Титул"));
        BuildPanels(wb.AddWorksheet("Щиты"));
        BuildDevices(wb.AddWorksheet("Устройства"));
        BuildPanelSet(wb.AddWorksheet("<panel>SET"));
        BuildPanelCalculation(wb.AddWorksheet("<panel>Расчет"));
        BuildAllSet(wb.AddWorksheet("<all>SET"));
        BuildCableLog(wb.AddWorksheet("<all>Кабельный_журнал"));
        BuildWorkbookSet(wb.AddWorksheet("<workbook>SET"));
        wb.Worksheet(1).SetTabActive();
        wb.SaveAs(path);
    }

    public static void SaveXData(string path)
    {
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("XDATA");
        sheet.Cell("B1").Value = "Мощность";
        sheet.Cell("C1").Value = "Нарастающий итог";
        sheet.Cell("D1").Value = "Наименование";
        Header(sheet.Range("B1:D1"));
        sheet.Cell("A2").Value = "<zquery source=\"Entities\" filter=\"InSpec = true\" sort=\"Power ASC\">";
        sheet.Cell("B2").Value = "Power";
        sheet.Cell("C2").FormulaA1 = "SUM($B$2:B2)";
        sheet.Cell("D2").Value = "NMO_Name";
        sheet.Cell("E2").Value = "</zquery>";
        DataRow(sheet.Range("B2:D2"));
        sheet.Range("B2:C2").Style.NumberFormat.Format = "0.00";
        sheet.Row(2).Height = 24;
        sheet.Columns("B:C").Width = 22;
        sheet.Column("D").Width = 28;
        Service(sheet, "A2", "E2");

        var settings = workbook.AddWorksheet("<workbook>SET");
        settings.Cell("A1").Value = "suffix";
        settings.Cell("B1").Value = "_xdata";
        settings.Cell("A2").Value = "delete";
        settings.Cell("B2").Value = "<workbook>SET";
        workbook.SaveAs(path);
    }

    private static void Header(IXLRange range)
    {
        range.Style.Font.Bold = true;
        range.Style.Fill.BackgroundColor = XLColor.FromHtml("#DDEBF7");
        range.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        range.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        range.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        range.Style.Alignment.WrapText = true;
    }

    private static void DataRow(IXLRange range)
    {
        range.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        range.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        range.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }

    private static void Service(IXLWorksheet ws, params string[] cells)
    {
        foreach (var address in cells)
        {
            ws.Cell(address).Style.Font.FontColor = XLColor.Gray;
            ws.Cell(address).Style.Font.FontSize = 8;
        }
    }

    private static void Title(IXLWorksheet ws, string range, string text)
    {
        var cells = ws.Range(range);
        cells.Merge();
        cells.FirstCell().Value = text;
        cells.Style.Font.Bold = true;
        cells.Style.Font.FontSize = 14;
    }

    private static void BuildTitle(IXLWorksheet ws)
    {
        Title(ws, "B2:E2", "{{ProjectName}}");
        string[] labels =
        {
            "Шифр проекта:", "Объект:", "Организация:", "Разработал:", "Дата:",
            "Количество щитов:", "Установленная мощность, кВт:", "Длина кабельных линий, м:",
        };
        for (var i = 0; i < labels.Length; i++)
        {
            ws.Cell(4 + i, 2).Value = labels[i];
            ws.Cell(4 + i, 2).Style.Font.Bold = true;
        }

        ws.Cell("C4").Value = "{{ProjectCode}}";
        ws.Cell("C5").Value = "{{Settings.Object}}";
        ws.Cell("C6").Value = "{{Settings.Organization}}";
        ws.Cell("C7").Value = "{{Settings.Author}}";
        ws.Cell("C8").Value = "{{ReportDate}}";
        ws.Cell("C8").Style.NumberFormat.Format = "dd.mm.yyyy";

        // References into data sheets: they follow the rows inserted by <zquery> blocks.
        ws.Cell("C9").FormulaA1 = "COUNTA(Щиты!C4:C4)";
        ws.Cell("C10").FormulaA1 = "Щиты!G5";
        ws.Cell("C10").Style.NumberFormat.Format = "0.000";

        // Reference to the single-mode copy of a template sheet: rewritten to 'Кабельный_журнал'!F5.
        ws.Cell("C11").FormulaA1 = "'<all>Кабельный_журнал'!F5";
        ws.Cell("C11").Style.NumberFormat.Format = "0.0";
        ws.Range("C4:C11").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

        ws.Column("A").Width = 3;
        ws.Column("B").Width = 32;
        ws.Column("C").Width = 48;
    }

    private static void BuildPanels(IXLWorksheet ws)
    {
        Title(ws, "B1:G1", "Перечень щитов");
        string[] headers = { "№", "Щит", "Помещение", "U, В", "Kc", "Pуст, кВт" };
        for (var i = 0; i < headers.Length; i++)
        {
            ws.Cell(3, 2 + i).Value = headers[i];
        }

        Header(ws.Range("B3:G3"));

        // hideTags="true": the tag cells stay in the result and their column is hidden,
        // so the generated workbook can still be recognised as a filled template.
        ws.Cell("A4").Value = "<zquery source=\"Panels\" sort=\"NMO_Name\" hideTags=\"true\">";
        ws.Cell("B4").Value = "={index}";
        ws.Cell("C4").Value = "NMO_Name";
        ws.Cell("D4").Value = "Room";
        ws.Cell("E4").Value = "Voltage";
        ws.Cell("F4").Value = "DemandFactor";
        ws.Cell("G4").Value = "=SUMIF(Устройства!$C:$C,C{row},Устройства!$H:$H)";
        ws.Cell("H4").Value = "</zquery>";
        DataRow(ws.Range("B4:G4"));
        ws.Cell("G4").Style.NumberFormat.Format = "0.000";
        Service(ws, "A4", "H4");

        // The label is in a text column, so XlsxDataReader keeps numeric types of the other columns.
        ws.Cell("D5").Value = "Итого:";
        ws.Cell("D5").Style.Font.Bold = true;
        ws.Cell("G5").FormulaA1 = "SUM(G4:G4)";
        ws.Cell("G5").Style.NumberFormat.Format = "0.000";
        ws.Cell("G5").Style.Font.Bold = true;

        ws.Column("B").Width = 5;
        ws.Column("C").Width = 10;
        ws.Column("D").Width = 24;
        ws.Columns("E:G").Width = 11;
    }

    private static void BuildDevices(IXLWorksheet ws)
    {
        Title(ws, "B1:I1", "Электроприемники");
        string[] headers = { "№", "Щит", "Наименование", "Кол-во", "Pуст ед., кВт", "cos φ", "Pуст, кВт", "Примечание" };
        for (var i = 0; i < headers.Length; i++)
        {
            ws.Cell(3, 2 + i).Value = headers[i];
        }

        Header(ws.Range("B3:I3"));
        ws.Cell("A4").Value = "<zquery source=\"Devices\" sort=\"Panel, Name\">";
        ws.Cell("B4").Value = "={index}";
        ws.Cell("C4").Value = "Panel";
        ws.Cell("D4").Value = "Name";
        ws.Cell("E4").Value = "Qty";
        ws.Cell("F4").Value = "Power";
        ws.Cell("G4").Value = "CosPhi";
        ws.Cell("H4").Value = "=E{row}*F{row}";
        ws.Cell("I4").Value = "Note";
        ws.Cell("J4").Value = "</zquery>";
        DataRow(ws.Range("B4:I4"));
        ws.Cell("F4").Style.NumberFormat.Format = "0.000";
        ws.Cell("H4").Style.NumberFormat.Format = "0.000";
        Service(ws, "A4", "J4");

        ws.Cell("D5").Value = "Итого:";
        ws.Cell("D5").Style.Font.Bold = true;
        ws.Cell("H5").FormulaA1 = "SUM(H4:H4)";
        ws.Cell("H5").Style.NumberFormat.Format = "0.000";
        ws.Cell("H5").Style.Font.Bold = true;

        ws.Column("B").Width = 5;
        ws.Column("C").Width = 8;
        ws.Column("D").Width = 30;
        ws.Columns("E:H").Width = 11;
        ws.Column("I").Width = 24;
    }

    private static void BuildPanelSet(IXLWorksheet ws)
    {
        // Iteration mode: one copy of every listed template sheet per row of Panels; <panel> becomes NMO_Name.
        ws.Cell("A1").Value = "<zset source=\"Panels\" key=\"NMO_Name\" sort=\"NMO_Name\">";
        ws.Cell("A2").Value = "<panel>Расчет";
        ws.Column("A").Width = 60;
    }

    private static void BuildPanelCalculation(IXLWorksheet ws)
    {
        Title(ws, "B1:I1", "Расчет нагрузок щита <panel>");
        ws.Cell("B2").Value = "Помещение:";
        ws.Cell("D2").Value = "{{CurrentPanel.Room}}";
        ws.Cell("B3").Value = "Напряжение, В:";
        ws.Cell("D3").Value = "{{CurrentPanel.Voltage}}";
        ws.Cell("B4").Value = "Коэффициент спроса Kc:";
        ws.Cell("D4").Value = "{{CurrentPanel.DemandFactor}}";
        ws.Range("D2:D4").Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;

        string[] headers = { "№", "Наименование", "Кол-во", "Pуст ед., кВт", "cos φ", "Pуст, кВт", "Iр, А", "Примечание" };
        for (var i = 0; i < headers.Length; i++)
        {
            ws.Cell(6, 2 + i).Value = headers[i];
        }

        Header(ws.Range("B6:I6"));
        ws.Cell("A7").Value = "<zquery source=\"Devices\" filter=\"Panel = '{key}'\" sort=\"Name\">";
        ws.Cell("B7").Value = "={index}";
        ws.Cell("C7").Value = "Name";
        ws.Cell("D7").Value = "Qty";
        ws.Cell("E7").Value = "Power";
        ws.Cell("F7").Value = "CosPhi";
        ws.Cell("G7").Value = "=D{row}*E{row}";
        ws.Cell("H7").Value = "=ROUND(G{row}*1000/(SQRT(3)*$D$3*F{row}),1)";
        ws.Cell("I7").Value = "Note";
        ws.Cell("J7").Value = "</zquery>";
        DataRow(ws.Range("B7:I7"));
        ws.Cell("E7").Style.NumberFormat.Format = "0.000";
        ws.Cell("G7").Style.NumberFormat.Format = "0.000";
        Service(ws, "A7", "J7");

        string[] totals = { "Pуст, кВт:", "Pр = Kc·Pуст, кВт:", "cos φ средневзвешенный:", "Iр, А:" };
        for (var i = 0; i < totals.Length; i++)
        {
            ws.Cell(8 + i, 6).Value = totals[i];
            ws.Cell(8 + i, 6).Style.Font.Bold = true;
            ws.Cell(8 + i, 6).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        }

        ws.Cell("G8").FormulaA1 = "SUM(G7:G7)";
        ws.Cell("G9").FormulaA1 = "ROUND(G8*$D$4,3)";
        ws.Cell("G10").FormulaA1 = "ROUND(SUMPRODUCT(F7:F7,G7:G7)/G8,2)";
        ws.Cell("G11").FormulaA1 = "ROUND(G9*1000/(SQRT(3)*$D$3*G10),1)";
        ws.Range("G8:G11").Style.Font.Bold = true;
        ws.Range("G8:G9").Style.NumberFormat.Format = "0.000";

        ws.Column("B").Width = 5;
        ws.Column("C").Width = 30;
        ws.Columns("D:H").Width = 12;
        ws.Column("F").Width = 24;
        ws.Column("I").Width = 24;
    }

    private static void BuildAllSet(IXLWorksheet ws)
    {
        // Single mode: no source, the template is copied once and "<all>" is removed from its name.
        ws.Cell("A1").Value = "<all>Кабельный_журнал";
        ws.Column("A").Width = 40;
    }

    private static void BuildCableLog(IXLWorksheet ws)
    {
        Title(ws, "B1:F1", "Кабельный журнал, проект {{ProjectCode}}");
        string[] headers = { "Марка", "Откуда", "Куда", "Тип кабеля", "Длина, м" };
        for (var i = 0; i < headers.Length; i++)
        {
            ws.Cell(3, 2 + i).Value = headers[i];
        }

        Header(ws.Range("B3:F3"));
        ws.Cell("A4").Value = "<zquery source=\"Cables\" sort=\"Mark\">";
        ws.Cell("B4").Value = "Mark";
        ws.Cell("C4").Value = "From";
        ws.Cell("D4").Value = "To";
        ws.Cell("E4").Value = "Type";
        ws.Cell("F4").Value = "Length";
        ws.Cell("G4").Value = "</zquery>";
        DataRow(ws.Range("B4:F4"));
        ws.Cell("F4").Style.NumberFormat.Format = "0.0";
        Service(ws, "A4", "G4");

        ws.Cell("E5").Value = "Итого, м:";
        ws.Cell("F5").FormulaA1 = "SUM(F4:F4)";
        ws.Cell("E6").Value = "С запасом 5 %, м:";
        ws.Cell("F6").FormulaA1 = "ROUND(F5*1.05,1)";
        ws.Range("E5:F6").Style.Font.Bold = true;
        ws.Range("F5:F6").Style.NumberFormat.Format = "0.0";

        ws.Column("B").Width = 12;
        ws.Columns("C:D").Width = 10;
        ws.Column("E").Width = 22;
        ws.Column("F").Width = 10;
    }

    private static void BuildWorkbookSet(IXLWorksheet ws)
    {
        string[,] settings =
        {
            { "suffix", "_{{ProjectCode}}" },
            { "delete", "<panel>*" },
            { "delete", "<all>*" },
            { "hide", "<workbook>SET" },
            { "recalculate", "true" },
        };
        for (var i = 0; i < settings.GetLength(0); i++)
        {
            ws.Cell(i + 1, 1).Value = settings[i, 0];
            ws.Cell(i + 1, 2).Value = settings[i, 1];
        }

        ws.Column("A").Width = 14;
        ws.Column("B").Width = 30;
    }
}
