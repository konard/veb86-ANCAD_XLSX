using System.Collections.Generic;
using System.Data;
using System.Linq;
using ClosedXML.Excel;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

/// <summary>Stage 2 of the specification: multi-sheet workbooks built from &lt;tag&gt;SET sheets.</summary>
public class MultiSheetTests
{
    private static DataTable PanelsTable()
    {
        var panels = Table("Panels", ("NMO_Name", typeof(string)), ("PowerTotal", typeof(double)), ("Room", typeof(string)));
        panels.Rows.Add("ЩО-1", 12.5, "Электрощитовая");
        panels.Rows.Add("ЩО-2", 7.25, "Коридор");
        return panels;
    }

    private static void BuildPanelTemplate(XLWorkbook wb, bool keyValueConfig)
    {
        var set = wb.AddWorksheet("<panel>SET");
        if (keyValueConfig)
        {
            set.Cell("A1").Value = "source";
            set.Cell("B1").Value = "Panels";
            set.Cell("A2").Value = "key";
            set.Cell("B2").Value = "NMO_Name";
            set.Cell("A3").Value = "<panel>Расчет";
            set.Cell("A4").Value = "<panel>Спец";
        }
        else
        {
            set.Cell("A1").Value = "<zset source=\"Panels\" key=\"NMO_Name\" sort=\"NMO_Name DESC\">";
            set.Cell("A2").Value = "<panel>Расчет";
            set.Cell("A3").Value = "<panel>Спец";
        }

        var calc = wb.AddWorksheet("<panel>Расчет");
        calc.Cell("A1").Value = "Щит <panel>";
        calc.Cell("A2").Value = "Помещение: {{CurrentPanel.Room}}";
        calc.Cell("C5").Value = "Мощность";
        calc.Cell("D5").Value = "{{CurrentPanel.PowerTotal}}";
        calc.Cell("D6").FormulaA1 = "D5*2";

        var spec = wb.AddWorksheet("<panel>Спец");
        spec.Cell("A1").FormulaA1 = "'<panel>Расчет'!D5";
        spec.Cell("A2").FormulaA1 = "\"Итого <panel>: \"&'<panel>Расчет'!D6";
        spec.Cell("A3").Value = "{{panel}} / {{NMO_Name}}";
        spec.Cell("A5").Value = "<zquery source=\"Spec\" filter=\"Panel='{key}'\" sort=\"Name\">";
        spec.Cell("B5").Value = "Name";
        spec.Cell("C5").Value = "Qty";
        spec.Cell("D5").Value = "</zquery>";
        spec.Cell("C6").FormulaA1 = "SUM(C5:C5)";

        var settings = wb.AddWorksheet("<workbook>SET");
        settings.Cell("A1").Value = "delete";
        settings.Cell("B1").Value = "<panel>*";
        settings.Cell("A2").Value = "hide";
        settings.Cell("B2").Value = "<workbook>SET";
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ClonesTemplatesPerPanelAndRewritesFormulas(bool keyValueConfig)
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("panels.xlsx"), wb => BuildPanelTemplate(wb, keyValueConfig));

        var report = Render(dir, template, DataSet(PanelsTable(), SpecTable()));

        Assert.Empty(report.Warnings);
        Assert.Equal(4, report.GeneratedSheetsCount);
        Assert.Equal(4, report.InsertedRowsCount);

        using var wb = Open(report.OutputFilePath);
        var names = wb.Worksheets.Select(ws => ws.Name).ToList();
        var expectedOrder = keyValueConfig
            ? new[] { "ЩО-1Расчет", "ЩО-1Спец", "ЩО-2Расчет", "ЩО-2Спец", "<workbook>SET" }
            : new[] { "ЩО-2Расчет", "ЩО-2Спец", "ЩО-1Расчет", "ЩО-1Спец", "<workbook>SET" };
        Assert.Equal(expectedOrder, names);
        Assert.Equal(XLWorksheetVisibility.VeryHidden, wb.Worksheet("<workbook>SET").Visibility);

        var calc = wb.Worksheet("ЩО-1Расчет");
        Assert.Equal("Щит ЩО-1", calc.Cell("A1").GetString());
        Assert.Equal("Помещение: Электрощитовая", calc.Cell("A2").GetString());
        Assert.Equal(12.5, calc.Cell("D5").GetDouble());
        Assert.Equal(25d, calc.Cell("D6").CachedValue.GetNumber());

        var spec1 = wb.Worksheet("ЩО-1Спец");
        Assert.Equal("'ЩО-1Расчет'!D5", spec1.Cell("A1").FormulaA1);
        Assert.Equal(12.5, spec1.Cell("A1").CachedValue.GetNumber());
        Assert.Equal("\"Итого ЩО-1: \"&'ЩО-1Расчет'!D6", spec1.Cell("A2").FormulaA1);
        Assert.Equal("Итого ЩО-1: 25", spec1.Cell("A2").CachedValue.GetText());
        Assert.Equal("ЩО-1 / ЩО-1", spec1.Cell("A3").GetString());
        Assert.Equal(new[] { "Автомат C16", "Бокс ЩРН-12", "Кабель ВВГнг 3x2.5" }, Enumerable.Range(5, 3).Select(r => spec1.Cell(r, 2).GetString()));
        Assert.Equal("SUM(C5:C7)", spec1.Cell("C8").FormulaA1);
        Assert.Equal(125d, spec1.Cell("C8").CachedValue.GetNumber());

        var spec2 = wb.Worksheet("ЩО-2Спец");
        Assert.Equal("'ЩО-2Расчет'!D5", spec2.Cell("A1").FormulaA1);
        Assert.Equal(7.25, spec2.Cell("A1").CachedValue.GetNumber());
        Assert.Equal("Розетка", spec2.Cell("B5").GetString());
        Assert.Equal("SUM(C5:C5)", spec2.Cell("C6").FormulaA1);
        Assert.Equal(10d, spec2.Cell("C6").CachedValue.GetNumber());
    }

    [Fact]
    public void SingleModeClonesTemplateWithoutTagAndUpdatesRegularSheets()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("all.xlsx"), wb =>
        {
            var summary = wb.AddWorksheet("Сводка");
            summary.Cell("A1").FormulaA1 = "'<all>Итоги'!B1*2";
            var set = wb.AddWorksheet("<all>SET");
            set.Cell("A1").Value = "<all>Итоги";
            var totals = wb.AddWorksheet("<all>Итоги");
            totals.Cell("A1").Value = "Всего позиций";
            totals.Cell("B1").FormulaA1 = "COUNTA(B3:B3)";
            totals.Cell("A3").Value = "<zquery source=\"Spec\">";
            totals.Cell("B3").Value = "Name";
            totals.Cell("C3").Value = "</zquery>";
            var settings = wb.AddWorksheet("<workbook>SET");
            settings.Cell("A1").Value = "delete";
            settings.Cell("B1").Value = "<all>SET";
            settings.Cell("A2").Value = "delete";
            settings.Cell("B2").Value = "<all>Итоги";
            settings.Cell("A3").Value = "delete";
            settings.Cell("B3").Value = "<workbook>SET";
        });

        var report = Render(dir, template, DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        Assert.Equal(1, report.GeneratedSheetsCount);
        using var wb = Open(report.OutputFilePath);
        Assert.Equal(new[] { "Сводка", "Итоги" }, wb.Worksheets.Select(ws => ws.Name));
        Assert.Equal("'Итоги'!B1*2", wb.Worksheet("Сводка").Cell("A1").FormulaA1);
        Assert.Equal(4d, wb.Worksheet("Итоги").Cell("B1").CachedValue.GetNumber());
        Assert.Equal(8d, wb.Worksheet("Сводка").Cell("A1").CachedValue.GetNumber());
    }

    [Fact]
    public void ClonesOfOtherSetsReferToSingleModeCopy()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("mixed.xlsx"), wb =>
        {
            // <panel>SET comes before <all>SET, the panel clones still must point to the single copy.
            var panelSet = wb.AddWorksheet("<panel>SET");
            panelSet.Cell("A1").Value = "<zset source=\"Panels\" key=\"NMO_Name\">";
            panelSet.Cell("A2").Value = "<panel>Доля";
            var share = wb.AddWorksheet("<panel>Доля");
            share.Cell("A1").Value = "{{PowerTotal}}";
            share.Cell("B1").FormulaA1 = "A1/'<all>Итоги'!A1";
            var allSet = wb.AddWorksheet("<all>SET");
            allSet.Cell("A1").Value = "<all>Итоги";
            wb.AddWorksheet("<all>Итоги").Cell("A1").Value = 20;
        });

        var report = Render(dir, template, DataSet(PanelsTable()));

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        Assert.Equal("A1/'Итоги'!A1", wb.Worksheet("ЩО-1Доля").Cell("B1").FormulaA1);
        Assert.Equal(12.5 / 20, wb.Worksheet("ЩО-1Доля").Cell("B1").CachedValue.GetNumber(), 6);
        Assert.Equal(7.25 / 20, wb.Worksheet("ЩО-2Доля").Cell("B1").CachedValue.GetNumber(), 6);
    }

    [Fact]
    public void SingleModeUsesAlias()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("alias.xlsx"), wb =>
        {
            var set = wb.AddWorksheet("<all>SET");
            set.Cell("A1").Value = "alias";
            set.Cell("B1").Value = "Проект ";
            set.Cell("A2").Value = "<all>Лист";
            wb.AddWorksheet("<all>Лист").Cell("A1").Value = "<all>";
        });

        var report = Render(dir, template, DataSet());

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        Assert.Equal("Проект ", wb.Worksheet("Проект Лист").Cell("A1").GetString());
    }

    [Fact]
    public void WarnsAboutUnknownSourceTableAndMissingTemplate()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("bad.xlsx"), wb =>
        {
            var set = wb.AddWorksheet("<panel>SET");
            set.Cell("A1").Value = "<zset source=\"NoSuchTable\">";
            set.Cell("A2").Value = "<panel>Лист";
            set.Cell("A3").Value = "<panel>Нет";
            wb.AddWorksheet("<panel>Лист");
        });

        var report = Render(dir, template, DataSet());

        Assert.Contains(report.Warnings, w => w.Contains("NoSuchTable"));
        Assert.Contains(report.Warnings, w => w.Contains("<panel>Нет"));
        Assert.Equal(0, report.GeneratedSheetsCount);
    }

    [Fact]
    public void SanitizesInvalidSheetNames()
    {
        using var dir = new TempDir();
        var panels = Table("Panels", ("Name", typeof(string)));
        panels.Rows.Add("ЩР/1:A");
        panels.Rows.Add("ЩР/1:A");
        var template = SaveTemplate(dir.File("names.xlsx"), wb =>
        {
            var set = wb.AddWorksheet("<p>SET");
            set.Cell("A1").Value = "<zset source=\"Panels\">";
            set.Cell("A2").Value = "<p>";
            wb.AddWorksheet("<p>").Cell("A1").Value = "{{key}}";
        });

        var report = Render(dir, template, DataSet(panels), new Dictionary<string, object?>());

        Assert.Equal(2, report.GeneratedSheetsCount);
        Assert.Contains(report.Warnings, w => w.Contains("ЩР_1_A"));
        using var wb = Open(report.OutputFilePath);
        Assert.Equal("ЩР/1:A", wb.Worksheet("ЩР_1_A").Cell("A1").GetString());
        Assert.True(wb.Worksheets.Contains("ЩР_1_A (2)"));
    }

    [Fact]
    public void ContextColumnsResolveByTagSourceAndCurrentPrefixes()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("context.xlsx"), wb =>
        {
            var set = wb.AddWorksheet("<panel>SET");
            set.Cell("A1").Value = "<zset source=\"Panels\" key=\"NMO_Name\" filter=\"NMO_Name = 'ЩО-1'\">";
            set.Cell("A2").Value = "<panel>";
            var ws = wb.AddWorksheet("<panel>");
            ws.Cell("A1").Value = "{{panel.Room}}|{{Panels.Room}}|{{Current.Room}}|{{Room}}|{{panel}}";
            ws.Cell("A2").Value = "{{CurrentPanel.PowerTotal}}";
            ws.Cell("A4").Value = "<zquery source=\"Spec\" filter=\"Panel = '{key}'\">";
            ws.Cell("B4").Value = "Qty";
            ws.Cell("C4").Value = "=B{row}/SUM(B{firstRow}:B{lastRow})";
            ws.Cell("D4").Value = "{index}: {Name} ({Panel})";
            ws.Cell("E4").Value = "</zquery>";
        });

        var report = Render(dir, template, DataSet(PanelsTable(), SpecTable()));

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("ЩО-1");
        Assert.Equal("Электрощитовая|Электрощитовая|Электрощитовая|Электрощитовая|ЩО-1", ws.Cell("A1").GetString());
        Assert.Equal(XLDataType.Number, ws.Cell("A2").DataType);
        Assert.Equal("B4/SUM(B4:B6)", ws.Cell("C4").FormulaA1);
        Assert.Equal("B6/SUM(B4:B6)", ws.Cell("C6").FormulaA1);
        Assert.Equal(0.96, ws.Cell("C4").CachedValue.GetNumber(), 6);
        Assert.Equal("1: Кабель ВВГнг 3x2.5 (ЩО-1)", ws.Cell("D4").GetString());
        Assert.Equal("3: Бокс ЩРН-12 (ЩО-1)", ws.Cell("D6").GetString());
    }
}
