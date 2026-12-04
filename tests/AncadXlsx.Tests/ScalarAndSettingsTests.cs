using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using AncadXlsx.Core;
using ClosedXML.Excel;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

public class ScalarTests
{
    [Fact]
    public void ResolvesVariablesFirstRowOfTablesAndFormats()
    {
        using var dir = new TempDir();
        var settings = Table("Settings", ("Author", typeof(string)), ("Date", typeof(DateTime)));
        settings.Rows.Add("Иванов И.И.", new DateTime(2025, 1, 31));
        var template = SaveTemplate(dir.File("s.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = "{{Project}}";
            ws.Cell("A2").Value = "{{Count}}";
            ws.Cell("A3").Value = "{{Settings.Author}}";
            ws.Cell("A4").Value = "Разработал: {{ Settings.Author }}, {{Settings.Date:dd.MM.yyyy}}";
            ws.Cell("A5").Value = "{{Settings.Date}}";
            ws.Cell("A6").Value = "{{Ratio:0.00}}";
            ws.Cell("A7").Value = "{{Missing}}!";
        });

        var report = new XlsxTemplateEngine().Render(new TemplateExportRequest
        {
            TemplatePath = template,
            OutputPath = dir.File("out.xlsx"),
            Data = DataSet(settings),
            Variables = new Dictionary<string, object?> { ["Project"] = "ЖК Север", ["Count"] = 15, ["Ratio"] = 0.5 },
            Culture = CultureInfo.InvariantCulture,
        });

        Assert.Single(report.Warnings);
        Assert.Contains("Missing", report.Warnings[0]);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.Equal("ЖК Север", ws.Cell("A1").GetString());
        Assert.Equal(XLDataType.Number, ws.Cell("A2").DataType);
        Assert.Equal(15d, ws.Cell("A2").GetDouble());
        Assert.Equal("Иванов И.И.", ws.Cell("A3").GetString());
        Assert.Equal("Разработал: Иванов И.И., 31.01.2025", ws.Cell("A4").GetString());
        Assert.Equal(XLDataType.DateTime, ws.Cell("A5").DataType);
        Assert.Equal("0.50", ws.Cell("A6").GetString());
        Assert.Equal("!", ws.Cell("A7").GetString());
    }

    [Fact]
    public void WarnsAboutUnknownTableAndColumn()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("s.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = "{{NoTable.Author}}";
            ws.Cell("A2").Value = "{{Spec.NoColumn}}";
        });

        var report = Render(dir, template, DataSet(SpecTable()));

        Assert.Contains(report.Warnings, w => w.Contains("NoTable") && w.Contains("unknown table"));
        Assert.Contains(report.Warnings, w => w.Contains("NoColumn") && w.Contains("unknown column"));
    }
}

public class WorkbookSettingsTests
{
    [Fact]
    public void AppliesSuffixHideDeleteAndRecalculate()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("w.xlsx"), wb =>
        {
            wb.AddWorksheet("Отчет").Cell("A1").FormulaA1 = "Данные!A1*2";
            wb.AddWorksheet("Данные").Cell("A1").Value = 21;
            wb.AddWorksheet("Черновик1");
            wb.AddWorksheet("Черновик2");
            var set = wb.AddWorksheet("<workbook>SET");
            set.Cell("A1").Value = "suffix";
            set.Cell("B1").Value = "_rev1";
            set.Cell("A2").Value = "hide";
            set.Cell("B2").Value = "Данные";
            set.Cell("A3").Value = "delete";
            set.Cell("B3").Value = "Черновик*";
            set.Cell("A4").Value = "delete";
            set.Cell("B4").Value = "<workbook>SET";
            set.Cell("A5").Value = "recalculate";
            set.Cell("B5").Value = "true";
        });

        var report = Render(dir, template, DataSet(), recalculate: false, outputName: "Отчет.xlsx");

        Assert.Empty(report.Warnings);
        Assert.Equal("_rev1", report.FileNameSuffix);
        Assert.Equal(dir.File("Отчет_rev1.xlsx"), report.OutputFilePath);
        Assert.True(File.Exists(report.OutputFilePath));
        Assert.False(File.Exists(dir.File("Отчет.xlsx")));
        Assert.True(report.FormulasRecalculated);

        using var wb = Open(report.OutputFilePath);
        Assert.Equal(new[] { "Отчет", "Данные" }, wb.Worksheets.Select(ws => ws.Name));
        Assert.Equal(XLWorksheetVisibility.VeryHidden, wb.Worksheet("Данные").Visibility);
        Assert.Equal(42d, wb.Worksheet("Отчет").Cell("A1").CachedValue.GetNumber());
    }

    [Fact]
    public void SuffixSupportsPlaceholdersAndSanitizesFileName()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("w.xlsx"), wb =>
        {
            wb.AddWorksheet("S");
            var set = wb.AddWorksheet("<workbook>SET");
            set.Cell("A1").Value = "suffix";
            set.Cell("B1").Value = "_{{Code}}";
        });

        var report = Render(dir, template, DataSet(), new Dictionary<string, object?> { ["Code"] = "ЭМ/2" }, outputName: "report.xlsx");

        Assert.Equal("_ЭМ_2", report.FileNameSuffix);
        Assert.Equal(dir.File("report_ЭМ_2.xlsx"), report.OutputFilePath);
        Assert.Contains(report.Warnings, w => w.Contains("suffix"));
        Assert.True(File.Exists(report.OutputFilePath));
    }

    [Fact]
    public void RecalculateFalseLeavesCalculationToExcel()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("w.xlsx"), wb =>
        {
            wb.AddWorksheet("S").Cell("A1").FormulaA1 = "1/0";
            var set = wb.AddWorksheet("<workbook>SET");
            set.Cell("A1").Value = "recalculate";
            set.Cell("B1").Value = "false";
        });

        var report = Render(dir, template, DataSet(), recalculate: true);

        Assert.False(report.FormulasRecalculated);
        Assert.Empty(report.Warnings); // no evaluation → no formula error warnings
        using var wb = Open(report.OutputFilePath);
        Assert.True(wb.FullCalculationOnLoad);
    }

    [Fact]
    public void WarnsAboutUnknownSheetsAndKeys()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("w.xlsx"), wb =>
        {
            wb.AddWorksheet("S");
            var set = wb.AddWorksheet("<workbook>SET");
            set.Cell("A1").Value = "hide";
            set.Cell("B1").Value = "Nope";
            set.Cell("A2").Value = "color";
            set.Cell("B2").Value = "red";
        });

        var report = Render(dir, template, DataSet());

        Assert.Contains(report.Warnings, w => w.Contains("Nope"));
        Assert.Contains(report.Warnings, w => w.Contains("color"));
    }

    [Fact]
    public void KeepsOneSheetVisibleAndActive()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("w.xlsx"), wb =>
        {
            wb.AddWorksheet("S").SetTabActive();
            var set = wb.AddWorksheet("<workbook>SET");
            set.Cell("A1").Value = "hide";
            set.Cell("B1").Value = "*";
        });

        var report = Render(dir, template, DataSet());

        Assert.Contains(report.Warnings, w => w.Contains("visible"));
        using var wb = Open(report.OutputFilePath);
        Assert.Contains(wb.Worksheets, ws => ws.Visibility == XLWorksheetVisibility.Visible && ws.TabActive);
    }
}

public class ApiTests
{
    [Fact]
    public void RendersStreamsAndSupportsConstructor()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("t.xlsx"), wb => wb.AddWorksheet("S").Cell("A1").Value = "{{X}}");

        using var input = File.OpenRead(template);
        using var output = new MemoryStream();
        var report = new XlsxTemplateEngine().Render(input, output, DataSet(), new Dictionary<string, object?> { ["X"] = 5 });

        Assert.Equal(string.Empty, report.OutputFilePath);
        output.Position = 0;
        using var wb = new XLWorkbook(output);
        Assert.Equal(5d, wb.Worksheet("S").Cell("A1").GetDouble());

        var request = new TemplateExportRequest(template, dir.File("sub/dir/o.xlsx"), DataSet());
        var fileReport = new XlsxTemplateEngine().Render(request);
        Assert.True(File.Exists(fileReport.OutputFilePath));
    }

    [Fact]
    public void ThrowsForMissingTemplate()
    {
        using var dir = new TempDir();
        Assert.Throws<FileNotFoundException>(() => Render(dir, dir.File("none.xlsx"), DataSet()));
    }

    [Fact]
    public void TemplateCanBeOverwrittenByOutput()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("same.xlsx"), wb => wb.AddWorksheet("S").Cell("A1").Value = "{{X}}");

        var report = new XlsxTemplateEngine().Render(new TemplateExportRequest(template, template, DataSet(), new Dictionary<string, object?> { ["X"] = "ok" }));

        using var wb = Open(report.OutputFilePath);
        Assert.Equal("ok", wb.Worksheet("S").Cell("A1").GetString());
    }
}
