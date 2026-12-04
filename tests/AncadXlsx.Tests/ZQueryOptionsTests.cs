using System.Linq;
using ClosedXML.Excel;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

public class ZQueryOptionsTests
{
    private static string BlockTemplate(TempDir dir, string attributes, string column = "Name") =>
        SaveTemplate(dir.File("block.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = "Заголовок";
            ws.Cell("A2").Value = "<zquery source=\"Spec\" " + attributes + ">";
            ws.Cell("B2").Value = column;
            ws.Cell("C2").Value = "Qty";
            ws.Cell("D2").Value = "</zquery>";
            ws.Cell("A3").Value = "Подвал";
        });

    [Fact]
    public void FiltersAndSortsDescending()
    {
        using var dir = new TempDir();
        var report = Render(dir, BlockTemplate(dir, "filter=\"Panel = 'ЩО-1' AND Qty > 1\" sort=\"Qty DESC\""), DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        Assert.Equal(2, report.InsertedRowsCount);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.Equal(new[] { 120d, 4d }, new[] { ws.Cell("C2").GetDouble(), ws.Cell("C3").GetDouble() });
        Assert.Equal("Подвал", ws.Cell("A4").GetString());
    }

    [Fact]
    public void DeletesTemplateRowWhenEmptyByDefault()
    {
        using var dir = new TempDir();
        var report = Render(dir, BlockTemplate(dir, "filter=\"Qty > 1000\""), DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        Assert.Equal(0, report.InsertedRowsCount);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.Equal("Подвал", ws.Cell("A2").GetString());
    }

    [Fact]
    public void ClearsTemplateRowWhenEmptyAndOnEmptyIsClear()
    {
        using var dir = new TempDir();
        var report = Render(dir, BlockTemplate(dir, "filter=\"Qty > 1000\" onEmpty=\"clear\""), DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.True(ws.Row(2).Cells(1, 4).All(c => c.IsEmpty()));
        Assert.Equal("Подвал", ws.Cell("A3").GetString());
    }

    [Fact]
    public void HideTagsKeepsTagTextInHiddenColumns()
    {
        using var dir = new TempDir();
        var report = Render(dir, BlockTemplate(dir, "hideTags=\"true\""), DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.True(ws.Column(1).IsHidden);
        Assert.True(ws.Column(4).IsHidden);
        Assert.False(ws.Column(2).IsHidden);
        Assert.StartsWith("<zquery", ws.Cell("A2").GetString());
        Assert.True(ws.Cell("A3").IsEmpty());
        Assert.Equal("Кабель ВВГнг 3x2.5", ws.Cell("B2").GetString());
    }

    [Fact]
    public void WarnsAboutUnknownSourceAndKeepsWorking()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("bad.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = "<zquery source=\"Nope\">";
            ws.Cell("B1").Value = "Name";
            ws.Cell("C1").Value = "</zquery>";
            ws.Cell("A2").Value = "after";
        });

        var report = Render(dir, template, DataSet(SpecTable()));

        Assert.Contains(report.Warnings, w => w.Contains("Nope") && w.Contains("unknown table"));
        using var wb = Open(report.OutputFilePath);
        Assert.Equal("after", wb.Worksheet("S").Cell("A1").GetString());
    }

    [Fact]
    public void WarnsAboutUnknownColumnAndClearsCell()
    {
        using var dir = new TempDir();
        var report = Render(dir, BlockTemplate(dir, string.Empty, column: "NoSuchColumn"), DataSet(SpecTable()));

        Assert.Contains(report.Warnings, w => w.Contains("NoSuchColumn") && w.Contains("unknown column"));
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.True(ws.Cell("B2").IsEmpty());
        Assert.Equal(120d, ws.Cell("C2").GetDouble());
    }

    [Fact]
    public void WarnsAboutInvalidFilter()
    {
        using var dir = new TempDir();
        var report = Render(dir, BlockTemplate(dir, "filter=\"Qty >>> 1\""), DataSet(SpecTable()));

        Assert.Contains(report.Warnings, w => w.Contains("filter"));
    }

    [Fact]
    public void WarnsAboutExcelFormulaErrors()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("err.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").FormulaA1 = "1/0";
            ws.Cell("A2").FormulaA1 = "A1+1";
            ws.Cell("A3").FormulaA1 = "1+1";
        });

        var report = Render(dir, template, DataSet());

        Assert.Contains(report.Warnings, w => w.Contains("S!A1") && w.Contains("#DIV/0!"));
        Assert.Contains(report.Warnings, w => w.Contains("S!A2"));
        Assert.DoesNotContain(report.Warnings, w => w.Contains("S!A3"));
        using var wb = Open(report.OutputFilePath);
        Assert.Equal(XLError.DivisionByZero, wb.Worksheet("S").Cell("A1").CachedValue.GetError());
    }

    [Fact]
    public void ProcessesSeveralBlocksOnOneSheet()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("two.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = "<zquery source=\"Spec\" filter=\"Panel='ЩО-1'\">";
            ws.Cell("B1").Value = "Name";
            ws.Cell("C1").Value = "</zquery>";
            ws.Cell("B2").FormulaA1 = "COUNTA(B1:B1)";
            ws.Cell("A4").Value = "<zquery source=\"Spec\" filter=\"Panel='ЩО-2'\">";
            ws.Cell("B4").Value = "Name";
            ws.Cell("C4").Value = "</zquery>";
            ws.Cell("B5").FormulaA1 = "COUNTA(B4:B4)";
        });

        var report = Render(dir, template, DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        Assert.Equal(4, report.InsertedRowsCount);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.Equal("COUNTA(B1:B3)", ws.Cell("B4").FormulaA1);
        Assert.Equal(3d, ws.Cell("B4").CachedValue.GetNumber());
        Assert.Equal("Розетка", ws.Cell("B6").GetString());
        Assert.Equal("COUNTA(B6:B6)", ws.Cell("B7").FormulaA1);
        Assert.Equal(1d, ws.Cell("B7").CachedValue.GetNumber());
    }
}
