using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

/// <summary>Stage 1 of the specification: a bill of materials from a DataTable with a SUM total.</summary>
public class SpecificationTests
{
    private static void BuildSpecTemplate(XLWorkbook wb, string sumTemplate, string? extraAttributes = null)
    {
        var ws = wb.AddWorksheet("Спецификация");
        ws.Cell("A1").Value = "{{Title}}";
        ws.Cell("B3").Value = "Наименование";
        ws.Cell("C3").Value = "Кол-во";
        ws.Cell("D3").Value = "Цена";
        ws.Cell("E3").Value = "Сумма";
        ws.Cell("A4").Value = "<zquery source=\"Spec\" sort=\"Name ASC\"" + (extraAttributes ?? string.Empty) + ">";
        ws.Cell("B4").Value = "Name";
        ws.Cell("C4").Value = "Qty";
        ws.Cell("D4").Value = "Price";
        ws.Cell("E4").Value = sumTemplate;
        ws.Cell("F4").Value = "</zquery>";
        ws.Row(4).Height = 25;
        ws.Range("B4:E4").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        ws.Cell("D4").Style.NumberFormat.Format = "#,##0.00";
        ws.Cell("E4").Style.Fill.BackgroundColor = XLColor.LightYellow;
        ws.Cell("D5").Value = "Итого:";
        ws.Cell("E5").FormulaA1 = "SUM(E4:E4)";
        ws.Cell("E6").FormulaA1 = "E5*1.2";
    }

    [Theory]
    [InlineData("=C{row}*D{row}")]
    [InlineData("=C4*D4")]
    public void BuildsSpecificationWithSumAndCachedValues(string rowFormula)
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("spec.xlsx"), wb => BuildSpecTemplate(wb, rowFormula));

        var report = Render(dir, template, DataSet(SpecTable()), new Dictionary<string, object?> { ["Title"] = "Спецификация оборудования" });

        Assert.Equal(4, report.InsertedRowsCount);
        Assert.Equal(0, report.GeneratedSheetsCount);
        Assert.Empty(report.Warnings);
        Assert.True(report.FormulasRecalculated);
        Assert.Equal(dir.File("out.xlsx"), report.OutputFilePath);

        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("Спецификация");
        Assert.Equal("Спецификация оборудования", ws.Cell("A1").GetString());

        // Sorted by Name ASC (ordinal comparison of DataView is culture-aware; all names are Cyrillic).
        var names = Enumerable.Range(4, 4).Select(r => ws.Cell(r, 2).GetString()).ToArray();
        Assert.Equal(new[] { "Автомат C16", "Бокс ЩРН-12", "Кабель ВВГнг 3x2.5", "Розетка" }, names);

        // Native types.
        Assert.Equal(XLDataType.Number, ws.Cell("C4").DataType);
        Assert.Equal(4d, ws.Cell("C4").GetDouble());
        Assert.Equal(380d, ws.Cell("D4").GetDouble());

        // Row formulas point at their own row.
        for (var r = 4; r <= 7; r++)
        {
            Assert.Equal($"C{r}*D{r}", ws.Cell(r, 5).FormulaA1);
        }

        // Tags are removed.
        Assert.True(ws.Cell("A4").IsEmpty());
        Assert.True(ws.Cell("F4").IsEmpty());
        Assert.True(ws.Cell("F7").IsEmpty());

        // Total moved below the generated rows and covers all of them.
        Assert.Equal("Итого:", ws.Cell("D8").GetString());
        Assert.Equal("SUM(E4:E7)", ws.Cell("E8").FormulaA1);
        Assert.Equal("E8*1.2", ws.Cell("E9").FormulaA1);

        const double expected = 120 * 45.5 + 4 * 380 + 10 * 150 + 1 * 1200;
        Assert.Equal(expected, ws.Cell("E8").CachedValue.GetNumber(), 6);
        Assert.Equal(expected * 1.2, ws.Cell("E9").CachedValue.GetNumber(), 6);
        Assert.Equal(1520d, ws.Cell("E4").CachedValue.GetNumber(), 6);

        // Formatting of the template row is copied to every generated row.
        for (var r = 4; r <= 7; r++)
        {
            Assert.Equal(25, ws.Row(r).Height);
            Assert.Equal(XLBorderStyleValues.Thin, ws.Cell(r, 2).Style.Border.LeftBorder);
            Assert.Equal("#,##0.00", ws.Cell(r, 4).Style.NumberFormat.Format);
            Assert.Equal(XLColor.LightYellow, ws.Cell(r, 5).Style.Fill.BackgroundColor);
        }
    }

    [Fact]
    public void CopiesMergedCellsOfTemplateRow()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("merge.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A2").Value = "<zquery source=\"Spec\">";
            ws.Cell("B2").Value = "Name";
            ws.Range("B2:C2").Merge();
            ws.Cell("D2").Value = "Qty";
            ws.Cell("E2").Value = "</zquery>";
        });

        var report = Render(dir, template, DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        for (var r = 2; r <= 5; r++)
        {
            Assert.True(ws.Cell(r, 2).IsMerged(), $"B{r} must be merged");
            Assert.Equal($"B{r}:C{r}", ws.Cell(r, 2).MergedRange().RangeAddress.ToStringRelative());
        }

        Assert.Equal("Бокс ЩРН-12", ws.Cell("B5").GetString());
        Assert.Equal(1d, ws.Cell("D5").GetDouble());
    }

    [Fact]
    public void WritesNativeTypesAndBlankForDbNull()
    {
        using var dir = new TempDir();
        var table = Table("T", ("Text", typeof(string)), ("Int", typeof(int)), ("Dec", typeof(decimal)), ("Date", typeof(DateTime)), ("Flag", typeof(bool)), ("Long", typeof(long)), ("Span", typeof(TimeSpan)));
        table.Rows.Add("abc", 42, 1.5m, new DateTime(2024, 5, 17), true, 1234567890123L, TimeSpan.FromHours(1.5));
        table.Rows.Add(DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value);
        var template = SaveTemplate(dir.File("types.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("T");
            ws.Cell("A1").Value = "<zquery source=\"T\">";
            var columns = new[] { "Text", "Int", "Dec", "Date", "Flag", "Long", "Span" };
            for (var i = 0; i < columns.Length; i++)
            {
                ws.Cell(1, i + 2).Value = columns[i];
            }

            ws.Cell(1, columns.Length + 2).Value = "</zquery>";
        });

        var report = Render(dir, template, DataSet(table));

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("T");
        Assert.Equal("abc", ws.Cell("B1").GetText());
        Assert.Equal(42d, ws.Cell("C1").GetDouble());
        Assert.Equal(1.5d, ws.Cell("D1").GetDouble());
        Assert.Equal(XLDataType.DateTime, ws.Cell("E1").DataType);
        Assert.Equal(new DateTime(2024, 5, 17), ws.Cell("E1").GetDateTime());
        Assert.True(ws.Cell("F1").GetBoolean());
        Assert.Equal(1234567890123d, ws.Cell("G1").GetDouble());
        Assert.Equal(XLDataType.TimeSpan, ws.Cell("H1").DataType);
        Assert.Equal(TimeSpan.FromHours(1.5), ws.Cell("H1").GetTimeSpan());
        for (var c = 2; c <= 8; c++)
        {
            Assert.True(ws.Cell(2, c).IsEmpty(), $"row 2 column {c} must be blank");
        }
    }

    [Fact]
    public void KeepsEmptyCellsAndConstantsAndSupportsTextPlaceholders()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("t.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").Value = "<zquery source=\"Spec\" sort=\"Qty DESC\">";
            ws.Cell("B1").Value = "{index}. {Name} ({Qty} шт.)";
            ws.Cell("D1").Value = 7;
            ws.Cell("E1").Value = "=ROW()+{index}";
            ws.Cell("F1").Value = "</zquery>";
        });

        var report = Render(dir, template, DataSet(SpecTable()));

        Assert.Empty(report.Warnings);
        using var wb = Open(report.OutputFilePath);
        var ws = wb.Worksheet("S");
        Assert.Equal("1. Кабель ВВГнг 3x2.5 (120 шт.)", ws.Cell("B1").GetString());
        Assert.Equal("4. Бокс ЩРН-12 (1 шт.)", ws.Cell("B4").GetString());
        Assert.True(ws.Cell("C2").IsEmpty());
        Assert.Equal(7d, ws.Cell("D3").GetDouble());
        Assert.Equal(3d + 3d, ws.Cell("E3").CachedValue.GetNumber());
    }
}
