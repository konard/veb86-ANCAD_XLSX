using System;
using System.Collections.Generic;
using System.Data;
using AncadXlsx.Core;
using ClosedXML.Excel;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

public class ReaderTests
{
    private static string SampleWorkbook(TempDir dir) => SaveTemplate(dir.File("data.xlsx"), wb =>
    {
        var ws = wb.AddWorksheet("Panels");
        ws.Cell("A1").Value = "NMO_Name";
        ws.Cell("B1").Value = "Power";
        ws.Cell("C1").Value = "Total";
        ws.Cell("D1").Value = "Power"; // duplicate header
        ws.Cell("E1").Value = "Date";
        ws.Cell("A2").Value = "ЩО-1";
        ws.Cell("B2").Value = 10;
        ws.Cell("C2").FormulaA1 = "B2*2";
        ws.Cell("D2").Value = 1;
        ws.Cell("E2").Value = new DateTime(2024, 1, 2);
        ws.Cell("A4").Value = "ЩО-2"; // row 3 is empty
        ws.Cell("C4").FormulaA1 = "1/0";
        ws.Cell("E4").Value = new DateTime(2024, 3, 4);

        var hidden = wb.AddWorksheet("Hidden");
        hidden.Cell("A1").Value = "X";
        hidden.Cell("A2").Value = 1;
        hidden.Visibility = XLWorksheetVisibility.Hidden;

        var tableSheet = wb.AddWorksheet("Tables");
        tableSheet.Cell("B3").Value = "Name";
        tableSheet.Cell("C3").Value = "Qty";
        tableSheet.Cell("B4").Value = "Кабель";
        tableSheet.Cell("C4").Value = 5;
        tableSheet.Cell("B5").Value = "Автомат";
        tableSheet.Cell("C5").Value = 2;
        tableSheet.Range("B3:C5").CreateTable("Materials");
    });

    [Fact]
    public void ReadsVisibleSheetsWithHeaderTypesAndFormulaValues()
    {
        using var dir = new TempDir();
        var path = SampleWorkbook(dir);

        var data = new XlsxDataReader().ReadToDataSet(path);

        Assert.Equal(new[] { "Panels", "Tables" }, new[] { data.Tables[0].TableName, data.Tables[1].TableName });
        Assert.Equal(2, data.Tables.Count);
        var panels = data.Tables["Panels"]!;
        Assert.Equal(new[] { "NMO_Name", "Power", "Total", "Power_2", "Date" }, Columns(panels));
        Assert.Equal(2, panels.Rows.Count); // empty row skipped
        Assert.Equal(typeof(double), panels.Columns["Power"]!.DataType);
        Assert.Equal(typeof(DateTime), panels.Columns["Date"]!.DataType);
        Assert.Equal(typeof(string), panels.Columns["Total"]!.DataType); // 20 and #DIV/0! are mixed
        Assert.Equal("ЩО-1", panels.Rows[0]["NMO_Name"]);
        Assert.Equal(10d, panels.Rows[0]["Power"]);
        Assert.Equal("20", panels.Rows[0]["Total"]);
        Assert.Equal(DBNull.Value, panels.Rows[1]["Power"]);
        Assert.Equal("#DIV/0!", panels.Rows[1]["Total"]);
        Assert.Equal(new DateTime(2024, 3, 4), panels.Rows[1]["Date"]);
        Assert.Contains(XlsxDataReader.GetWarnings(data), w => w.Contains("Panels!C4") && w.Contains("#DIV/0!"));
    }

    [Fact]
    public void ReadsExcelTablesAndExplicitSheets()
    {
        using var dir = new TempDir();
        var path = SampleWorkbook(dir);

        var data = new XlsxDataReader().ReadToDataSet(path, new XlsxReadOptions
        {
            Sheets = new[] { "Hidden", "Missing" },
            Tables = new[] { "materials" },
            ColumnTypes = new Dictionary<string, Type> { ["Qty"] = typeof(int) },
        });

        Assert.Equal(2, data.Tables.Count);
        Assert.Equal(1d, data.Tables["Hidden"]!.Rows[0]["X"]);
        var materials = data.Tables["Materials"]!;
        Assert.Equal(new[] { "Name", "Qty" }, Columns(materials));
        Assert.Equal(typeof(int), materials.Columns["Qty"]!.DataType);
        Assert.Equal(2, materials.Rows.Count);
        Assert.Equal("Автомат", materials.Rows[1]["Name"]);
        Assert.Equal(2, materials.Rows[1]["Qty"]);
        Assert.Contains(XlsxDataReader.GetWarnings(data), w => w.Contains("Missing"));
    }

    [Fact]
    public void ReadsHiddenSheetsWhenRequestedAndAllTextWithoutInference()
    {
        using var dir = new TempDir();
        var path = SampleWorkbook(dir);

        var data = new XlsxDataReader().ReadToDataSet(path, new XlsxReadOptions { IncludeHiddenSheets = true, InferColumnTypes = false });

        Assert.Equal(3, data.Tables.Count);
        Assert.Equal(typeof(string), data.Tables["Panels"]!.Columns["Power"]!.DataType);
        Assert.Equal("10", data.Tables["Panels"]!.Rows[0]["Power"]);
    }

    [Fact]
    public void RoundTripsRenderedWorkbook()
    {
        // The tag in column A is cleared after rendering, so data starts in column B.
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("t.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("Out");
            ws.Cell("B1").Value = "Name";
            ws.Cell("C1").Value = "Qty";
            ws.Cell("D1").Value = "Sum";
            ws.Cell("A2").Value = "<zquery source=\"Spec\">";
            ws.Cell("B2").Value = "Name";
            ws.Cell("C2").Value = "Qty";
            ws.Cell("D2").Value = "=C{row}*{Price}";
            ws.Cell("E2").Value = "</zquery>";
        });
        var report = Render(dir, template, DataSet(SpecTable()));
        Assert.Empty(report.Warnings);

        var data = new XlsxDataReader().ReadToDataSet(report.OutputFilePath);
        var table = data.Tables["Out"]!;
        Assert.Equal(new[] { "Name", "Qty", "Sum" }, Columns(table));
        Assert.Equal(4, table.Rows.Count);
        Assert.Equal(120 * 45.5, (double)table.Rows[0]["Sum"], 6);
        Assert.Empty(XlsxDataReader.GetWarnings(data));
    }

    private static string[] Columns(DataTable table)
    {
        var result = new string[table.Columns.Count];
        for (var i = 0; i < result.Length; i++)
        {
            result[i] = table.Columns[i].ColumnName;
        }

        return result;
    }
}
