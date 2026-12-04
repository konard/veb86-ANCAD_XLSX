using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using AncadXlsx.Core;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

/// <summary>Keeps the code samples of README.md working.</summary>
public class ReadmeTests
{
    [Fact]
    public void QuickStartAndReadBackWork()
    {
        using var dir = new TempDir();
        var template = SaveTemplate(dir.File("template.xlsx"), wb =>
        {
            var ws = wb.AddWorksheet("Спецификация");
            ws.Cell("A1").Value = "{{ProjectName}}";
            ws.Cell("B2").Value = "Наименование";
            ws.Cell("C2").Value = "Мощность";
            ws.Cell("A3").Value = "<zquery source=\"Devices\" sort=\"NMO_Name\">";
            ws.Cell("B3").Value = "NMO_Name";
            ws.Cell("C3").Value = "Power";
            ws.Cell("D3").Value = "</zquery>";
            ws.Cell("B4").Value = "Итого:";
            ws.Cell("C4").FormulaA1 = "SUM(C3:C3)";
        });

        var data = new DataSet();
        var devices = data.Tables.Add("Devices");
        devices.Columns.Add("NMO_Name", typeof(string));
        devices.Columns.Add("Power", typeof(double));
        devices.Rows.Add("Светильник", 0.036);
        devices.Rows.Add("Розетка", 0.3);

        IXlsxTemplateEngine engine = new XlsxTemplateEngine();
        var report = engine.Render(new TemplateExportRequest
        {
            TemplatePath = template,
            OutputPath = dir.File("result.xlsx"),
            Data = data,
            Variables = new Dictionary<string, object?> { ["ProjectName"] = "Жилой дом", ["Date"] = DateTime.Today },
            RecalculateFormulas = true,
        });

        Assert.Empty(report.Warnings);
        Assert.Equal(2, report.InsertedRowsCount);
        using (var wb = Open(report.OutputFilePath))
        {
            var ws = wb.Worksheet("Спецификация");
            Assert.Equal("Жилой дом", ws.Cell("A1").GetString());
            Assert.Equal("Розетка", ws.Cell("B3").GetString());
            Assert.Equal("Светильник", ws.Cell("B4").GetString());
            Assert.Equal("SUM(C3:C4)", ws.Cell("C5").FormulaA1);
            Assert.Equal(0.336, ws.Cell("C5").CachedValue.GetNumber(), 9);
        }

        IXlsxDataReader reader = new XlsxDataReader();
        var ds = reader.ReadToDataSet(report.OutputFilePath, new XlsxReadOptions
        {
            Sheets = new[] { "Спецификация" },
            HeaderRowNumber = 2,
            FirstColumnNumber = 2,
            RecalculateFormulas = true,
            ColumnTypes = new Dictionary<string, Type> { ["Мощность"] = typeof(decimal) },
            Culture = CultureInfo.InvariantCulture,
        });

        Assert.Empty(XlsxDataReader.GetWarnings(ds));
        var table = ds.Tables["Спецификация"]!;
        Assert.Equal(new[] { "Наименование", "Мощность" }, ColumnNames(table));
        Assert.Equal(typeof(decimal), table.Columns["Мощность"]!.DataType);
        Assert.Equal(3, table.Rows.Count); // two devices and the total row
        Assert.Equal("Розетка", table.Rows[0]["Наименование"]);
        Assert.Equal(0.3m, table.Rows[0]["Мощность"]);
        Assert.Equal("Итого:", table.Rows[2]["Наименование"]);
        Assert.Equal(0.336m, table.Rows[2]["Мощность"]);
    }

    private static string[] ColumnNames(DataTable table)
    {
        var names = new string[table.Columns.Count];
        for (var i = 0; i < names.Length; i++)
        {
            names[i] = table.Columns[i].ColumnName;
        }

        return names;
    }
}
