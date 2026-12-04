using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using AncadXlsx.Core;
using ClosedXML.Excel;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

/// <summary>Stage 4: the reference template committed to <c>examples/</c> renders without warnings.</summary>
public class ExampleTemplateTests
{
    private static string ExamplesDirectory()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            if (File.Exists(Path.Combine(dir.FullName, "AncadXlsx.sln")))
            {
                return Path.Combine(dir.FullName, "examples");
            }
        }

        throw new DirectoryNotFoundException("Repository root (AncadXlsx.sln) not found.");
    }

    [Fact]
    public void RendersReferencePanelReport()
    {
        var examples = ExamplesDirectory();
        var data = new DataSet();
        data.ReadXml(Path.Combine(examples, "data", "panel-report.xml"), XmlReadMode.ReadSchema);
        Assert.Equal(new[] { "Settings", "Panels", "Devices", "Cables" }, data.Tables.Cast<DataTable>().Select(t => t.TableName));

        using var dir = new TempDir();
        var report = new XlsxTemplateEngine().Render(new TemplateExportRequest
        {
            TemplatePath = Path.Combine(examples, "templates", "panel-report.xlsx"),
            OutputPath = dir.File("panel-report.xlsx"),
            Data = data,
            Variables = new Dictionary<string, object?>
            {
                ["ProjectName"] = "Проект",
                ["ProjectCode"] = "ЭМ-2025-01",
                ["ReportDate"] = new DateTime(2025, 1, 31),
            },
        });

        Assert.Empty(report.Warnings);
        Assert.Equal(dir.File("panel-report_ЭМ-2025-01.xlsx"), report.OutputFilePath);
        Assert.Equal(4, report.GeneratedSheetsCount);
        Assert.True(report.FormulasRecalculated);

        using var wb = Open(report.OutputFilePath);
        Assert.Equal(
            new[] { "Титул", "Щиты", "Устройства", "ЩО-1Расчет", "ЩО-2Расчет", "ЩР-1Расчет", "Кабельный_журнал", "<workbook>SET" },
            wb.Worksheets.Select(ws => ws.Name));
        Assert.Equal(XLWorksheetVisibility.VeryHidden, wb.Worksheet("<workbook>SET").Visibility);

        var title = wb.Worksheet("Титул");
        Assert.Equal("Административное здание, 2 этаж", title.Cell("C5").GetString());
        Assert.Equal(new DateTime(2025, 1, 31), title.Cell("C8").GetDateTime());
        Assert.Equal(3d, title.Cell("C9").CachedValue.GetNumber());
        Assert.Equal("Щиты!G7", title.Cell("C10").FormulaA1);
        Assert.Equal(17.415, title.Cell("C10").CachedValue.GetNumber(), 6);
        Assert.Equal("Кабельный_журнал!F8", title.Cell("C11").FormulaA1);
        Assert.Equal(172.5, title.Cell("C11").CachedValue.GetNumber(), 6);

        var calc = wb.Worksheet("ЩР-1Расчет");
        Assert.Equal("Расчет нагрузок щита ЩР-1", calc.Cell("B1").GetString());
        Assert.Equal("Серверная 205", calc.Cell("D2").GetString());
        Assert.Equal(new[] { "ИБП 6 кВА", "Кондиционер", "Розетка 16 А" }, Enumerable.Range(7, 3).Select(r => calc.Cell(r, 3).GetString()));
        Assert.Equal("SUM(G7:G9)", calc.Cell("G10").FormulaA1);
        Assert.Equal(16d, calc.Cell("G10").CachedValue.GetNumber(), 6);
        Assert.Equal(11.2, calc.Cell("G11").CachedValue.GetNumber(), 6);
        Assert.Equal(19.3, calc.Cell("G13").CachedValue.GetNumber(), 6);
        Assert.Equal(XLBorderStyleValues.Thin, calc.Cell("C9").Style.Border.BottomBorder);
    }
}
