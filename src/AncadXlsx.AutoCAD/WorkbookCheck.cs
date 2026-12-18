using System;
using System.Collections.Generic;
using System.IO;
using AncadXlsx.Core;
using ClosedXML.Excel;

namespace AncadXlsx.AutoCAD;

[Serializable]
internal sealed record WorkbookExport(string? OutputFilePath, int EntityCount, string[] Warnings);

public sealed class WorkbookCheck : MarshalByRefObject
{
    internal void Run(XDataEntity[] entities, XDataSchemaRecord[]? schemaRecords = null)
    {
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Check");
        sheet.Cell("B1").Value = "Power";
        sheet.Cell("C1").Value = "Total";
        sheet.Cell("A2").Value = "<zquery source=\"Entities\" sort=\"Power ASC\">";
        sheet.Cell("B2").Value = "Power";
        sheet.Cell("C2").FormulaA1 = "SUM($B$2:B2)";
        sheet.Cell("D2").Value = "</zquery>";

        using var template = new MemoryStream();
        workbook.SaveAs(template);
        template.Position = 0;

        var warnings = new List<string>();
        using var snapshot = XDataTables.Create(entities, warnings, schemaRecords);
        using var output = new MemoryStream();
        var report = new XlsxTemplateEngine().Render(template, output, snapshot);
        output.Position = 0;

        using var data = new XlsxDataReader().ReadToDataSet(output);
        if (data.Tables["Check"]?.Rows[1]["Total"] is not double value || value != 42 ||
            warnings.Count != 0 || report.Warnings.Count != 0 || XlsxDataReader.GetWarnings(data).Count != 0)
        {
            throw new InvalidOperationException("ANCAD_XLSX: the workbook check failed.");
        }
    }

    internal WorkbookExport Export(XDataEntity[] entities, string templatePath, string outputPath, XDataSchemaRecord[]? schemaRecords = null)
    {
        var warnings = new List<string>();
        using var data = XDataTables.Create(entities, warnings, schemaRecords);
        var count = data.Tables["Entities"]!.Rows.Count;
        if (count == 0)
        {
            return new WorkbookExport(null, count, warnings.ToArray());
        }

        var report = new XlsxTemplateEngine().Render(new TemplateExportRequest(templatePath, outputPath, data));
        warnings.AddRange(report.Warnings);
        return new WorkbookExport(report.OutputFilePath, count, warnings.ToArray());
    }
}
