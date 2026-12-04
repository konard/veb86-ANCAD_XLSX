using System;
using System.IO;
using AncadXlsx.Core;
using ClosedXML.Excel;

namespace AncadXlsx.AutoCAD;

public sealed class WorkbookCheck : MarshalByRefObject
{
    public void Run()
    {
        using var workbook = new XLWorkbook();
        var sheet = workbook.AddWorksheet("Check");
        sheet.Cell("A1").Value = "Value";
        sheet.Cell("A2").FormulaA1 = "SUM(20,22)";

        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
        stream.Position = 0;

        using var data = new XlsxDataReader().ReadToDataSet(stream, new XlsxReadOptions { RecalculateFormulas = true });
        if (data.Tables["Check"]?.Rows[0]["Value"] is not double value || value != 42 ||
            XlsxDataReader.GetWarnings(data).Count != 0)
        {
            throw new InvalidOperationException("ANCAD_XLSX: the workbook check failed.");
        }
    }
}
