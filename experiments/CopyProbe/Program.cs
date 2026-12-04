// Probe: does Worksheet.CopyTo normalize SUM(C5:C5) to SUM(C5)? Does COUNTA(B3:B3) survive?
using System;
using ClosedXML.Excel;

using var wb = new XLWorkbook();
var ws = wb.AddWorksheet("<p>T");
ws.Cell("C6").FormulaA1 = "SUM(C5:C5)";
ws.Cell("B1").FormulaA1 = "COUNTA(B3:B3)";
ws.Cell("D1").FormulaA1 = "SUM($C$5:$C$5)";
var copy = ws.CopyTo("X", 1);
Console.WriteLine($"orig C6={ws.Cell("C6").FormulaA1} B1={ws.Cell("B1").FormulaA1} D1={ws.Cell("D1").FormulaA1}");
Console.WriteLine($"copy C6={copy.Cell("C6").FormulaA1} B1={copy.Cell("B1").FormulaA1} D1={copy.Cell("D1").FormulaA1}");
copy.Cell("C6").FormulaA1 = "SUM(C5:C5)";
Console.WriteLine($"reset C6={copy.Cell("C6").FormulaA1} R1C1={copy.Cell("C6").FormulaR1C1}");
