// Probe of ClosedXML behaviours the engine relies on (row insertion, formula shifting,
// sheet copying, recalculation). Run: dotnet run --project experiments/ClosedXmlProbe
using System;
using System.IO;
using ClosedXML.Excel;

var wb = new XLWorkbook();
var ws = wb.AddWorksheet("Spec");
var other = wb.AddWorksheet("Other");
ws.Cell(9, 1).Value = "hdr";
ws.Cell(10, 1).Value = "Name"; ws.Cell(10, 2).Value = 2; ws.Cell(10, 3).Value = 3;
ws.Cell(10, 4).FormulaA1 = "B10*C10";
ws.Row(10).Style.Fill.BackgroundColor = XLColor.Yellow;
ws.Row(10).Height = 30;
ws.Cell(10, 2).Style.Border.OutsideBorder = XLBorderStyleValues.Thick;
ws.Range("E10:F10").Merge();
ws.Cell(12, 4).FormulaA1 = "SUM(D10:D10)";
ws.Cell(13, 4).FormulaA1 = "SUM(D10:D11)";
ws.Cell(14, 4).FormulaA1 = "SUM(D9:D10)";
ws.Cell(15, 4).FormulaA1 = "D10";
other.Cell(1, 1).FormulaA1 = "SUM(Spec!D10:D10)";
other.Cell(2, 1).FormulaA1 = "Spec!D12";

ws.Row(10).InsertRowsBelow(3);
Console.WriteLine("After InsertRowsBelow(3):");
for (int r = 10; r <= 18; r++)
  Console.WriteLine($"  r{r}: D='{ws.Cell(r, 4).FormulaA1}' fill={ws.Cell(r, 2).Style.Fill.BackgroundColor} border={ws.Cell(r,2).Style.Border.LeftBorder} h={ws.Row(r).Height} merged={ws.Cell(r,5).IsMerged()}");
Console.WriteLine($"  Other A1='{other.Cell(1,1).FormulaA1}' A2='{other.Cell(2,1).FormulaA1}'");

// Copy row 10 to row 11 via range CopyTo
ws.Row(10).CopyTo(ws.Row(11));
Console.WriteLine($"CopyTo row11: A='{ws.Cell(11,1).Value}' D='{ws.Cell(11,4).FormulaA1}' merged={ws.Cell(11,5).IsMerged()} h={ws.Row(11).Height}");
var rng = ws.Range(10, 1, 10, 6);
rng.CopyTo(ws.Cell(12, 1));
Console.WriteLine($"Range CopyTo row12: A='{ws.Cell(12,1).Value}' D='{ws.Cell(12,4).FormulaA1}' merged={ws.Cell(12,5).IsMerged()}");

// Sheet copy with special names
var tpl = wb.AddWorksheet("<panel>Расчет");
tpl.Cell(5, 4).Value = 42;
var tpl2 = wb.AddWorksheet("<panel>Схема");
tpl2.Cell(1, 1).FormulaA1 = "'<panel>Расчет'!D5*2";
var copy = tpl2.CopyTo("ЩО-1Схема");
Console.WriteLine($"Copied sheet formula: '{copy.Cell(1,1).FormulaA1}' pos={copy.Position}");
copy.Cell(1, 1).FormulaA1 = "'ЩО-1Расчет'!D5*2";
tpl.CopyTo("ЩО-1Расчет");

// Formula error
var e = wb.AddWorksheet("Err");
e.Cell(1, 1).FormulaA1 = "1/0";
e.Cell(2, 1).FormulaA1 = "FOOBAR(1)";
e.Cell(3, 1).Value = new DateTime(2024, 5, 1);
e.Cell(4, 1).Value = 1.5m;
wb.RecalculateAllFormulas();
Console.WriteLine($"Copy formula value={copy.Cell(1,1).Value} err1={e.Cell(1,1).Value} type={e.Cell(1,1).Value.Type} err2={e.Cell(2,1).Value} date fmt='{e.Cell(3,1).Style.DateFormat.Format}' numfmtId={e.Cell(3,1).Style.NumberFormat.NumberFormatId}");
Console.WriteLine($"NeedsRecalc={e.Cell(1,1).NeedsRecalculation}");
var path = Path.Combine(Path.GetTempPath(), "probe.xlsx");
wb.SaveAs(path, new SaveOptions { EvaluateFormulasBeforeSaving = true });
using var z = System.IO.Compression.ZipFile.OpenRead(path);
foreach (var en in z.Entries)
  if (en.FullName.Contains("sheet")) {
    using var sr = new StreamReader(en.Open());
    var t = sr.ReadToEnd();
    var i = t.IndexOf("<f>");
    if (i >= 0) Console.WriteLine($"{en.FullName}: {t.Substring(i, Math.Min(120, t.Length - i))}");
  }

// Reading formula values from a file saved without cached values.
var p2 = Path.Combine(Path.GetTempPath(), "probe2.xlsx");
using (var w2 = new XLWorkbook()) {
  var s = w2.AddWorksheet("S");
  s.Cell(1, 1).Value = 2; s.Cell(1, 2).FormulaA1 = "A1*21";
  s.Cell(2, 2).FormulaA1 = "BADFUNC(1)";
  w2.SaveAs(p2);
}
using (var w3 = new XLWorkbook(p2)) {
  var c = w3.Worksheet("S").Cell(1, 2);
  Console.WriteLine($"Loaded: needsRecalc={c.NeedsRecalculation} cached={c.CachedValue} value={c.Value} type={c.Value.Type}");
  try { Console.WriteLine($"bad: {w3.Worksheet("S").Cell(2,2).Value}"); } catch (Exception ex) { Console.WriteLine("bad threw " + ex.GetType().Name + ": " + ex.Message); }
}
