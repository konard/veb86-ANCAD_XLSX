using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using AncadXlsx.AutoCAD;
using ClosedXML.Excel;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

public class XDataExportTests
{
    [Fact]
    public void ExportsXDataThroughAWorkbookTemplateAndCopiesMixedReferences()
    {
        using var dir = new TempDir();
        var template = Path.Combine(ExamplesDirectory(), "templates", "xdata-report.xlsx");

        var result = new WorkbookCheck().Export(
            new[] { Device("1", 7.5, "Socket"), Device("2", 2.5, "Panel"), Device("3", 9, "Switch", inSpec: false) },
            template, dir.File("drawing.xlsx"));

        Assert.Empty(result.Warnings);
        Assert.Equal(3, result.EntityCount);
        Assert.Equal(dir.File("drawing_xdata.xlsx"), result.OutputFilePath);
        using var wb = Open(result.OutputFilePath!);
        var report = wb.Worksheet("XDATA");
        Assert.Equal("Panel", report.Cell("D2").GetText());
        Assert.Equal("Socket", report.Cell("D3").GetText());
        Assert.Equal(2.5d, report.Cell("B2").GetDouble());
        Assert.Equal(7.5d, report.Cell("B3").GetDouble());
        Assert.Equal("SUM($B$2:B2)", report.Cell("C2").FormulaA1);
        Assert.Equal("SUM($B$2:B3)", report.Cell("C3").FormulaA1);
        Assert.Equal(10d, report.Cell("C3").CachedValue.GetNumber());
        Assert.Equal("0.00", report.Cell("B3").Style.NumberFormat.Format);
        Assert.Equal(24, report.Row(3).Height);
        Assert.True(report.Cell("A2").IsEmpty());
        Assert.True(report.Cell("E3").IsEmpty());
        Assert.False(wb.TryGetWorksheet("<workbook>SET", out _));
    }

    [Fact]
    public void ProjectsV2TablesAndSparseRepeatItemsByOwner()
    {
        var warnings = new List<string>();
        var entities = new[]
        {
            V2("A", new(1000, "DEVICE_ID"), new(1000, "device-a"),
                new(1000, "spec_1_Name"), new(1000, "Name=kept as value"),
                new(1000, "spec_12_count"), new(1071, 15),
                new(1000, "Power"), new(1040, 1.5),
                new(1000, "Materials"), new(1002, "{"),
                new(1002, "{"), new(1000, "Mark"), new(1000, "CD35"), new(1002, "}"),
                new(1002, "{"), new(1000, "Count"), new(1040, 2.5), new(1002, "}"), new(1002, "}")),
            V2("B", new(1000, "spec_1_count"), new(1071, 3)),
        };

        using var data = XDataTables.Create(entities, warnings);

        Assert.Empty(warnings);
        var objects = data.Tables["Entities"]!;
        Assert.Equal("device-a", objects.Rows[0]["DEVICE_ID"]);
        Assert.Equal("Name=kept as value", objects.Rows[0]["spec_1_Name"]);
        Assert.Equal(1.5d, objects.Rows[0]["Power"]);
        Assert.Equal(DBNull.Value, objects.Rows[1]["Power"]);
        var materials = data.Tables["Table_Materials"]!;
        Assert.Equal("A", materials.Rows[0]["_Handle"]);
        Assert.Equal("CD35", materials.Rows[0]["Mark"]);
        Assert.Equal(2.5d, materials.Rows[1]["Count"]);
        Assert.Equal(2, materials.Rows[1]["_Index"]);
        var repeat = data.Tables["Repeat_spec"]!;
        Assert.Equal(3, repeat.Rows.Count);
        Assert.Equal("Name=kept as value", repeat.Rows[0]["Name"]);
        Assert.Equal(15, repeat.Rows[1]["count"]);
        Assert.Equal(12, repeat.Rows[1]["_Index"]);
        Assert.Equal("B", repeat.Rows[2]["_Handle"]);
        Assert.Equal(3, repeat.Rows[2]["count"]);
    }

    [Fact]
    public void ExportsLegacyGroupsWithoutImportingUnrelatedOrBackupValuesOverV2()
    {
        var warnings = new List<string>();
        var legacy = Entity("A",
            new(1001, "Unrelated"), new(1000, "Extra=ignore"),
            new(1001, "ESMT_LEP_v1.0"), new(1000, "Name=A=B"),
            new(1000, "Материал"), new(1002, "{"), new(1000, "Марка=CD35"), new(1002, "}"));
        var modern = Entity("B",
            new(1001, "BobrovXDATA_V1"), new(1000, "Name=old"),
            new(1001, "BOBROVXDATA"), new(1070, (short)2), new(1000, "Name"), new(1000, "new"));
        var unrelated = Entity("C", new(1001, "Unrelated"), new(1000, "Name=ignore"));

        using var data = XDataTables.Create(new[] { legacy, modern, unrelated }, warnings);

        Assert.Empty(warnings);
        var objects = data.Tables["Entities"]!;
        Assert.Equal(2, objects.Rows.Count);
        Assert.Equal("A=B", objects.Rows[0]["Name"]);
        Assert.Equal("new", objects.Rows[1]["Name"]);
        Assert.False(objects.Columns.Contains("Extra"));
        var material = Assert.Single(data.Tables["Table_Materials"]!.Rows.Cast<System.Data.DataRow>());
        Assert.Equal("CD35", material["Марка"]);
    }

    [Fact]
    public void WarnsAboutDamagedAndNewerDataAndContinuesWithOtherEntities()
    {
        var warnings = new List<string>();
        using var data = XDataTables.Create(new[]
        {
            V2("A", new(1000, "Name"), new(1000, "first"), new(1000, "name"), new(1000, "duplicate"),
                new(1000, "Broken"), new(1002, "{")),
            Entity("B", new(1001, "BobrovXDATA"), new(1070, (short)3), new(1000, "Ignore=future")),
            Device("C", 5, "intact"),
        }, warnings);

        Assert.Equal(3, warnings.Count);
        Assert.Contains(warnings, warning => warning.Contains("[A]") && warning.Contains("Broken"));
        Assert.Contains(warnings, warning => warning.Contains("[B]") && warning.Contains("(3)"));
        var objects = data.Tables["Entities"]!;
        Assert.Equal("first", objects.Rows[0]["Name"]);
        Assert.Equal("intact", objects.Rows[2]["NMO_Name"]);
    }

    private static XDataEntity Device(string handle, double power, string name, bool inSpec = true) => V2(handle,
        new(1000, "Power"), new(1040, power), new(1000, "NMO_Name"), new(1000, name),
        new(1000, "InSpec"), new(1070, (short)(inSpec ? 1 : 0)));

    private static XDataEntity V2(string handle, params XDataValue[] values) =>
        Entity(handle, new XDataValue[] { new(1001, "BobrovXDATA"), new(1070, (short)2) }.Concat(values).ToArray());

    private static XDataEntity Entity(string handle, params XDataValue[] values) => new(handle, "LINE", "0", values);
}
