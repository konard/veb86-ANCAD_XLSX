using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using AncadXlsx.AutoCAD;
using ClosedXML.Excel;
using Newtonsoft.Json.Linq;
using Xunit;
using static AncadXlsx.Tests.TestHelpers;

namespace AncadXlsx.Tests;

public class XDataDefaultsTests
{
    [Fact]
    public void ResolvesTheIssueSchemaPerEntityWithoutWritingDefaultsIntoXData()
    {
        var warnings = new List<string>();
        var entities = new[] { Device("1", "vcam"), Device("2", "Electrical"), Device("3", "Cable"), Device("4", "SuperLine") };
        using var data = XDataTables.Create(entities, warnings, IssueSchema());
        var rows = data.Tables["Entities"]!.Rows;
        Assert.Empty(warnings);
        Assert.Equal("Device", rows[0]["SYSTEMTYPE"]);
        Assert.Equal("Камера наблюдения", rows[0]["DeviceType"]);
        Assert.Equal("Электропотребитель", rows[1]["DeviceType"]);
        Assert.Equal("Cable", rows[2]["SYSTEMTYPE"]);
        Assert.IsType<int>(rows[2]["CABLE_RoundTo"]);
        Assert.Equal(1, rows[2]["CABLE_RoundTo"]);
        Assert.Equal(1d, rows[2]["CABLE_Add"]);
        Assert.Equal(1d, rows[2]["CABLE_Scale"]);
        Assert.Equal(1.3d, rows[2]["CABLE_KReserve"]);
        Assert.Equal(true, rows[2]["CABLE_AutoGen"]);
        Assert.Equal("SuperLine", rows[3]["SYSTEMTYPE"]);
        Assert.Equal(DBNull.Value, rows[0]["CABLE_KReserve"]);
        Assert.Equal(DBNull.Value, rows[2]["DeviceType"]);
        Assert.Equal(DBNull.Value, rows[0]["NMO_Name"]);
        Assert.All(entities, entity => Assert.Equal(4, entity.Values.Length));
    }

    [Fact]
    public void PreservesExplicitValuesIncludingEmptyZeroFalseAndUnknownFields()
    {
        var warnings = new List<string>();
        using var data = XDataTables.Create(new[]
        {
            Device("1", "Electrical", new(1000, "systemtype"), new(1000, "Custom"),
                new(1000, "DeviceType"), new(1000, ""), new(1000, "NMO_Name"), new(1000, "Stored calculation"),
                new(1000, "CustomField"), new(1000, "kept")),
            Device("2", "Cable", new(1000, "CABLE_RoundTo"), new(1071, 0),
                new(1000, "CABLE_Add"), new(1040, 0d), new(1000, "CABLE_AutoGen"), new(1070, (short)0)),
        }, warnings, IssueSchema());
        Assert.Empty(warnings);
        var rows = data.Tables["Entities"]!.Rows;
        Assert.Equal("Custom", rows[0]["SYSTEMTYPE"]);
        Assert.Equal("", rows[0]["DeviceType"]);
        Assert.Equal("Stored calculation", rows[0]["NMO_Name"]);
        Assert.Equal("kept", rows[0]["CustomField"]);
        Assert.Equal(0, rows[1]["CABLE_RoundTo"]);
        Assert.Equal(0d, rows[1]["CABLE_Add"]);
        Assert.Equal(false, rows[1]["CABLE_AutoGen"]);
    }

    [Fact]
    public void ExportsInheritedValuesThroughWorkbookFiltersWithNativeCellTypes()
    {
        using var dir = new TempDir();
        var template = dir.File("template.xlsx");
        using (var workbook = new XLWorkbook())
        {
            var sheet = workbook.AddWorksheet("Devices");
            sheet.Cell("A1").Value = "<zquery source=\"Entities\" filter=\"SYSTEMTYPE = 'Device'\" sort=\"_Handle\">";
            sheet.Cell("B1").Value = "DeviceType";
            sheet.Cell("C1").Value = "</zquery>";
            sheet = workbook.AddWorksheet("Cables");
            sheet.Cell("A1").Value = "<zquery source=\"Entities\" filter=\"SYSTEMTYPE = 'Cable'\">";
            sheet.Cell("B1").Value = "CABLE_KReserve";
            sheet.Cell("C1").Value = "CABLE_RoundTo";
            sheet.Cell("D1").Value = "CABLE_AutoGen";
            sheet.Cell("E1").Value = "</zquery>";
            workbook.SaveAs(template);
        }
        var result = new WorkbookCheck().Export(new[] { Device("1", "VCAM"), Device("2", "Electrical"), Device("3", "Cable") },
            template, dir.File("output.xlsx"), IssueSchema());
        Assert.Empty(result.Warnings);
        using var output = Open(result.OutputFilePath!);
        Assert.Equal("Камера наблюдения", output.Worksheet("Devices").Cell("B1").GetText());
        Assert.Equal("Электропотребитель", output.Worksheet("Devices").Cell("B2").GetText());
        var cables = output.Worksheet("Cables");
        Assert.Equal(1.3, cables.Cell("B1").GetDouble());
        Assert.Equal(1, cables.Cell("C1").GetDouble());
        Assert.True(cables.Cell("D1").GetBoolean());
    }

    [Fact]
    public void WarnsForDamagedRecordsAndUnknownTemplatesWhileKeepingStoredData()
    {
        var warnings = new List<string>();
        var records = IssueSchema().Concat(new[]
        {
            new XDataSchemaRecord("PARAMETERS/Broken", new XDataValue[] { new(1, "id") }),
            new XDataSchemaRecord("TEMPLATES/Broken", new XDataValue[] { new(1, "parameters"), new(302, "[") }),
        }).ToArray();
        using var data = XDataTables.Create(new[] { Device("A", "Missing", new(1000, "Name"), new(1000, "kept")), Device("B", "VCAM") }, warnings, records);
        Assert.Equal(3, warnings.Count);
        Assert.Contains(warnings, text => text.Contains("PARAMETERS/Broken"));
        Assert.Contains(warnings, text => text.Contains("TEMPLATES/Broken"));
        Assert.Contains(warnings, text => text.Contains("Missing"));
        Assert.Equal("kept", data.Tables["Entities"]!.Rows[0]["Name"]);
        Assert.Equal("Device", data.Tables["Entities"]!.Rows[1]["SYSTEMTYPE"]);
    }

    [Fact]
    public void IgnoresDefaultsForUnassignedAndNewerEntitiesAndPreservesLegacyData()
    {
        var warnings = new List<string>();
        using var data = XDataTables.Create(new[]
        {
            new XDataEntity("A", "LINE", "0", new XDataValue[] { new(1001, "BobrovXDATA"), new(1070, (short)2), new(1000, "Name"), new(1000, "no template") }),
            new XDataEntity("B", "LINE", "0", new XDataValue[] { new(1001, "SMARTLINE"), new(1000, "Name=legacy") }),
            new XDataEntity("C", "LINE", "0", new XDataValue[] { new(1001, "BobrovXDATA"), new(1070, (short)3) }),
        }, warnings, IssueSchema());
        Assert.Single(warnings);
        Assert.False(data.Tables["Entities"]!.Columns.Contains("SYSTEMTYPE"));
        Assert.Equal("legacy", data.Tables["Entities"]!.Rows[1]["Name"]);
    }

    [Fact]
    public void HandlesEncodedNamesJsonStringsNullDefaultsAndInvalidDefaultTypes()
    {
        var warnings = new List<string>();
        var records = new[]
        {
            new XDataSchemaRecord("PARAMETERS/_Name", new XDataValue[]
            {
                new(303, "\"i"), new(303, "d\""), new(300, "_Name"), new(1, "type"), new(300, "String"),
                new(1, "default"), new(302, "\"2026-12-18T00:00:00Z\""),
            }),
            new XDataSchemaRecord("PARAMETERS/Count", new XDataValue[]
            {
                new(1, "id"), new(300, "Count"), new(1, "type"), new(300, "Integer"), new(1, "default"), new(90, 2),
            }),
            new XDataSchemaRecord("TEMPLATES/Test", new XDataValue[]
            {
                new(1, "id"), new(300, "Test"), new(1, "parameters"), new(302, "[\"_Name\",{\"id\":\"Count\",\"default\":3}]"),
            }),
            new XDataSchemaRecord("TEMPLATES/Null", new XDataValue[]
            {
                new(1, "id"), new(300, "Null"), new(1, "parameters"), new(302, "[{\"id\":\"_Name\",\"default\":null},{\"id\":\"Count\",\"default\":\"bad\"}]"),
            }),
        };
        using var data = XDataTables.Create(new[] { Device("A", "Test"), Device("B", "Null") }, warnings, records);
        Assert.Single(warnings);
        Assert.Contains("Null/Count", warnings[0]);
        Assert.Equal("2026-12-18T00:00:00Z", data.Tables["Entities"]!.Rows[0]["_Name"]);
        Assert.Equal(3, data.Tables["Entities"]!.Rows[0]["Count"]);
        Assert.Equal(DBNull.Value, data.Tables["Entities"]!.Rows[1]["_Name"]);
        Assert.Equal(DBNull.Value, data.Tables["Entities"]!.Rows[1]["Count"]);
    }

    [Fact]
    public void RejectsUnsupportedSchemaStorageAndKeepsExplicitValues()
    {
        var warnings = new List<string>();
        var records = IssueSchema().Concat(new[] { new XDataSchemaRecord("INFO", new XDataValue[] { new(2, "storage"), new(90, 2) }) }).ToArray();
        using var data = XDataTables.Create(new[] { Device("A", "VCAM", new(1000, "DeviceType"), new(1000, "stored")) }, warnings, records);
        Assert.Contains(warnings, text => text.Contains("INFO"));
        Assert.False(data.Tables["Entities"]!.Columns.Contains("SYSTEMTYPE"));
        Assert.Equal("stored", data.Tables["Entities"]!.Rows[0]["DeviceType"]);
    }

    // Encode the issue's actual JSON as the palette's NOD Xrecords. Both text and JSON span fragments.
    private static XDataSchemaRecord[] IssueSchema()
    {
        var schema = JObject.Parse(File.ReadAllText(Path.Combine(ExamplesDirectory(), "data", "issue7-schema.json")));
        var result = new List<XDataSchemaRecord> { new("INFO", new XDataValue[] { new(2, "storage"), new(90, 1) }) };
        foreach (var section in new[] { "parameters", "templates" })
        {
            foreach (var item in schema[section]!.Cast<JObject>())
            {
                var values = new List<XDataValue>();
                foreach (var field in item.Properties())
                {
                    values.Add(new(1, field.Name));
                    if (field.Value.Type == JTokenType.Integer) values.Add(new(90, (int)field.Value));
                    else if (field.Value.Type == JTokenType.Float) values.Add(new(40, (double)field.Value));
                    else if (field.Value.Type == JTokenType.Boolean) values.Add(new(290, (short)((bool)field.Value ? 1 : 0)));
                    else
                    {
                        var text = field.Value.Type == JTokenType.String ? (string)field.Value! : field.Value.ToString(Newtonsoft.Json.Formatting.None);
                        var code = field.Value.Type == JTokenType.String ? 300 : 302;
                        for (var i = 0; i < text.Length; i += 17) values.Add(new(code, text.Substring(i, Math.Min(17, text.Length - i))));
                        if (text.Length == 0) values.Add(new(code, ""));
                    }
                }
                result.Add(new(section.ToUpperInvariant() + "/" + (string?)item["id"], values.ToArray()));
            }
        }
        return result.ToArray();
    }

    private static XDataEntity Device(string handle, string template, params XDataValue[] values) =>
        new(handle, "LINE", "0", new XDataValue[] { new(1001, "BobrovXDATA"), new(1070, (short)2), new(1000, "TEMPLATE"), new(1000, template) }.Concat(values).ToArray());
}
