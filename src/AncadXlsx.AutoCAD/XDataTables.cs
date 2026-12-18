using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;

namespace AncadXlsx.AutoCAD;

// Detached from the DWG transaction and serializable across the .NET Framework AppDomain.
[Serializable]
internal sealed record XDataEntity(string Handle, string EntityType, string Layer, XDataValue[] Values);

[Serializable]
internal readonly record struct XDataValue(int Code, object? Value);

internal static class XDataTables
{
    private static readonly string[] Applications = { "BobrovXDATA", "BobrovXDATA_V1", "SMARTLINE", "ESMT_LEP_v1.0" };
    private static readonly Regex RepeatField = new(@"^(?<id>.+?)_(?<index>[1-9][0-9]{0,3})_(?<field>[A-Za-z][A-Za-z0-9_]*)$", RegexOptions.CultureInvariant);

    public static bool IsPaletteApplication(string? name) =>
        Array.Exists(Applications, app => string.Equals(app, name, StringComparison.OrdinalIgnoreCase));

    public static DataSet Create(IEnumerable<XDataEntity> entities, ICollection<string> warnings, XDataSchemaRecord[]? schemaRecords = null)
    {
        var schema = XDataSchema.Read(schemaRecords ?? Array.Empty<XDataSchemaRecord>(), warnings);
        var data = new DataSet { Locale = CultureInfo.InvariantCulture };
        var objects = AddTable(data, "Entities", indexed: false);
        foreach (var entity in entities)
        {
            var values = entity.Values;
            var section = FindSection(values);
            if (section is null)
            {
                continue;
            }

            var (start, end) = section.Value;
            var row = NewRow(objects, entity);
            var version = values[start] switch
            {
                { Code: 1070, Value: short number } => number,
                { Code: 1070, Value: int number } => number,
                _ => 1,
            };
            switch (version)
            {
                case 2:
                    var storedIds = ReadV2(data, row, entity, start + 1, end, warnings);
                    schema.Apply(row, entity, storedIds, warnings);
                    break;
                case > 2:
                    Warn(warnings, entity, $"неподдерживаемая версия ({version}).");
                    break;
                default:
                    ReadLegacy(data, row, entity, start, end, warnings);
                    break;
            }

            objects.Rows.Add(row);
        }

        return data;
    }

    private static (int Start, int End)? FindSection(XDataValue[] values)
    {
        // The palette keeps a backup when it migrates an object. Read one source per object.
        foreach (var application in Applications)
        {
            for (var i = 0; i + 1 < values.Length; i++)
            {
                if (values[i].Code != 1001 || values[i + 1].Code == 1001 ||
                    !string.Equals(values[i].Value as string, application, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var end = i + 1;
                while (end < values.Length && values[end].Code != 1001)
                {
                    end++;
                }

                return (i + 1, end);
            }
        }

        return null;
    }

    private static ISet<string> ReadV2(DataSet data, DataRow row, XDataEntity entity, int start, int end, ICollection<string> warnings)
    {
        var values = entity.Values;
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var items = new Dictionary<string, DataRow>(StringComparer.OrdinalIgnoreCase);
        for (var i = start; i < end;)
        {
            if (values[i].Code != 1000 || values[i].Value is not string id || string.IsNullOrWhiteSpace(id))
            {
                Warn(warnings, entity, "значение без Id.");
                i++;
                continue;
            }

            if (++i == end || IsBrace(values[i], "}"))
            {
                Warn(warnings, entity, $"нет значения для '{id}'.");
                continue;
            }

            var value = values[i++];
            var first = i;
            var isTable = IsBrace(value, "{");
            if (isTable)
            {
                i = AfterList(values, first, end);
                if (i < 0)
                {
                    Warn(warnings, entity, $"незакрытый список '{id}'.");
                    break;
                }
            }

            if (!seen.Add(id))
            {
                Warn(warnings, entity, $"Id '{id}' повторяется.");
            }
            else if (isTable)
            {
                ReadTable(data, entity, id, first, i - 1, warnings);
            }
            else
            {
                var scalar = Scalar(value);
                if (SetField(row, id, scalar, entity, warnings))
                {
                    AddRepeatField(data, items, entity, id, scalar);
                }
            }
        }
        return seen;
    }

    private static void ReadTable(DataSet data, XDataEntity entity, string id, int start, int end, ICollection<string> warnings)
    {
        var table = GetChildTable(data, "Table_" + id);
        var index = 0;
        var values = entity.Values;
        for (var i = start; i < end;)
        {
            if (!IsBrace(values[i++], "{"))
            {
                Warn(warnings, entity, $"значение вне строки '{id}'.");
                continue;
            }

            var afterRow = AfterList(values, i, end);
            var row = NewRow(table, entity, ++index);
            for (var column = i; column < afterRow - 1;)
            {
                var token = values[column++];
                if (token.Code != 1000 || token.Value is not string field || string.IsNullOrWhiteSpace(field) || column == afterRow - 1)
                {
                    Warn(warnings, entity, $"ожидается пара Id/значение в '{id}', строка {index}.");
                    continue;
                }

                var value = values[column++];
                if (IsBrace(value, "{"))
                {
                    column = AfterList(values, column, afterRow - 1);
                    Warn(warnings, entity, $"вложенный список в '{id}', строка {index}, поле '{field}'.");
                }
                else
                {
                    SetField(row, field, Scalar(value), entity, warnings);
                }
            }

            table.Rows.Add(row);
            i = afterRow;
        }
    }

    private static void ReadLegacy(DataSet data, DataRow row, XDataEntity entity, int start, int end, ICollection<string> warnings)
    {
        var values = entity.Values;
        var groups = new Stack<DataRow>();
        var label = string.Empty;
        var index = 0;
        for (var i = start; i < end; i++)
        {
            var value = values[i];
            if (IsBrace(value, "{"))
            {
                if (label.Equals("Material", StringComparison.OrdinalIgnoreCase) || label.Equals("Материал", StringComparison.OrdinalIgnoreCase))
                {
                    var table = GetChildTable(data, "Table_Materials");
                    var material = NewRow(table, entity, ++index);
                    table.Rows.Add(material);
                    groups.Push(material);
                }
                else
                {
                    groups.Push(groups.Count == 0 ? row : groups.Peek());
                }
            }
            else if (IsBrace(value, "}"))
            {
                if (groups.Count == 0)
                {
                    Warn(warnings, entity, "закрывающая скобка без открывающей.");
                }
                else
                {
                    groups.Pop();
                }
            }
            else if (value.Code == 1000 && value.Value is string text)
            {
                var separator = text.IndexOf('=');
                if (separator > 0)
                {
                    SetField(groups.Count == 0 ? row : groups.Peek(), text.Substring(0, separator).Trim(), text.Substring(separator + 1), entity, warnings);
                }
                else
                {
                    label = text.Trim();
                    continue;
                }
            }

            label = string.Empty;
        }

        if (groups.Count != 0)
        {
            Warn(warnings, entity, "незакрытый список.");
        }
    }

    private static void AddRepeatField(DataSet data, Dictionary<string, DataRow> items, XDataEntity entity, string id, object? value)
    {
        var match = RepeatField.Match(id);
        if (!match.Success)
        {
            return;
        }

        var collection = match.Groups["id"].Value;
        var number = match.Groups["index"].Value;
        var key = collection + "_" + number;
        if (!items.TryGetValue(key, out var item))
        {
            var table = GetChildTable(data, "Repeat_" + collection);
            item = NewRow(table, entity, int.Parse(number, CultureInfo.InvariantCulture));
            table.Rows.Add(item);
            items.Add(key, item);
        }

        item[GetField(item.Table, match.Groups["field"].Value)] = value ?? DBNull.Value;
    }

    private static bool IsBrace(XDataValue value, string brace) => value.Code == 1002 && value.Value as string == brace;

    private static int AfterList(XDataValue[] values, int start, int end)
    {
        var depth = 1;
        for (var i = start; i < end; i++)
        {
            if (IsBrace(values[i], "{"))
            {
                depth++;
            }
            else if (IsBrace(values[i], "}") && --depth == 0)
            {
                return i + 1;
            }
        }

        return -1;
    }

    private static object? Scalar(XDataValue value) => value switch
    {
        { Code: 1070, Value: 0 or (short)0 } => false,
        { Code: 1070, Value: 1 or (short)1 } => true,
        { Value: byte[] bytes } => BitConverter.ToString(bytes).Replace("-", ""),
        _ => value.Value,
    };

    private static DataTable GetChildTable(DataSet data, string name) =>
        data.Tables[name] ?? AddTable(data, name, indexed: true);

    private static DataTable AddTable(DataSet data, string name, bool indexed)
    {
        var table = data.Tables.Add(name);
        table.Columns.Add("_Handle", typeof(string));
        table.Columns.Add("_EntityType", typeof(string));
        table.Columns.Add("_Layer", typeof(string));
        if (indexed)
        {
            table.Columns.Add("_Index", typeof(int));
        }

        return table;
    }

    private static DataRow NewRow(DataTable table, XDataEntity entity, int? index = null)
    {
        var row = table.NewRow();
        row["_Handle"] = entity.Handle;
        row["_EntityType"] = entity.EntityType;
        row["_Layer"] = entity.Layer;
        if (index.HasValue)
        {
            row["_Index"] = index.Value;
        }

        return row;
    }

    private static DataColumn GetField(DataTable table, string id) =>
        table.Columns[id] ?? table.Columns.Add(id, typeof(object));

    private static bool SetField(DataRow row, string id, object? value, XDataEntity entity, ICollection<string> warnings)
    {
        if (id.Length == 0 || !row.IsNull(GetField(row.Table, id)))
        {
            Warn(warnings, entity, $"пустой, повторный или служебный Id '{id}'.");
            return false;
        }

        row[id] = value ?? DBNull.Value;
        return true;
    }

    private static void Warn(ICollection<string> warnings, XDataEntity entity, string message) =>
        warnings.Add($"[{entity.Handle}] XDATA: {message}");
}
