using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Unicode;

namespace AncadXlsx.Example;

/// <summary>
/// Minimal JSON format for report data:
/// <c>{ "variables": { "Name": value, ... }, "tables": { "Table": [ { "Column": value, ... }, ... ] } }</c>.
/// Column types are inferred from the JSON values (number → double/int, string, bool; ISO dates in
/// <c>variables</c> become <see cref="DateTime"/>); <c>null</c> becomes <see cref="DBNull"/>.
/// </summary>
internal static class JsonData
{
    public static (DataSet Data, Dictionary<string, object?> Variables) Load(string path)
    {
        using var document = JsonDocument.Parse(File.ReadAllText(path));
        var root = document.RootElement;
        var data = new DataSet(Path.GetFileNameWithoutExtension(path));
        var variables = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

        if (root.TryGetProperty("variables", out var vars))
        {
            foreach (var property in vars.EnumerateObject())
            {
                variables[property.Name] = ToValue(property.Value, parseDates: true);
            }
        }

        if (root.TryGetProperty("tables", out var tables))
        {
            foreach (var tableProperty in tables.EnumerateObject())
            {
                data.Tables.Add(ToTable(tableProperty.Name, tableProperty.Value));
            }
        }

        return (data, variables);
    }

    private static DataTable ToTable(string name, JsonElement rows)
    {
        var table = new DataTable(name);
        var items = rows.EnumerateArray().ToList();
        var columns = new List<string>();
        foreach (var item in items)
        {
            foreach (var property in item.EnumerateObject())
            {
                if (!columns.Contains(property.Name, StringComparer.OrdinalIgnoreCase))
                {
                    columns.Add(property.Name);
                }
            }
        }

        foreach (var column in columns)
        {
            var values = items
                .Select(i => i.TryGetProperty(column, out var v) ? v : default)
                .Where(v => v.ValueKind is not JsonValueKind.Undefined and not JsonValueKind.Null)
                .ToList();
            table.Columns.Add(column, InferType(values));
        }

        foreach (var item in items)
        {
            var row = table.NewRow();
            foreach (DataColumn column in table.Columns)
            {
                row[column] = item.TryGetProperty(column.ColumnName, out var v)
                    ? Convert(v, column.DataType)
                    : DBNull.Value;
            }

            table.Rows.Add(row);
        }

        return table;
    }

    private static Type InferType(List<JsonElement> values)
    {
        if (values.Count == 0)
        {
            return typeof(string);
        }

        if (values.All(v => v.ValueKind == JsonValueKind.Number))
        {
            return values.All(v => v.TryGetInt32(out _)) ? typeof(int) : typeof(double);
        }

        if (values.All(v => v.ValueKind is JsonValueKind.True or JsonValueKind.False))
        {
            return typeof(bool);
        }

        return typeof(string);
    }

    private static object Convert(JsonElement value, Type type)
    {
        if (value.ValueKind is JsonValueKind.Null or JsonValueKind.Undefined)
        {
            return DBNull.Value;
        }

        if (type == typeof(int))
        {
            return value.GetInt32();
        }

        if (type == typeof(double))
        {
            return value.GetDouble();
        }

        if (type == typeof(bool))
        {
            return value.GetBoolean();
        }

        return value.ValueKind == JsonValueKind.String ? value.GetString()! : value.GetRawText();
    }

    private static object? ToValue(JsonElement value, bool parseDates) => value.ValueKind switch
    {
        JsonValueKind.Null or JsonValueKind.Undefined => null,
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Number => value.TryGetInt32(out var i) ? i : value.GetDouble(),
        JsonValueKind.String when parseDates
            && DateTime.TryParseExact(value.GetString(), new[] { "yyyy-MM-dd", "yyyy-MM-ddTHH:mm:ss" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date) => date,
        JsonValueKind.String => value.GetString(),
        _ => value.GetRawText(),
    };

    /// <summary>Writes <paramref name="data"/> and <paramref name="variables"/> in the format read by <see cref="Load"/>.</summary>
    public static void Save(string path, DataSet data, IReadOnlyDictionary<string, object?> variables)
    {
        var options = new JsonWriterOptions { Indented = true, Encoder = JavaScriptEncoder.Create(UnicodeRanges.All) };
        using var stream = File.Create(path);
        using var writer = new Utf8JsonWriter(stream, options);
        writer.WriteStartObject();
        writer.WriteStartObject("variables");
        foreach (var pair in variables)
        {
            writer.WritePropertyName(pair.Key);
            WriteValue(writer, pair.Value);
        }

        writer.WriteEndObject();
        writer.WriteStartObject("tables");
        foreach (DataTable table in data.Tables)
        {
            writer.WriteStartArray(table.TableName);
            foreach (DataRow row in table.Rows)
            {
                writer.WriteStartObject();
                foreach (DataColumn column in table.Columns)
                {
                    writer.WritePropertyName(column.ColumnName);
                    WriteValue(writer, row[column]);
                }

                writer.WriteEndObject();
            }

            writer.WriteEndArray();
        }

        writer.WriteEndObject();
        writer.WriteEndObject();
    }

    private static void WriteValue(Utf8JsonWriter writer, object? value)
    {
        switch (value)
        {
            case null:
            case DBNull:
                writer.WriteNullValue();
                break;
            case bool b:
                writer.WriteBooleanValue(b);
                break;
            case int i:
                writer.WriteNumberValue(i);
                break;
            case double d:
                writer.WriteNumberValue(d);
                break;
            case DateTime date:
                writer.WriteStringValue(date.TimeOfDay == TimeSpan.Zero
                    ? date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                    : date.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture));
                break;
            default:
                writer.WriteStringValue(System.Convert.ToString(value, CultureInfo.InvariantCulture));
                break;
        }
    }
}
