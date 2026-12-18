using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using AncadXlsx.Core;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace AncadXlsx.AutoCAD;

[Serializable]
internal sealed record XDataSchemaRecord(string Path, XDataValue[] Values);

// The palette's NOD/VELEC records, detached from Autodesk and decoded in the workbook AppDomain.
internal sealed class XDataSchema
{
    private readonly Dictionary<string, JObject> parameters = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, JObject> templates = new(StringComparer.OrdinalIgnoreCase);

    public static XDataSchema Read(IEnumerable<XDataSchemaRecord> records, ICollection<string> warnings)
    {
        var result = new XDataSchema();
        foreach (var record in records)
        {
            try
            {
                var fields = Decode(record.Values);
                if (record.Path.Equals("INFO", StringComparison.OrdinalIgnoreCase))
                {
                    if (fields["$storage"] is JValue storage && Convert.ToInt32(storage.Value, CultureInfo.InvariantCulture) != 1)
                    {
                        Warn(warnings, record.Path, "неподдерживаемая версия хранения схемы.");
                        return new XDataSchema();
                    }
                    continue;
                }

                var slash = record.Path.IndexOf('/');
                if (slash < 0) continue;
                var section = record.Path.Substring(0, slash);
                var id = record.Path.Substring(slash + 1);
                var target = section.Equals("PARAMETERS", StringComparison.OrdinalIgnoreCase) ? result.parameters :
                    section.Equals("TEMPLATES", StringComparison.OrdinalIgnoreCase) ? result.templates : null;
                if (target is null) continue;
                if (id.Length == 0 || !string.Equals(Text(fields["id"]), id, StringComparison.OrdinalIgnoreCase))
                    throw new FormatException("Id не совпадает с ключом словаря.");
                if (target.ContainsKey(id)) throw new FormatException("повторный Id.");
                target.Add(id, fields);
            }
            catch (Exception ex) when (ex is JsonException or FormatException or InvalidCastException or OverflowException)
            {
                Warn(warnings, record.Path, ex.Message);
            }
        }
        AncadXlsxTrace.Source.TraceEvent(TraceEventType.Verbose, 0,
            $"XDATA schema: {result.parameters.Count} parameters, {result.templates.Count} templates.");
        return result;
    }

    public void Apply(DataRow row, XDataEntity entity, ISet<string> storedIds, ICollection<string> warnings)
    {
        if (!row.Table.Columns.Contains("TEMPLATE") || row["TEMPLATE"] is not string templateId || templateId.Length == 0) return;
        if (!templates.TryGetValue(templateId, out var template))
        {
            Warn(warnings, entity.Handle, $"шаблон '{templateId}' не найден в NOD/VELEC.");
            return;
        }
        if (template["parameters"] is not JArray references)
        {
            Warn(warnings, templateId, "ожидается список parameters.");
            return;
        }
        foreach (var reference in references)
        {
            var id = Text(reference) ?? Text((reference as JObject)?["id"]);
            if (string.IsNullOrWhiteSpace(id) || id!.StartsWith("_", StringComparison.Ordinal) ||
                id.Equals("TEMPLATE", StringComparison.OrdinalIgnoreCase) || id.Equals("DEVICE_ID", StringComparison.OrdinalIgnoreCase) ||
                id.Equals("FMT", StringComparison.OrdinalIgnoreCase)) continue;
            if (!parameters.TryGetValue(id, out var parameter))
            {
                Warn(warnings, templateId, $"параметр '{id}' не найден.");
                continue;
            }
            var type = Text(parameter["type"]);
            if (type is not ("String" or "Enum" or "CalculatedString" or "Integer" or "Double" or "Boolean")) continue;
            if (!row.Table.Columns.Contains(id)) row.Table.Columns.Add(id, typeof(object));
            // Presence, rather than truthiness or DBNull, protects explicit empty/zero/false values and lists.
            if (!storedIds.Add(id)) continue;
            var value = (reference as JObject)?["default"] ?? parameter["default"];
            if (value is null || value.Type == JTokenType.Null) continue;
            try
            {
                row[id] = Default(value, type);
                AncadXlsxTrace.Source.TraceEvent(TraceEventType.Verbose, 0, $"[{entity.Handle}] XDATA default: {templateId}/{id}");
            }
            catch (Exception ex) when (ex is FormatException or InvalidCastException or OverflowException)
            {
                Warn(warnings, templateId + "/" + id, ex.Message);
            }
        }
    }

    private static string? Text(JToken? token) => token?.Type == JTokenType.String ? (string?)token : null;

    private static object Default(JToken token, string type) => (type, token.Type) switch
    {
        ("Integer", JTokenType.Integer) => checked((int)(long)token),
        ("Double", JTokenType.Integer or JTokenType.Float) when !double.IsInfinity((double)token) && !double.IsNaN((double)token) => (double)token,
        ("Boolean", JTokenType.Boolean) => (bool)token,
        ("String" or "Enum" or "CalculatedString", JTokenType.String) => (string)token!,
        _ => throw new FormatException("тип значения по умолчанию не соответствует типу параметра."),
    };

    private static JObject Decode(XDataValue[] values)
    {
        var result = new JObject();
        for (var i = 0; i < values.Length;)
        {
            var code = values[i].Code;
            string name;
            if (code is 1 or 2 && values[i].Value is string text)
            {
                name = (code == 2 ? "$" : "") + text;
                i++;
            }
            else if (code == 303)
            {
                name = (string?)Parse(Join(values, ref i, 303)) ?? throw new FormatException("повреждено имя поля.");
            }
            else throw new FormatException("ожидается имя поля Xrecord.");
            if (i == values.Length) throw new FormatException("нет значения поля '" + name + "'.");
            JToken value;
            switch (values[i].Code)
            {
                case 300: value = new JValue(Join(values, ref i, 300)); break;
                case 302: value = Parse(Join(values, ref i, 302)); break;
                case 90: value = new JValue(Convert.ToInt32(values[i++].Value, CultureInfo.InvariantCulture)); break;
                case 40: value = new JValue(Convert.ToDouble(values[i++].Value, CultureInfo.InvariantCulture)); break;
                case 290: value = new JValue(Convert.ToBoolean(values[i++].Value, CultureInfo.InvariantCulture)); break;
                default: throw new FormatException("неподдерживаемый код значения Xrecord.");
            }
            if (result.ContainsKey(name)) throw new FormatException("повторное поле '" + name + "'.");
            result.Add(name, value);
        }
        return result;
    }

    private static JToken Parse(string json)
    {
        using var reader = new JsonTextReader(new System.IO.StringReader(json)) { DateParseHandling = DateParseHandling.None, MaxDepth = 64 };
        var token = JToken.ReadFrom(reader);
        if (reader.Read()) throw new FormatException("лишние данные JSON.");
        return token;
    }

    private static string Join(XDataValue[] values, ref int index, int code)
    {
        var text = new StringBuilder();
        while (index < values.Length && values[index].Code == code)
        {
            if (values[index++].Value is not string part) throw new FormatException("ожидается фрагмент строки.");
            text.Append(part);
        }
        return text.ToString();
    }

    private static void Warn(ICollection<string> warnings, string path, string message)
    {
        var warning = $"[{path}] XDATA schema: {message}";
        warnings.Add(warning);
        AncadXlsxTrace.Source.TraceEvent(TraceEventType.Warning, 0, warning);
    }
}
