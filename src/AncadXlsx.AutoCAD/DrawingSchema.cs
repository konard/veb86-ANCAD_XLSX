using System.Collections.Generic;
using Autodesk.AutoCAD.DatabaseServices;

namespace AncadXlsx.AutoCAD;

internal static class DrawingSchema
{
    public static XDataSchemaRecord[] Read(Database database, Transaction transaction, ICollection<string> warnings)
    {
        var records = new List<XDataSchemaRecord>();
        var nod = (DBDictionary)transaction.GetObject(database.NamedObjectsDictionaryId, OpenMode.ForRead);
        var root = Dictionary(nod, "VELEC", transaction, warnings);
        if (root is null) return records.ToArray();
        if (root.Contains("INFO")) ReadRecord(root.GetAt("INFO"), "INFO", transaction, records, warnings);
        foreach (var section in new[] { "PARAMETERS", "TEMPLATES" })
        {
            var dictionary = Dictionary(root, section, transaction, warnings);
            if (dictionary is null) continue;
            foreach (DBDictionaryEntry entry in dictionary)
                ReadRecord(entry.Value, section + "/" + entry.Key, transaction, records, warnings);
        }
        return records.ToArray();
    }

    private static DBDictionary? Dictionary(DBDictionary parent, string key, Transaction transaction, ICollection<string> warnings)
    {
        if (!parent.Contains(key)) return null;
        if (transaction.GetObject(parent.GetAt(key), OpenMode.ForRead) is DBDictionary dictionary) return dictionary;
        warnings.Add($"XDATA schema: '{key}' в NOD/VELEC не является словарём.");
        return null;
    }

    private static void ReadRecord(ObjectId id, string path, Transaction transaction, List<XDataSchemaRecord> records, ICollection<string> warnings)
    {
        if (transaction.GetObject(id, OpenMode.ForRead) is not Xrecord record)
        {
            warnings.Add($"XDATA schema: '{path}' не является Xrecord.");
            return;
        }
        using var buffer = record.Data;
        var values = new List<XDataValue>();
        if (buffer != null)
        {
            foreach (var value in buffer) values.Add(new XDataValue(value.TypeCode, value.Value));
        }
        records.Add(new XDataSchemaRecord(path, values.ToArray()));
    }
}
