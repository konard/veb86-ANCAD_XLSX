using System;
using System.Collections;
using System.Collections.Generic;
using AncadXlsx.AutoCAD;
using Autodesk.AutoCAD.DatabaseServices;
using Xunit;

namespace AncadXlsx.Tests
{
    public class DrawingSchemaTests
    {
        [Fact]
        public void ReadsOnlySchemaSectionsAndDetachesValuesBeforeBuffersAreDisposed()
        {
            var parameter = new Xrecord(new(1, "id"), new(300, "SYSTEMTYPE"), new(1, "type"), new(300, "String"));
            var template = new Xrecord(new(1, "id"), new(300, "VCAM"), new(1, "parameters"), new(302, "[{\"id\":\"SYSTEMTYPE\",\"default\":\"Device\"}]"));
            var root = new DBDictionary
            {
                ["PARAMETERS"] = new DBDictionary { ["SYSTEMTYPE"] = parameter },
                ["TEMPLATES"] = new DBDictionary { ["VCAM"] = template },
                ["Unrelated"] = new Xrecord(new TypedValue(1, "ignore")),
            };
            var nod = new DBDictionary { ["VELEC"] = root };
            var warnings = new List<string>();
            var records = DrawingSchema.Read(new Database(nod), new Transaction(), warnings);
            Assert.Empty(warnings);
            Assert.Equal(2, records.Length);
            Assert.True(parameter.Buffer.Disposed);
            Assert.True(template.Buffer.Disposed);
            var entity = new XDataEntity("A", "LINE", "0", new XDataValue[]
                { new(1001, "BobrovXDATA"), new(1070, (short)2), new(1000, "TEMPLATE"), new(1000, "VCAM") });
            using var data = XDataTables.Create(new[] { entity }, warnings, records);
            Assert.Empty(warnings);
            Assert.Equal("Device", data.Tables["Entities"]!.Rows[0]["SYSTEMTYPE"]);
        }

        [Fact]
        public void AllowsAbsentSchemaAndWarnsForObjectsOfTheWrongKind()
        {
            var warnings = new List<string>();
            Assert.Empty(DrawingSchema.Read(new Database(new DBDictionary()), new Transaction(), warnings));
            Assert.Empty(warnings);
            var nod = new DBDictionary { ["VELEC"] = new DBDictionary
            {
                ["PARAMETERS"] = new Xrecord(),
                ["TEMPLATES"] = new DBDictionary { ["Broken"] = new DBDictionary() },
            } };
            Assert.Empty(DrawingSchema.Read(new Database(nod), new Transaction(), warnings));
            Assert.Equal(2, warnings.Count);
            Assert.Contains(warnings, text => text.Contains("PARAMETERS"));
            Assert.Contains(warnings, text => text.Contains("TEMPLATES/Broken"));
        }
    }
}

// Only the read-only NOD API used by DrawingSchema. Production builds use the Autodesk SDK.
namespace Autodesk.AutoCAD.DatabaseServices
{
    internal enum OpenMode { ForRead }
    internal readonly record struct ObjectId(object Value);
    internal readonly record struct DBDictionaryEntry(string Key, ObjectId Value);
    internal readonly record struct TypedValue(int TypeCode, object? Value);
    internal sealed class Database(DBDictionary nod)
    {
        public ObjectId NamedObjectsDictionaryId => new(nod);
    }
    internal sealed class Transaction
    {
        public object GetObject(ObjectId id, OpenMode mode) { Assert.Equal(OpenMode.ForRead, mode); return id.Value; }
    }
    internal sealed class DBDictionary : IEnumerable<DBDictionaryEntry>
    {
        private readonly Dictionary<string, object> entries = new(StringComparer.OrdinalIgnoreCase);
        public object this[string key] { set => entries[key] = value; }
        public bool Contains(string key) => entries.ContainsKey(key);
        public ObjectId GetAt(string key) => new(entries[key]);
        public IEnumerator<DBDictionaryEntry> GetEnumerator()
        {
            foreach (var pair in entries) yield return new(pair.Key, new(pair.Value));
        }
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
    internal sealed class Xrecord(params TypedValue[] values)
    {
        public ResultBuffer Buffer { get; } = new(values);
        public ResultBuffer Data => Buffer;
    }
    internal sealed class ResultBuffer(TypedValue[] values) : IEnumerable<TypedValue>, IDisposable
    {
        public bool Disposed { get; private set; }
        public IEnumerator<TypedValue> GetEnumerator()
        {
            Assert.False(Disposed);
            return ((IEnumerable<TypedValue>)values).GetEnumerator();
        }
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        public void Dispose() => Disposed = true;
    }
}
