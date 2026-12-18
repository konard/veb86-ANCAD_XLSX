using System;
using System.Collections.Generic;
using System.Globalization;
using Autodesk.AutoCAD.DatabaseServices;

namespace AncadXlsx.AutoCAD;

internal static class DrawingXData
{
    // Null selection means all drawable entities in model space and every paper-space layout.
    public static XDataEntity[] Read(Database database, ObjectId[]? selection, out XDataSchemaRecord[] schema, ICollection<string> warnings)
    {
        using var transaction = database.TransactionManager.StartOpenCloseTransaction();
        schema = DrawingSchema.Read(database, transaction, warnings);
        var result = new List<XDataEntity>();
        foreach (var id in selection ?? LayoutEntities(database, transaction))
        {
            if (id.IsErased || id.IsEffectivelyErased || transaction.GetObject(id, OpenMode.ForRead) is not Entity entity)
            {
                continue;
            }

            using var xdata = entity.XData;
            if (xdata is null)
            {
                continue;
            }

            var values = new List<XDataValue>();
            var readApplication = false;
            foreach (var value in xdata)
            {
                if (value.TypeCode == 1001)
                {
                    readApplication = XDataTables.IsPaletteApplication(value.Value as string);
                }

                if (readApplication)
                {
                    values.Add(new XDataValue(value.TypeCode, Detach(value.Value)));
                }
                else if (value.TypeCode == 1001 && values.Count != 0 && values[values.Count - 1].Code != 1001)
                {
                    // Retain a section boundary without copying the unrelated application's data.
                    values.Add(new XDataValue(1001, null));
                }
            }

            if (values.Count != 0)
            {
                result.Add(new XDataEntity(entity.Handle.ToString(), id.ObjectClass.DxfName, entity.Layer, values.ToArray()));
            }
        }

        return result.ToArray();
    }

    private static IEnumerable<ObjectId> LayoutEntities(Database database, Transaction transaction)
    {
        var layouts = (DBDictionary)transaction.GetObject(database.LayoutDictionaryId, OpenMode.ForRead);
        foreach (DBDictionaryEntry entry in layouts)
        {
            var layout = (Layout)transaction.GetObject(entry.Value, OpenMode.ForRead);
            var space = (BlockTableRecord)transaction.GetObject(layout.BlockTableRecordId, OpenMode.ForRead);
            foreach (ObjectId id in space)
            {
                yield return id;
            }
        }
    }

    private static object? Detach(object? value) => value switch
    {
        null or string or short or int or double or byte[] => value,
        _ => Convert.ToString(value, CultureInfo.InvariantCulture),
    };
}
