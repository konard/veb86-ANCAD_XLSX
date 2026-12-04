using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using AncadXlsx.Core.Internal;
using ClosedXML.Excel;

namespace AncadXlsx.Core;

/// <summary>
/// Reads worksheets and Excel tables of an <c>.xlsx</c> file into a <see cref="DataSet"/>:
/// the first row is the header, empty cells become <see cref="DBNull.Value"/>, formula cells give their values.
/// </summary>
/// <remarks>Warnings (formula errors, failed conversions, missing sheets/tables) are available through <see cref="GetWarnings(DataSet)"/>.</remarks>
public sealed class XlsxDataReader : IXlsxDataReader
{
    /// <summary>Key of <see cref="DataSet.ExtendedProperties"/> that holds the warnings (<see cref="IReadOnlyList{T}"/> of <see cref="string"/>).</summary>
    public const string WarningsPropertyName = "AncadXlsx.Warnings";

    /// <summary>Returns the warnings recorded while a <see cref="DataSet"/> was read (empty list if none).</summary>
    public static IReadOnlyList<string> GetWarnings(DataSet dataSet)
    {
        if (dataSet is null)
        {
            throw new ArgumentNullException(nameof(dataSet));
        }

        return dataSet.ExtendedProperties[WarningsPropertyName] as IReadOnlyList<string> ?? Array.Empty<string>();
    }

    /// <inheritdoc />
    public DataSet ReadToDataSet(string filePath, XlsxReadOptions? options = null)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new ArgumentException("File path is required.", nameof(filePath));
        }

        if (!File.Exists(filePath))
        {
            throw new FileNotFoundException("Workbook file not found.", filePath);
        }

        using var memory = new MemoryStream();
        using (var file = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        {
            file.CopyTo(memory);
        }

        memory.Position = 0;
        var dataSet = ReadToDataSet(memory, options);
        dataSet.DataSetName = Path.GetFileNameWithoutExtension(filePath);
        return dataSet;
    }

    /// <summary>Reads an <c>.xlsx</c> workbook from a stream.</summary>
    public DataSet ReadToDataSet(Stream stream, XlsxReadOptions? options = null)
    {
        if (stream is null)
        {
            throw new ArgumentNullException(nameof(stream));
        }

        using var workbook = new XLWorkbook(stream);
        return ReadToDataSet(workbook, options);
    }

    /// <summary>Reads an opened workbook.</summary>
    public DataSet ReadToDataSet(IXLWorkbook workbook, XlsxReadOptions? options = null)
    {
        if (workbook is null)
        {
            throw new ArgumentNullException(nameof(workbook));
        }

        options ??= new XlsxReadOptions();
        var warnings = new WarningCollector();
        if (options.RecalculateFormulas)
        {
            try
            {
                workbook.RecalculateAllFormulas();
            }
            catch (Exception ex)
            {
                warnings.Add($"Ошибка пересчета формул: {ex.Message} (formula recalculation failed, cached values are used).");
            }
        }

        var dataSet = new DataSet { Locale = CultureInfo.InvariantCulture };
        var readAll = options.Sheets is null && options.Tables is null;

        IEnumerable<IXLWorksheet> sheets;
        if (readAll)
        {
            sheets = workbook.Worksheets.Where(ws => options.IncludeHiddenSheets || ws.Visibility == XLWorksheetVisibility.Visible);
        }
        else
        {
            var list = new List<IXLWorksheet>();
            foreach (var name in options.Sheets ?? Array.Empty<string>())
            {
                var sheet = SheetNames.Find(workbook, name);
                if (sheet is null)
                {
                    warnings.Add($"Лист '{name}' не найден (worksheet not found).");
                }
                else
                {
                    list.Add(sheet);
                }
            }

            sheets = list;
        }

        foreach (var sheet in sheets)
        {
            var table = ReadSheet(sheet, options, warnings);
            AddTable(dataSet, table, warnings);
        }

        foreach (var name in options.Tables ?? Array.Empty<string>())
        {
            var xlTable = workbook.Worksheets
                .SelectMany(ws => ws.Tables)
                .FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));
            if (xlTable is null)
            {
                warnings.Add($"Таблица Excel '{name}' не найдена (Excel table not found).");
                continue;
            }

            AddTable(dataSet, ReadExcelTable(xlTable, options, warnings), warnings);
        }

        dataSet.ExtendedProperties[WarningsPropertyName] = warnings.Items.ToArray();
        return dataSet;
    }

    private static void AddTable(DataSet dataSet, DataTable table, WarningCollector warnings)
    {
        var baseName = table.TableName;
        var name = baseName;
        for (var i = 2; dataSet.Tables.Contains(name); i++)
        {
            name = baseName + "_" + i.ToString(CultureInfo.InvariantCulture);
        }

        if (name != baseName)
        {
            warnings.Add($"Имя таблицы '{baseName}' уже используется, таблица названа '{name}' (duplicate table name).");
            table.TableName = name;
        }

        dataSet.Tables.Add(table);
    }

    private static DataTable ReadSheet(IXLWorksheet sheet, XlsxReadOptions options, WarningCollector warnings)
    {
        var firstRow = options.HeaderRowNumber ?? sheet.FirstRowUsed(XLCellsUsedOptions.Contents)?.RowNumber() ?? 0;
        var firstColumn = options.FirstColumnNumber ?? sheet.FirstColumnUsed(XLCellsUsedOptions.Contents)?.ColumnNumber() ?? 0;
        var lastRow = sheet.LastRowUsed(XLCellsUsedOptions.Contents)?.RowNumber() ?? 0;
        var lastColumn = sheet.LastColumnUsed(XLCellsUsedOptions.Contents)?.ColumnNumber() ?? 0;
        if (firstRow == 0 || firstColumn == 0 || lastRow < firstRow || lastColumn < firstColumn)
        {
            return new DataTable(sheet.Name) { Locale = CultureInfo.InvariantCulture };
        }

        var headers = new List<IXLCell>();
        for (var c = firstColumn; c <= lastColumn; c++)
        {
            headers.Add(sheet.Cell(firstRow, c));
        }

        var rows = new List<IXLCell[]>();
        for (var r = firstRow + 1; r <= lastRow; r++)
        {
            var cells = new IXLCell[headers.Count];
            for (var c = 0; c < cells.Length; c++)
            {
                cells[c] = sheet.Cell(r, firstColumn + c);
            }

            rows.Add(cells);
        }

        return Build(sheet.Name, headers.Select(h => ReadText(h)).ToList(), rows, options, warnings);
    }

    private static DataTable ReadExcelTable(IXLTable xlTable, XlsxReadOptions options, WarningCollector warnings)
    {
        var headers = xlTable.Fields.OrderBy(f => f.Index).Select(f => f.Name).ToList();
        var rows = new List<IXLCell[]>();
        var dataRange = xlTable.DataRange;
        if (dataRange is not null)
        {
            foreach (var row in dataRange.Rows())
            {
                var cells = new IXLCell[headers.Count];
                for (var c = 0; c < cells.Length; c++)
                {
                    cells[c] = row.Cell(c + 1);
                }

                rows.Add(cells);
            }
        }

        return Build(xlTable.Name, headers, rows, options, warnings);
    }

    private static DataTable Build(string name, IList<string> headerTexts, List<IXLCell[]> rows, XlsxReadOptions options, WarningCollector warnings)
    {
        var table = new DataTable(name) { Locale = CultureInfo.InvariantCulture };
        var names = UniqueNames(headerTexts);

        // Read values first to infer column types.
        var values = new List<object[]>(rows.Count);
        foreach (var cells in rows)
        {
            var rowValues = new object[cells.Length];
            var empty = true;
            for (var c = 0; c < cells.Length; c++)
            {
                rowValues[c] = ReadValue(cells[c], name, warnings);
                empty &= rowValues[c] is DBNull;
            }

            if (!(empty && options.SkipEmptyRows))
            {
                values.Add(rowValues);
            }
        }

        var culture = options.Culture ?? CultureInfo.InvariantCulture;
        var explicitTypes = options.ColumnTypes is null
            ? null
            : new Dictionary<string, Type>(options.ColumnTypes.ToDictionary(p => p.Key, p => p.Value), StringComparer.OrdinalIgnoreCase);
        var types = new Type[names.Count];
        for (var c = 0; c < names.Count; c++)
        {
            Type? type = null;
            if (explicitTypes is not null && explicitTypes.TryGetValue(names[c], out var t))
            {
                type = Nullable.GetUnderlyingType(t) ?? t;
            }

            types[c] = type ?? (options.InferColumnTypes ? Infer(values, c) : typeof(string));
            table.Columns.Add(names[c], types[c]);
        }

        foreach (var rowValues in values)
        {
            var row = table.NewRow();
            for (var c = 0; c < names.Count; c++)
            {
                row[c] = Convert(rowValues[c], types[c], culture, out var failed);
                if (failed)
                {
                    warnings.Add($"{name}: значение '{rowValues[c]}' столбца '{names[c]}' не преобразовано в {types[c].Name} (conversion failed, DBNull used).");
                }
            }

            table.Rows.Add(row);
        }

        return table;
    }

    private static List<string> UniqueNames(IList<string> headerTexts)
    {
        var result = new List<string>(headerTexts.Count);
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < headerTexts.Count; i++)
        {
            var baseName = headerTexts[i].Trim();
            if (baseName.Length == 0)
            {
                baseName = "Column" + (i + 1).ToString(CultureInfo.InvariantCulture);
            }

            var name = baseName;
            for (var n = 2; !used.Add(name); n++)
            {
                name = baseName + "_" + n.ToString(CultureInfo.InvariantCulture);
            }

            result.Add(name);
        }

        return result;
    }

    private static string ReadText(IXLCell cell)
    {
        var value = ReadValue(cell, string.Empty, null);
        return value is DBNull ? string.Empty : CellValues.ToText(value, CultureInfo.InvariantCulture);
    }

    private static object ReadValue(IXLCell cell, string tableName, WarningCollector? warnings)
    {
        XLCellValue value;
        try
        {
            value = cell.Value;
        }
        catch (Exception ex)
        {
            warnings?.Add($"{cell.Worksheet.Name}!{cell.Address.ToStringRelative()}: формула '={cell.FormulaA1}' не вычислена: {ex.Message} (cached value used).");
            value = cell.CachedValue;
        }

        if (value.IsError)
        {
            warnings?.Add($"{cell.Worksheet.Name}!{cell.Address.ToStringRelative()}: ошибка в формуле Excel {CellValues.ErrorToText(value.GetError())}" +
                          (cell.HasFormula ? $" '={cell.FormulaA1}'" : string.Empty) + $" (table '{tableName}').");
        }

        return CellValues.FromCellValue(value);
    }

    private static Type Infer(List<object[]> rows, int column)
    {
        Type? type = null;
        foreach (var row in rows)
        {
            var value = row[column];
            if (value is DBNull)
            {
                continue;
            }

            var current = value.GetType();
            if (type is null)
            {
                type = current;
            }
            else if (type != current)
            {
                return typeof(string);
            }
        }

        return type ?? typeof(string);
    }

    private static object Convert(object value, Type type, IFormatProvider culture, out bool failed)
    {
        failed = false;
        if (value is DBNull || value.GetType() == type)
        {
            return value;
        }

        if (type == typeof(string))
        {
            return CellValues.ToText(value, culture);
        }

        try
        {
            if (value is string text)
            {
                text = text.Trim();
                if (type == typeof(DateTime))
                {
                    return DateTime.Parse(text, culture, DateTimeStyles.None);
                }

                if (type == typeof(TimeSpan))
                {
                    return TimeSpan.Parse(text, culture);
                }

                if (type == typeof(bool))
                {
                    return TagParser.ParseBool(text) ?? throw new FormatException();
                }

                if (type == typeof(Guid))
                {
                    return Guid.Parse(text);
                }
            }

            if (value is double d && type == typeof(DateTime))
            {
                return DateTime.FromOADate(d);
            }

            if (value is double span && type == typeof(TimeSpan))
            {
                return TimeSpan.FromDays(span);
            }

            if (type.IsEnum)
            {
                return value is string s ? Enum.Parse(type, s, true) : Enum.ToObject(type, System.Convert.ToInt64(value, culture));
            }

            return System.Convert.ChangeType(value, type, culture);
        }
        catch (Exception ex) when (ex is FormatException or InvalidCastException or OverflowException or ArgumentException)
        {
            failed = true;
            return DBNull.Value;
        }
    }
}
