using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;

namespace AncadXlsx.Core.Internal;

/// <summary>Shared state of one rendering run.</summary>
internal sealed class RenderState
{
    public RenderState(DataSet data, IReadOnlyDictionary<string, object?>? variables, IFormatProvider? culture)
    {
        Data = data;
        Culture = culture ?? CultureInfo.CurrentCulture;
        Variables = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        if (variables is not null)
        {
            foreach (var pair in variables)
            {
                if (!Variables.ContainsKey(pair.Key))
                {
                    Variables.Add(pair.Key, pair.Value);
                }
            }
        }
    }

    public DataSet Data { get; }

    public Dictionary<string, object?> Variables { get; }

    public IFormatProvider Culture { get; }

    public WarningCollector Warnings { get; } = new();

    public int GeneratedSheets { get; set; }

    public int InsertedRows { get; set; }

    /// <summary>Finds a table of <see cref="Data"/> by name (case-insensitive).</summary>
    public DataTable? FindTable(string name)
    {
        var trimmed = name.Trim();
        if (Data.Tables.Contains(trimmed))
        {
            return Data.Tables[trimmed];
        }

        foreach (DataTable table in Data.Tables)
        {
            if (string.Equals(table.TableName, trimmed, StringComparison.OrdinalIgnoreCase))
            {
                return table;
            }
        }

        return null;
    }
}

/// <summary>Context of a worksheet cloned from a template by a <c>&lt;tag&gt;SET</c> sheet.</summary>
internal sealed class SheetContext
{
    public SheetContext(string tag, string key, DataRow? row, string? sourceTable)
    {
        Tag = tag;
        Key = key;
        Row = row;
        SourceTable = sourceTable;
    }

    /// <summary>Tag including angle brackets, for example <c>&lt;panel&gt;</c>.</summary>
    public string Tag { get; }

    /// <summary>Tag name without angle brackets, for example <c>panel</c>.</summary>
    public string TagName => Tag.Trim('<', '>');

    /// <summary>Value that replaces the tag (the key of the current object or the alias).</summary>
    public string Key { get; }

    /// <summary>Current data row (iteration mode) or <see langword="null"/> (single clone mode).</summary>
    public DataRow? Row { get; }

    /// <summary>Name of the source table (iteration mode).</summary>
    public string? SourceTable { get; }
}
