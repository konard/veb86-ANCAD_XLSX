using System;
using System.Collections.Generic;

namespace AncadXlsx.Core;

/// <summary>Options of <see cref="IXlsxDataReader.ReadToDataSet(string, XlsxReadOptions?)"/>.</summary>
public sealed class XlsxReadOptions
{
    /// <summary>
    /// Names of worksheets to read (whole used range of each sheet, one <see cref="System.Data.DataTable"/> per sheet).
    /// When both <see cref="Sheets"/> and <see cref="Tables"/> are <see langword="null"/>, every worksheet is read.
    /// </summary>
    public IReadOnlyList<string>? Sheets { get; init; }

    /// <summary>
    /// Names of Excel tables ("умные таблицы", ListObjects) to read. Each table becomes a
    /// <see cref="System.Data.DataTable"/> with the same name.
    /// </summary>
    public IReadOnlyList<string>? Tables { get; init; }

    /// <summary>Whether hidden worksheets are read when all worksheets are requested (default <see langword="false"/>).
    /// Sheets listed explicitly in <see cref="Sheets"/> are always read.</summary>
    public bool IncludeHiddenSheets { get; init; }

    /// <summary>Row number (1-based) of the header row of a worksheet. Default: first used row.</summary>
    public int? HeaderRowNumber { get; init; }

    /// <summary>First column number (1-based) of the data of a worksheet. Default: first used column.</summary>
    public int? FirstColumnNumber { get; init; }

    /// <summary>Recalculate all formulas in memory before reading (default <see langword="false"/>).
    /// When <see langword="false"/>, cached values are used and formulas without a cached value are evaluated on demand.</summary>
    public bool RecalculateFormulas { get; init; }

    /// <summary>Skip rows where every cell is empty (default <see langword="true"/>).</summary>
    public bool SkipEmptyRows { get; init; } = true;

    /// <summary>
    /// Infer column types from cell values (default <see langword="true"/>): numbers → <see cref="double"/>,
    /// booleans → <see cref="bool"/>, dates → <see cref="DateTime"/>, time spans → <see cref="TimeSpan"/>, mixed → <see cref="string"/>.
    /// When <see langword="false"/>, every column is <see cref="string"/> unless listed in <see cref="ColumnTypes"/>.
    /// </summary>
    public bool InferColumnTypes { get; init; } = true;

    /// <summary>
    /// Explicit column types by column name (case-insensitive), for example <c>{ "Power", typeof(decimal) }</c>.
    /// Values that cannot be converted become <see cref="DBNull.Value"/> and a warning is recorded.
    /// </summary>
    public IReadOnlyDictionary<string, Type>? ColumnTypes { get; init; }

    /// <summary>Culture used to convert text to explicit <see cref="ColumnTypes"/> (default invariant culture).</summary>
    public IFormatProvider? Culture { get; init; }
}
