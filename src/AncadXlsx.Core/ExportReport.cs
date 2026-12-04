using System;
using System.Collections.Generic;

namespace AncadXlsx.Core;

/// <summary>Result of <see cref="IXlsxTemplateEngine.Render(TemplateExportRequest)"/>.</summary>
public sealed class ExportReport
{
    /// <summary>Full path of the saved file (includes the <c>suffix</c> from <c>&lt;workbook&gt;SET</c>, if any).
    /// Empty when the workbook was rendered into a stream.</summary>
    public required string OutputFilePath { get; init; }

    /// <summary>Number of worksheets created by cloning template sheets (<c>&lt;tag&gt;SET</c>).</summary>
    public int GeneratedSheetsCount { get; init; }

    /// <summary>Number of data rows written by all <c>&lt;zquery&gt;</c> blocks.</summary>
    public int InsertedRowsCount { get; init; }

    /// <summary>Non-fatal problems found while rendering (unknown table, unknown column, formula errors, ...).</summary>
    public IReadOnlyList<string> Warnings { get; init; } = Array.Empty<string>();

    /// <summary>File name suffix read from the <c>&lt;workbook&gt;SET</c> sheet (<see langword="null"/> if not set).</summary>
    public string? FileNameSuffix { get; init; }

    /// <summary>Whether formulas were recalculated (request flag after the <c>recalculate</c> override).</summary>
    public bool FormulasRecalculated { get; init; }
}
