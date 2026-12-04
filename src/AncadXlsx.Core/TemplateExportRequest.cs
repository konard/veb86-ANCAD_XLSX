using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.CodeAnalysis;

namespace AncadXlsx.Core;

/// <summary>
/// Request for rendering an Excel template (<c>.xlsx</c>) with data.
/// </summary>
/// <remarks>
/// The type can be created with an object initializer (C# 11+) or with the
/// <see cref="TemplateExportRequest(string, string, DataSet, IReadOnlyDictionary{string, object?}?, bool)"/>
/// constructor, which is usable from projects compiled with older C# versions (for example C# 7.3
/// projects targeting .NET Framework 4.8 for AutoCAD 2020–2024).
/// </remarks>
public sealed class TemplateExportRequest
{
    /// <summary>Creates an empty request. All <c>required</c> members must be set by an object initializer.</summary>
    public TemplateExportRequest()
    {
    }

    /// <summary>Creates a fully initialized request.</summary>
    /// <param name="templatePath">Path to the <c>.xlsx</c> template.</param>
    /// <param name="outputPath">Path of the resulting <c>.xlsx</c> file.</param>
    /// <param name="data">Named data tables.</param>
    /// <param name="variables">Global scalar variables (may be <see langword="null"/>).</param>
    /// <param name="recalculateFormulas">Whether formulas are recalculated before saving.</param>
    [SetsRequiredMembers]
    public TemplateExportRequest(
        string templatePath,
        string outputPath,
        DataSet data,
        IReadOnlyDictionary<string, object?>? variables = null,
        bool recalculateFormulas = true)
    {
        TemplatePath = templatePath ?? throw new ArgumentNullException(nameof(templatePath));
        OutputPath = outputPath ?? throw new ArgumentNullException(nameof(outputPath));
        Data = data ?? throw new ArgumentNullException(nameof(data));
        Variables = variables;
        RecalculateFormulas = recalculateFormulas;
    }

    /// <summary>Путь к файлу шаблона .xlsx (для потоков см. перегрузки <see cref="XlsxTemplateEngine"/>).</summary>
    public required string TemplatePath { get; init; }

    /// <summary>Путь для сохранения результирующего файла .xlsx.</summary>
    /// <remarks>If the template's <c>&lt;workbook&gt;SET</c> sheet defines a <c>suffix</c>, it is appended to the file name
    /// (before the extension). The real path is returned in <see cref="ExportReport.OutputFilePath"/>.</remarks>
    public required string OutputPath { get; init; }

    /// <summary>Набор именованных таблиц данных ("Devices", "Cables", "Spec", View из SQLite и т.д.).</summary>
    public required DataSet Data { get; init; }

    /// <summary>Глобальные скалярные переменные проекта (имя проекта, шифр, дата, автор).</summary>
    /// <remarks>Names are matched case-insensitively.</remarks>
    public IReadOnlyDictionary<string, object?>? Variables { get; init; }

    /// <summary>Выполнять ли пересчет всех формул Excel перед сохранением (по умолчанию true).</summary>
    /// <remarks>Can be overridden by the <c>recalculate</c> key of the <c>&lt;workbook&gt;SET</c> sheet.</remarks>
    public bool RecalculateFormulas { get; init; } = true;

    /// <summary>
    /// Culture used to convert values to text when a placeholder is embedded into a longer text
    /// (for example <c>"Щит {{Name}}, {{Power}} кВт"</c>). Defaults to <see cref="System.Globalization.CultureInfo.CurrentCulture"/>.
    /// Values that fill a whole cell are always written with their native type.
    /// </summary>
    public IFormatProvider? Culture { get; init; }
}
