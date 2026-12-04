using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using AncadXlsx.Core.Internal;
using ClosedXML.Excel;

namespace AncadXlsx.Core;

/// <summary>
/// Renders <c>.xlsx</c> templates: clones sheets by <c>&lt;tag&gt;SET</c> sheets, expands
/// <c>&lt;zquery&gt;</c> row blocks, substitutes <c>{{...}}</c> placeholders, applies
/// <c>&lt;workbook&gt;SET</c> settings and recalculates formulas in memory (no Microsoft Excel required).
/// </summary>
/// <remarks>Template syntax is described in <c>docs/template-syntax.md</c>. Instances are stateless and thread-safe.</remarks>
public sealed class XlsxTemplateEngine : IXlsxTemplateEngine
{
    /// <inheritdoc />
    public ExportReport Render(TemplateExportRequest request)
    {
        if (request is null)
        {
            throw new ArgumentNullException(nameof(request));
        }

        if (string.IsNullOrWhiteSpace(request.TemplatePath))
        {
            throw new ArgumentException("TemplatePath is required.", nameof(request));
        }

        if (string.IsNullOrWhiteSpace(request.OutputPath))
        {
            throw new ArgumentException("OutputPath is required.", nameof(request));
        }

        if (request.Data is null)
        {
            throw new ArgumentException("Data is required.", nameof(request));
        }

        if (!File.Exists(request.TemplatePath))
        {
            throw new FileNotFoundException("Template file not found.", request.TemplatePath);
        }

        // Read the template into memory, allowing it to be open in Excel and to be the same file as the output.
        using var templateStream = new MemoryStream();
        using (var file = new FileStream(request.TemplatePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        {
            file.CopyTo(templateStream);
        }

        templateStream.Position = 0;
        using var workbook = new XLWorkbook(templateStream);
        var result = RenderCore(workbook, request.Data, request.Variables, request.RecalculateFormulas, request.Culture);

        var outputPath = Path.GetFullPath(AppendSuffix(request.OutputPath, result.Suffix));
        var directory = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(directory))
        {
            Directory.CreateDirectory(directory);
        }

        using (var output = new FileStream(outputPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
        {
            Save(workbook, output, result);
        }

        return result.ToReport(outputPath);
    }

    /// <summary>Renders a template read from <paramref name="template"/> and writes the result to <paramref name="output"/>.</summary>
    /// <param name="template">Readable stream with the <c>.xlsx</c> template.</param>
    /// <param name="output">Writable stream for the result.</param>
    /// <param name="data">Named data tables.</param>
    /// <param name="variables">Global scalar variables.</param>
    /// <param name="recalculateFormulas">Recalculate formulas before saving (may be overridden by <c>&lt;workbook&gt;SET</c>).</param>
    /// <param name="culture">Culture for text interpolation (default: current culture).</param>
    /// <returns>Report with an empty <see cref="ExportReport.OutputFilePath"/>; the <c>suffix</c> is returned in <see cref="ExportReport.FileNameSuffix"/>.</returns>
    public ExportReport Render(
        Stream template,
        Stream output,
        DataSet data,
        IReadOnlyDictionary<string, object?>? variables = null,
        bool recalculateFormulas = true,
        IFormatProvider? culture = null)
    {
        if (template is null)
        {
            throw new ArgumentNullException(nameof(template));
        }

        if (output is null)
        {
            throw new ArgumentNullException(nameof(output));
        }

        if (data is null)
        {
            throw new ArgumentNullException(nameof(data));
        }

        using var workbook = new XLWorkbook(template);
        var result = RenderCore(workbook, data, variables, recalculateFormulas, culture);
        Save(workbook, output, result);
        return result.ToReport(string.Empty);
    }

    /// <summary>
    /// Renders an already opened workbook in memory (the workbook is modified and not saved).
    /// Formulas are recalculated when <paramref name="recalculateFormulas"/> (or the template's <c>recalculate</c> setting) is true.
    /// </summary>
    public ExportReport RenderWorkbook(
        XLWorkbook workbook,
        DataSet data,
        IReadOnlyDictionary<string, object?>? variables = null,
        bool recalculateFormulas = true,
        IFormatProvider? culture = null)
    {
        if (workbook is null)
        {
            throw new ArgumentNullException(nameof(workbook));
        }

        if (data is null)
        {
            throw new ArgumentNullException(nameof(data));
        }

        return RenderCore(workbook, data, variables, recalculateFormulas, culture).ToReport(string.Empty);
    }

    private sealed class RenderResult
    {
        public RenderResult(RenderState state, string? suffix, bool recalculate)
        {
            State = state;
            Suffix = suffix;
            Recalculate = recalculate;
        }

        public RenderState State { get; }

        public string? Suffix { get; }

        public bool Recalculate { get; }

        public bool EvaluateOnSave { get; set; }

        public ExportReport ToReport(string outputPath) => new()
        {
            OutputFilePath = outputPath,
            GeneratedSheetsCount = State.GeneratedSheets,
            InsertedRowsCount = State.InsertedRows,
            Warnings = State.Warnings.Items.ToArray(),
            FileNameSuffix = Suffix,
            FormulasRecalculated = Recalculate,
        };
    }

    private static RenderResult RenderCore(
        XLWorkbook workbook,
        DataSet data,
        IReadOnlyDictionary<string, object?>? variables,
        bool recalculateFormulas,
        IFormatProvider? culture)
    {
        var state = new RenderState(data, variables, culture);
        var settings = WorkbookSettings.Read(workbook, state.Warnings);
        var recalculate = settings.Recalculate ?? recalculateFormulas;

        // 1. Classify sheets: service sheets (*SET), templates (listed in <tag>SET sheets) and ordinary sheets.
        var setProcessor = new SheetSetProcessor(state);
        var configs = setProcessor.ReadConfigs(workbook);
        var templates = new HashSet<IXLWorksheet>(configs.SelectMany(c => c.Templates));
        var serviceSheets = new HashSet<IXLWorksheet>(configs.Select(c => c.Sheet));
        var workbookSet = SheetNames.Find(workbook, SheetSetProcessor.WorkbookSetName);
        if (workbookSet is not null)
        {
            serviceSheets.Add(workbookSet);
        }

        var regularSheets = workbook.Worksheets
            .Where(ws => !templates.Contains(ws) && !serviceSheets.Contains(ws))
            .ToList();

        // 2. Clone templates of every <tag>SET sheet.
        var clones = configs.SelectMany(config => setProcessor.Clone(workbook, config)).ToList();

        // 3. A template cloned once (single mode, e.g. <all>SET) has exactly one copy, so references to it
        //    from every other sheet of the book are redirected to that copy.
        var singleMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var clone in clones.Where(c => c.Context.Row is null))
        {
            foreach (var pair in clone.SheetMap)
            {
                singleMap[pair.Key] = pair.Value;
            }
        }

        if (singleMap.Count > 0)
        {
            foreach (var sheet in regularSheets.Concat(clones.Select(c => c.Sheet)))
            {
                SheetSetProcessor.RewriteFormulas(sheet, singleMap, literalMap: null);
            }
        }

        // 4. Fill clones (with their context) and ordinary sheets.
        foreach (var clone in clones)
        {
            FillSheet(clone.Sheet, state, clone.Context);
        }

        foreach (var sheet in regularSheets)
        {
            FillSheet(sheet, state, null);
        }

        // 5. <workbook>SET: hide / delete.
        ApplyVisibility(workbook, settings, state.Warnings);

        // 6. Recalculate formulas in memory.
        var result = new RenderResult(state, ResolveSuffix(settings.Suffix, state), recalculate);
        if (recalculate)
        {
            // Template and service sheets are not filled, their formula errors are not reported.
            var unprocessed = new HashSet<IXLWorksheet>(templates.Concat(serviceSheets));
            result.EvaluateOnSave = Recalculate(workbook, state.Warnings, unprocessed);
        }

        return result;
    }

    /// <summary>Resolves <c>{{...}}</c> placeholders of the suffix and replaces characters that are invalid in file names.</summary>
    private static string? ResolveSuffix(string? suffix, RenderState state)
    {
        if (string.IsNullOrEmpty(suffix))
        {
            return null;
        }

        var text = new ScalarResolver(state, null).ReplaceInText(suffix!, SheetSetProcessor.WorkbookSetName + " suffix");
        var invalid = Path.GetInvalidFileNameChars();
        var chars = text.Select(ch => Array.IndexOf(invalid, ch) >= 0 ? '_' : ch).ToArray();
        var result = new string(chars);
        if (!string.Equals(result, text, StringComparison.Ordinal))
        {
            state.Warnings.Add($"<workbook>SET: suffix '{text}' содержит недопустимые символы, использовано '{result}' (invalid file name characters).");
        }

        return result.Length == 0 ? null : result;
    }

    private static void FillSheet(IXLWorksheet sheet, RenderState state, SheetContext? context)
    {
        Internal.Trace.Verbose($"fill '{sheet.Name}'" + (context is null ? string.Empty : $" ({context.Tag} = '{context.Key}')"));
        new ScalarResolver(state, context).Apply(sheet);
        new ZQueryProcessor(state, context).Apply(sheet);
    }

    private static void ApplyVisibility(XLWorkbook workbook, WorkbookSettings settings, WarningCollector warnings)
    {
        foreach (var pattern in settings.Delete)
        {
            foreach (var sheet in Match(workbook, pattern, "delete", warnings))
            {
                if (workbook.Worksheets.Count == 1)
                {
                    warnings.Add($"<workbook>SET: нельзя удалить последний лист '{sheet.Name}' (cannot delete the last sheet).");
                    continue;
                }

                sheet.Delete();
            }
        }

        foreach (var pattern in settings.Hide)
        {
            foreach (var sheet in Match(workbook, pattern, "hide", warnings))
            {
                sheet.Visibility = XLWorksheetVisibility.VeryHidden;
            }
        }

        var visible = workbook.Worksheets.Where(ws => ws.Visibility == XLWorksheetVisibility.Visible).ToList();
        if (visible.Count == 0)
        {
            var first = workbook.Worksheets.First();
            first.Visibility = XLWorksheetVisibility.Visible;
            warnings.Add($"<workbook>SET: все листы скрыты, лист '{first.Name}' оставлен видимым (at least one sheet must be visible).");
            visible.Add(first);
        }

        // Excel refuses to open a workbook whose active/selected sheet is hidden.
        foreach (var sheet in workbook.Worksheets)
        {
            if (sheet.Visibility != XLWorksheetVisibility.Visible)
            {
                sheet.TabSelected = false;
                sheet.TabActive = false;
            }
        }

        if (!visible.Any(ws => ws.TabActive))
        {
            visible[0].SetTabActive();
        }

        foreach (var sheet in visible)
        {
            sheet.TabSelected = sheet.TabActive;
        }
    }

    private static List<IXLWorksheet> Match(XLWorkbook workbook, string pattern, string action, WarningCollector warnings)
    {
        var exact = SheetNames.Find(workbook, pattern);
        var result = exact is not null
            ? new List<IXLWorksheet> { exact }
            : pattern.IndexOfAny(new[] { '*', '?' }) >= 0
                ? workbook.Worksheets.Where(ws => SheetNames.WildcardMatch(ws.Name, pattern)).ToList()
                : new List<IXLWorksheet>();
        if (result.Count == 0)
        {
            warnings.Add($"<workbook>SET: {action} — лист '{pattern}' не найден (sheet not found).");
        }

        return result;
    }

    /// <summary>Recalculates all formulas and reports cells with errors. Returns whether values can be cached on save.</summary>
    private static bool Recalculate(XLWorkbook workbook, WarningCollector warnings, HashSet<IXLWorksheet> skipWarnings)
    {
        try
        {
            workbook.RecalculateAllFormulas();
        }
        catch (Exception ex)
        {
            warnings.Add($"Ошибка пересчета формул: {ex.Message} (formula recalculation failed; Excel will recalculate on open).");
            workbook.FullCalculationOnLoad = true;
            return false;
        }

        foreach (var sheet in workbook.Worksheets.Where(ws => !skipWarnings.Contains(ws)))
        {
            foreach (var cell in sheet.CellsUsed(XLCellsUsedOptions.Contents))
            {
                if (!cell.HasFormula)
                {
                    continue;
                }

                XLCellValue value;
                try
                {
                    value = cell.Value;
                }
                catch (Exception ex)
                {
                    warnings.Add($"{sheet.Name}!{cell.Address.ToStringRelative()}: ошибка в формуле Excel '={cell.FormulaA1}': {ex.Message} (formula error).");
                    continue;
                }

                if (value.IsError)
                {
                    warnings.Add($"{sheet.Name}!{cell.Address.ToStringRelative()}: ошибка в формуле Excel '={cell.FormulaA1}' → {CellValues.ErrorToText(value.GetError())} (formula error).");
                }
            }
        }

        return true;
    }

    private static void Save(XLWorkbook workbook, Stream output, RenderResult result)
    {
        if (!result.Recalculate)
        {
            // Values are not cached: let Excel calculate everything when the file is opened.
            workbook.FullCalculationOnLoad = true;
        }

        var options = new SaveOptions { EvaluateFormulasBeforeSaving = result.EvaluateOnSave };
        if (output.CanRead && output.CanSeek && output.CanWrite)
        {
            workbook.SaveAs(output, options);
            return;
        }

        // ClosedXML (Open XML SDK) needs a readable and seekable stream; buffer for write-only streams.
        using var buffer = new MemoryStream();
        workbook.SaveAs(buffer, options);
        buffer.Position = 0;
        buffer.CopyTo(output);
        output.Flush();
    }

    /// <summary>Appends <paramref name="suffix"/> to the file name (before the extension) unless it already ends with it.</summary>
    internal static string AppendSuffix(string path, string? suffix)
    {
        if (string.IsNullOrEmpty(suffix))
        {
            return path;
        }

        var directory = Path.GetDirectoryName(path);
        var name = Path.GetFileNameWithoutExtension(path);
        var extension = Path.GetExtension(path);
        if (extension.Length == 0)
        {
            extension = ".xlsx";
        }

        if (name.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
        {
            return Path.Combine(directory ?? string.Empty, name + extension);
        }

        return Path.Combine(directory ?? string.Empty, name + suffix + extension);
    }
}
