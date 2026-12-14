using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using AncadXlsx.Core;
using ClosedXML.Excel;

namespace AncadXlsx.Tests;

/// <summary>Temporary directory removed after a test.</summary>
internal sealed class TempDir : IDisposable
{
    public TempDir()
    {
        Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "ancadxlsx-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(Path);
    }

    public string Path { get; }

    public string File(string name) => System.IO.Path.Combine(Path, name);

    public void Dispose()
    {
        try
        {
            Directory.Delete(Path, recursive: true);
        }
        catch (IOException)
        {
        }
        catch (UnauthorizedAccessException)
        {
        }
    }
}

internal static class TestHelpers
{
    /// <summary>Creates a template workbook with <paramref name="build"/> and saves it to <paramref name="path"/>.</summary>
    public static string ExamplesDirectory()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            if (File.Exists(Path.Combine(dir.FullName, "AncadXlsx.sln")))
            {
                return Path.Combine(dir.FullName, "examples");
            }
        }

        throw new DirectoryNotFoundException("Repository root (AncadXlsx.sln) not found.");
    }

    public static string SaveTemplate(string path, Action<XLWorkbook> build)
    {
        using var workbook = new XLWorkbook();
        build(workbook);
        workbook.SaveAs(path);
        return path;
    }

    /// <summary>Renders <paramref name="template"/> into <c>out.xlsx</c> of <paramref name="dir"/>.</summary>
    public static ExportReport Render(
        TempDir dir,
        string template,
        DataSet data,
        IReadOnlyDictionary<string, object?>? variables = null,
        bool recalculate = true,
        string outputName = "out.xlsx")
    {
        var engine = new XlsxTemplateEngine();
        return engine.Render(new TemplateExportRequest
        {
            TemplatePath = template,
            OutputPath = dir.File(outputName),
            Data = data,
            Variables = variables,
            RecalculateFormulas = recalculate,
        });
    }

    public static DataTable Table(string name, params (string Name, Type Type)[] columns)
    {
        var table = new DataTable(name);
        foreach (var (columnName, type) in columns)
        {
            table.Columns.Add(columnName, type);
        }

        return table;
    }

    public static DataSet DataSet(params DataTable[] tables)
    {
        var dataSet = new DataSet();
        foreach (var table in tables)
        {
            dataSet.Tables.Add(table);
        }

        return dataSet;
    }

    /// <summary>The specification table used by several tests.</summary>
    public static DataTable SpecTable()
    {
        var table = Table("Spec", ("Panel", typeof(string)), ("Name", typeof(string)), ("Qty", typeof(int)), ("Price", typeof(decimal)));
        table.Rows.Add("ЩО-1", "Кабель ВВГнг 3x2.5", 120, 45.5m);
        table.Rows.Add("ЩО-1", "Автомат C16", 4, 380m);
        table.Rows.Add("ЩО-2", "Розетка", 10, 150m);
        table.Rows.Add("ЩО-1", "Бокс ЩРН-12", 1, 1200m);
        return table;
    }

    /// <summary>Opens a saved workbook in a way that keeps cached values (no recalculation).</summary>
    public static XLWorkbook Open(string path) => new(path);
}
