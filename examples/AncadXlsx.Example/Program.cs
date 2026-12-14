using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using AncadXlsx.Core;

namespace AncadXlsx.Example;

/// <summary>
/// Reference example: fills <c>examples/templates/panel-report.xlsx</c> with panel/device/cable data
/// (as the ZCAD <c>uzvmodeltoxlsx</c> command does) and reads the result back.
/// </summary>
internal static class Program
{
    private const string Usage = """
        Usage: AncadXlsx.Example [options]

          --template <path>     template workbook (default: examples/templates/panel-report.xlsx)
          --data <path>         data file: .json (variables + tables) or .xml (DataSet with schema);
                                default: examples/data/panel-report.json
          --output <path>       output workbook (default: examples/output/panel-report.xlsx);
                                the suffix from <workbook>SET is appended to the file name
          --dump <path>         print every sheet of a workbook (values, formulas, cached results) and exit
          --strict              exit with code 1 if the export report contains warnings
          --create-template     regenerate the panel report template and exit
          --create-xdata-template
                                regenerate the AutoCAD XDATA template and exit
          --create-data         regenerate examples/data/panel-report.json and .xml and exit
          --help                show this help
        """;

    public static int Main(string[] args)
    {
        string? template = null, data = null, output = null, dump = null;
        bool strict = false, createTemplate = false, createXDataTemplate = false, createData = false;
        for (var i = 0; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--template": template = Next(args, ref i); break;
                case "--data": data = Next(args, ref i); break;
                case "--output": output = Next(args, ref i); break;
                case "--dump": dump = Next(args, ref i); break;
                case "--strict": strict = true; break;
                case "--create-template": createTemplate = true; break;
                case "--create-xdata-template": createXDataTemplate = true; break;
                case "--create-data": createData = true; break;
                case "--help" or "-h":
                    Console.WriteLine(Usage);
                    return 0;
                default:
                    Console.Error.WriteLine($"Unknown argument '{args[i]}'.");
                    Console.Error.WriteLine(Usage);
                    return 2;
            }
        }

        if (dump is not null)
        {
            Dump(dump);
            return 0;
        }

        var examples = FindExamplesDirectory();
        if (createXDataTemplate)
        {
            template ??= Path.Combine(examples, "templates", "xdata-report.xlsx");
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(template))!);
            TemplateBuilder.SaveXData(template);
            Console.WriteLine($"Template: {Path.GetFullPath(template)}");
            return 0;
        }

        template ??= Path.Combine(examples, "templates", "panel-report.xlsx");
        data ??= Path.Combine(examples, "data", "panel-report.json");
        output ??= Path.Combine(examples, "output", "panel-report.xlsx");

        if (createTemplate || createData)
        {
            if (createTemplate)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(template))!);
                TemplateBuilder.Save(template);
                Console.WriteLine($"Template: {Path.GetFullPath(template)}");
            }

            if (createData)
            {
                var dataDir = Path.Combine(examples, "data");
                Directory.CreateDirectory(dataDir);
                var sample = SampleData.Create();
                JsonData.Save(Path.Combine(dataDir, "panel-report.json"), sample, SampleData.Variables());
                sample.WriteXml(Path.Combine(dataDir, "panel-report.xml"), XmlWriteMode.WriteSchema);
                Console.WriteLine($"Data: {dataDir}");
            }

            return 0;
        }

        var (dataSet, variables) = LoadData(data);
        var engine = new XlsxTemplateEngine();
        var report = engine.Render(new TemplateExportRequest
        {
            TemplatePath = template,
            OutputPath = output,
            Data = dataSet,
            Variables = variables,
        });

        Console.WriteLine($"Output:            {report.OutputFilePath}");
        Console.WriteLine($"Generated sheets:  {report.GeneratedSheetsCount}");
        Console.WriteLine($"Inserted rows:     {report.InsertedRowsCount}");
        Console.WriteLine($"Formulas computed: {report.FormulasRecalculated}");
        Console.WriteLine($"Warnings:          {report.Warnings.Count}");
        foreach (var warning in report.Warnings)
        {
            Console.WriteLine("  - " + warning);
        }

        // Read the generated device list back into a DataSet (formula values are returned as numbers).
        var reader = new XlsxDataReader();
        var readBack = reader.ReadToDataSet(report.OutputFilePath, new XlsxReadOptions
        {
            Sheets = new[] { "Устройства" },
            HeaderRowNumber = 3,
            FirstColumnNumber = 2,
        });
        var panels = readBack.Tables["Устройства"]!;
        Console.WriteLine();
        Console.WriteLine($"Read back '{panels.TableName}': {panels.Rows.Count} rows, columns: {string.Join(", ", panels.Columns.Cast<DataColumn>().Select(c => $"{c.ColumnName} ({c.DataType.Name})"))}");
        foreach (DataRow row in panels.Rows)
        {
            Console.WriteLine("  " + string.Join(" | ", row.ItemArray.Select(v => v is DBNull ? "<null>" : Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture))));
        }

        var readWarnings = XlsxDataReader.GetWarnings(readBack);
        return strict && (report.Warnings.Count > 0 || readWarnings.Count > 0) ? 1 : 0;
    }

    private static (DataSet Data, IReadOnlyDictionary<string, object?> Variables) LoadData(string path)
    {
        if (string.Equals(Path.GetExtension(path), ".xml", StringComparison.OrdinalIgnoreCase))
        {
            var data = new DataSet();
            data.ReadXml(path, XmlReadMode.ReadSchema);
            return (data, SampleData.Variables());
        }

        return JsonData.Load(path);
    }

    private static void Dump(string path)
    {
        using var workbook = new ClosedXML.Excel.XLWorkbook(path);
        foreach (var sheet in workbook.Worksheets)
        {
            Console.WriteLine($"=== {sheet.Name} ({sheet.Visibility})");
            foreach (var cell in sheet.CellsUsed(ClosedXML.Excel.XLCellsUsedOptions.Contents))
            {
                var text = cell.HasFormula
                    ? $"={cell.FormulaA1} -> {cell.CachedValue}"
                    : $"{cell.Value} ({cell.DataType})";
                Console.WriteLine($"  {cell.Address.ToStringRelative(),-6} {text}");
            }
        }
    }

    private static string Next(string[] args, ref int i)
    {
        if (i + 1 >= args.Length)
        {
            throw new ArgumentException($"Option '{args[i]}' requires a value.");
        }

        return args[++i];
    }

    /// <summary>Finds the <c>examples</c> directory from the current directory or the program location.</summary>
    private static string FindExamplesDirectory()
    {
        foreach (var start in new[] { Directory.GetCurrentDirectory(), AppContext.BaseDirectory })
        {
            for (var dir = new DirectoryInfo(start); dir is not null; dir = dir.Parent)
            {
                var candidate = Path.Combine(dir.FullName, "examples", "templates");
                if (Directory.Exists(candidate) || File.Exists(Path.Combine(dir.FullName, "AncadXlsx.sln")))
                {
                    return Path.Combine(dir.FullName, "examples");
                }
            }
        }

        return Path.Combine(Directory.GetCurrentDirectory(), "examples");
    }
}
