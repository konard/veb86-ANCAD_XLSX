using System;
using System.IO;
using Autodesk.AutoCAD.ApplicationServices.Core;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Runtime;
using Exception = System.Exception;

[assembly: CommandClass(typeof(AncadXlsx.AutoCAD.Commands))]

namespace AncadXlsx.AutoCAD;

public sealed class Commands
{
    private const string WorkbookFilter = "Книга Excel (*.xlsx)|*.xlsx";

    [CommandMethod("ANCADXLSXCHECK")]
    public void CheckInstallation()
    {
        CheckWorkbook();
        Application.DocumentManager.MdiActiveDocument.Editor.WriteMessage("\nANCAD_XLSX: OK\n");
    }

    [CommandMethod("ANCADXLSXEXPORT")]
    public void ExportXData()
    {
        var document = Application.DocumentManager.MdiActiveDocument;
        var editor = document.Editor;
        try
        {
            var scope = new PromptKeywordOptions("\nОбласть выгрузки XDATA [Selected/All] <Selected>: ", "Selected All");
            scope.Keywords.Default = "Selected";
            var choice = editor.GetKeywords(scope);
            if (choice.Status != PromptStatus.OK && choice.Status != PromptStatus.None)
            {
                return;
            }

            ObjectId[]? ids = null;
            if (choice.StringResult != "All")
            {
                var selection = editor.GetSelection(new PromptSelectionOptions { MessageForAdding = "\nВыберите примитивы для выгрузки: " });
                if (selection.Status != PromptStatus.OK)
                {
                    return;
                }

                ids = selection.Value.GetObjectIds();
            }

            var template = editor.GetFileNameForOpen(new PromptOpenFileOptions("\nВыберите шаблон XLSX: ") { Filter = WorkbookFilter });
            if (template.Status != PromptStatus.OK)
            {
                return;
            }

            var templatePath = Path.GetFullPath(template.StringResult);
            if (!IsWorkbook(templatePath))
            {
                editor.WriteMessage("\nANCAD_XLSX: выберите шаблон .xlsx.");
                return;
            }

            var schemaWarnings = new System.Collections.Generic.List<string>();
            var entities = DrawingXData.Read(document.Database, ids, out var schema, schemaWarnings);
            foreach (var warning in schemaWarnings)
            {
                editor.WriteMessage("\nANCAD_XLSX: " + warning);
            }
            if (entities.Length == 0)
            {
                editor.WriteMessage("\nANCAD_XLSX: примитивы с данными XDATA палитры не найдены.");
                return;
            }

            var staging = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "AncadXlsx-" + Guid.NewGuid().ToString("N")));
            try
            {
                var drawingName = Path.GetFileNameWithoutExtension(document.Name);
                var stagingPath = Path.Combine(staging.FullName, drawingName + ".xlsx");
                var export = RunWorkbookTask(worker => worker.Export(entities, templatePath, stagingPath, schema));
                foreach (var warning in export.Warnings)
                {
                    editor.WriteMessage("\nANCAD_XLSX: " + warning);
                }

                if (export.OutputFilePath is null)
                {
                    editor.WriteMessage("\nANCAD_XLSX: примитивы с данными XDATA палитры не найдены.");
                    return;
                }

                var destination = editor.GetFileNameForSave(new PromptSaveFileOptions("\nСохраните отчёт XLSX: ")
                {
                    Filter = WorkbookFilter,
                    InitialDirectory = Path.GetDirectoryName(Path.IsPathRooted(document.Name) ? document.Name : templatePath),
                    InitialFileName = Path.GetFileName(export.OutputFilePath),
                    ForceOverwriteWarningForScriptsAndLisp = true,
                });
                if (destination.Status != PromptStatus.OK)
                {
                    return;
                }

                var outputPath = Path.GetFullPath(destination.StringResult);
                if (!IsWorkbook(outputPath) || string.Equals(outputPath, templatePath, StringComparison.OrdinalIgnoreCase))
                {
                    editor.WriteMessage("\nANCAD_XLSX: укажите отдельный файл отчёта .xlsx.");
                    return;
                }

                PublishWorkbook(export.OutputFilePath, outputPath);
                editor.WriteMessage($"\nANCAD_XLSX: выгружено объектов: {export.EntityCount}. Отчёт: {outputPath}\n");
            }
            finally
            {
                staging.Delete(recursive: true);
            }
        }
        catch (Exception ex)
        {
            editor.WriteMessage("\nANCAD_XLSX: ошибка выгрузки: " + ex.Message + "\n");
        }
    }

    private static bool IsWorkbook(string path) => Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase);

    private static void PublishWorkbook(string stagedWorkbook, string outputPath)
    {
        // Copy to the destination volume first so a failed copy cannot damage an existing report.
        var pending = Path.Combine(Path.GetDirectoryName(outputPath)!, ".AncadXlsx-" + Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            File.Copy(stagedWorkbook, pending);
            if (File.Exists(outputPath))
            {
                File.Replace(pending, outputPath, null);
            }
            else
            {
                File.Move(pending, outputPath);
            }
        }
        finally
        {
            File.Delete(pending);
        }
    }

    internal static void CheckWorkbook() => RunWorkbookTask(worker =>
    {
        worker.Run(new[]
        {
            new XDataEntity("1", "LINE", "0", new XDataValue[]
            {
                new(1001, "BobrovXDATA"), new(1070, (short)2), new(1000, "TEMPLATE"), new(1000, "Check"),
            }),
            new XDataEntity("2", "LINE", "0", new XDataValue[]
            {
                new(1001, "BobrovXDATA"), new(1070, (short)2), new(1000, "Power"), new(1040, 22d),
            }),
        }, new[]
        {
            new XDataSchemaRecord("INFO", new XDataValue[] { new(2, "storage"), new(90, 1) }),
            new XDataSchemaRecord("PARAMETERS/Power", new XDataValue[]
            {
                new(1, "id"), new(300, "Power"), new(1, "type"), new(300, "Double"), new(1, "default"), new(40, 20d),
            }),
            new XDataSchemaRecord("TEMPLATES/Check", new XDataValue[]
            {
                new(1, "id"), new(300, "Check"), new(1, "parameters"), new(302, "[\"Power\"]"),
            }),
        });
        return true;
    });

    private static T RunWorkbookTask<T>(Func<WorkbookCheck, T> action)
    {
#if NETFRAMEWORK
        // AutoCAD controls the default domain's binding policy. Use the bundle's own
        // configuration for the workbook code and its framework package dependencies.
        var module = typeof(WorkbookCheck).Assembly.Location;
        var setup = new AppDomainSetup
        {
            ApplicationBase = Path.GetDirectoryName(module),
            ConfigurationFile = module + ".config",
        };
        var domain = AppDomain.CreateDomain("ANCAD_XLSX", null, setup);
        try
        {
            var worker = (WorkbookCheck)domain.CreateInstanceFromAndUnwrap(module, typeof(WorkbookCheck).FullName);
            return action(worker);
        }
        finally
        {
            AppDomain.Unload(domain);
        }
#else
        return action(new WorkbookCheck());
#endif
    }
}
