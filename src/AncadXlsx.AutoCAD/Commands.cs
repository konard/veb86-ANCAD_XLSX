using System;
using System.IO;
using Autodesk.AutoCAD.ApplicationServices.Core;
using Autodesk.AutoCAD.Runtime;

[assembly: CommandClass(typeof(AncadXlsx.AutoCAD.Commands))]

namespace AncadXlsx.AutoCAD;

public sealed class Commands
{
    [CommandMethod("ANCADXLSXCHECK")]
    public void CheckInstallation()
    {
        CheckWorkbook();
        Application.DocumentManager.MdiActiveDocument.Editor.WriteMessage("\nANCAD_XLSX: OK\n");
    }

    internal static void CheckWorkbook()
    {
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
            var check = (WorkbookCheck)domain.CreateInstanceFromAndUnwrap(module, typeof(WorkbookCheck).FullName);
            check.Run();
        }
        finally
        {
            AppDomain.Unload(domain);
        }
    }
}
