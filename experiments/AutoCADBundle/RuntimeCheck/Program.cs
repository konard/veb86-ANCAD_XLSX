using System;
using System.IO;
using System.Reflection;

// Run the bundled entry point without the Autodesk SDK installed.
var module = Path.GetFullPath(args[0]);
var assembly = Assembly.LoadFrom(module);
var commands = assembly.GetType("AncadXlsx.AutoCAD.Commands", throwOnError: true)!;
commands.GetMethod("CheckWorkbook", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, null);
Console.WriteLine($"Workbook check passed on .NET {Environment.Version} for {module}.");
