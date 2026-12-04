using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;

namespace AncadXlsx.AutoCAD;

internal static class BundleAssemblyResolver
{
    private static readonly string BundleDirectory =
        Path.GetDirectoryName(typeof(BundleAssemblyResolver).Assembly.Location)!;

    // ClosedXML and SixLabors.Fonts reference different versions of these runtime libraries.
    // AutoCAD controls the application configuration, so resolve missing versions for this bundle.
    private static readonly HashSet<string> RedirectableLibraries = new(StringComparer.OrdinalIgnoreCase)
    {
        "System.Buffers",
        "System.Memory",
        "System.Numerics.Vectors",
        "System.Runtime.CompilerServices.Unsafe",
    };

    internal static void Register() => AppDomain.CurrentDomain.AssemblyResolve += Resolve;

    internal static void Unregister() => AppDomain.CurrentDomain.AssemblyResolve -= Resolve;

    private static Assembly? Resolve(object? sender, ResolveEventArgs args)
    {
        var requester = args.RequestingAssembly;
        if (requester is null || requester.IsDynamic || string.IsNullOrEmpty(requester.Location) ||
            !StringComparer.OrdinalIgnoreCase.Equals(Path.GetDirectoryName(requester.Location), BundleDirectory))
        {
            return null;
        }

        var requested = new AssemblyName(args.Name);
        if (requested.Name is not string name || requested.Version is null || !RedirectableLibraries.Contains(name))
        {
            return null;
        }

        var path = Path.Combine(BundleDirectory, name + ".dll");
        if (!File.Exists(path))
        {
            return null;
        }

        var available = AssemblyName.GetAssemblyName(path);
        var requestedToken = requested.GetPublicKeyToken();
        if (!StringComparer.OrdinalIgnoreCase.Equals(available.Name, name) ||
            available.Version < requested.Version ||
            requestedToken is null || requestedToken.Length == 0 ||
            !(available.GetPublicKeyToken() ?? Array.Empty<byte>()).SequenceEqual(requestedToken))
        {
            return null;
        }

        return Assembly.LoadFrom(path);
    }
}
