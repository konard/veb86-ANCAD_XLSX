using Autodesk.AutoCAD.Runtime;

[assembly: ExtensionApplication(typeof(AncadXlsx.AutoCAD.Plugin))]

namespace AncadXlsx.AutoCAD;

public sealed class Plugin : IExtensionApplication
{
    public void Initialize() => BundleAssemblyResolver.Register();

    public void Terminate() => BundleAssemblyResolver.Unregister();
}
