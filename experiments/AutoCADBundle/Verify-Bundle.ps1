param(
    [Parameter(Mandatory = $true)]
    [string] $ArchiveDirectory
)

$ErrorActionPreference = 'Stop'
$archives = @(Get-ChildItem -LiteralPath $ArchiveDirectory -Filter 'ANCAD_XLSX-manual-install-v*.zip' -File)
if ($archives.Count -ne 1) {
    throw "Expected one manual-install ZIP, found $($archives.Count)."
}

$archive = $archives[0]
$manifestVersion = (($archive.BaseName -replace '^ANCAD_XLSX-manual-install-v', '') -split '[-+]', 2)[0]
$appData = Join-Path ([System.IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$plugins = Join-Path $appData 'Autodesk\ApplicationPlugins'
Expand-Archive -LiteralPath $archive.FullName -DestinationPath $plugins

$bundle = Join-Path $plugins 'ANCAD_XLSX.bundle'
$null = Get-Item -LiteralPath (Join-Path $plugins 'INSTALL.md')
[xml] $manifest = Get-Content -LiteralPath (Join-Path $bundle 'PackageContents.xml') -Raw
$package = $manifest.ApplicationPackage
$requirements = $package.Components.RuntimeRequirements
$component = $package.Components.ComponentEntry
if ($package.Name -cne 'ANCAD_XLSX' -or $package.AppVersion -cne $manifestVersion -or
    $requirements.OS -cne 'Win64' -or $requirements.Platform -cne 'AutoCAD*' -or
    $requirements.SeriesMin -cne 'R23.1' -or $requirements.SeriesMax -cne 'R24.3' -or
    $component.AppType -cne '.Net' -or $component.LoadOnAutoCADStartup -cne 'True' -or
    $component.ModuleName -cne './Contents/AncadXlsx.AutoCAD.dll') {
    throw 'The manifest does not describe the expected AutoCAD 2020–2024 package.'
}

$module = Join-Path $bundle $component.ModuleName
foreach ($hostAssembly in 'AcCoreMgd.dll', 'AcDbMgd.dll', 'AcMgd.dll') {
    if (Test-Path -LiteralPath (Join-Path (Split-Path $module) $hostAssembly)) {
        throw "The ZIP redistributes $hostAssembly, which AutoCAD supplies."
    }
}

# Verify the same workbook check exposed by ANCADXLSXCHECK, using only the archive's DLLs.
$assembly = [System.Reflection.Assembly]::LoadFrom($module)
if ($assembly.GetName().ProcessorArchitecture -ne 'Amd64') {
    throw 'The AutoCAD plug-in must target x64.'
}
$commands = $assembly.GetType('AncadXlsx.AutoCAD.Commands', $true)
$check = $commands.GetMethod('CheckWorkbook', 'Static, NonPublic')
$check.Invoke($null, $null)
Write-Host 'The archived x64 plug-in passed the workbook check on .NET Framework.'
