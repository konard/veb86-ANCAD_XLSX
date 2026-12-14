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
if ($manifestVersion -notlike '*.*') {
    $manifestVersion += '.0'
}
$appData = Join-Path ([System.IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
$plugins = Join-Path $appData 'Autodesk\ApplicationPlugins'
Expand-Archive -LiteralPath $archive.FullName -DestinationPath $plugins

$bundle = Join-Path $plugins 'ANCAD_XLSX.bundle'
$null = Get-Item -LiteralPath (Join-Path $plugins 'INSTALL.md')
[xml] $manifest = Get-Content -LiteralPath (Join-Path $bundle 'PackageContents.xml') -Raw
$package = $manifest.ApplicationPackage
if ($package.Name -cne 'ANCAD_XLSX' -or $package.AppVersion -cne $manifestVersion) {
    throw 'The package name or version is incorrect.'
}

foreach ($hostAssembly in 'AcCoreMgd.dll', 'AcDbMgd.dll', 'AcMgd.dll') {
    if (Get-ChildItem -LiteralPath $bundle -Recurse -Filter $hostAssembly -File) {
        throw "The ZIP redistributes $hostAssembly, which AutoCAD supplies."
    }
}

$expectedComponents = @(
    @{ Module = './Contents/AncadXlsx.AutoCAD.2020.dll'; Min = 'R23.1'; Max = 'R23.1' }
    @{ Module = './Contents/AncadXlsx.AutoCAD.2021.dll'; Min = 'R24.0'; Max = 'R24.3' }
    @{ Module = './Contents/2025/AncadXlsx.AutoCAD.2025.dll'; Min = 'R25.0'; Max = 'R25.1'; Target = 'net8.0' }
    @{ Module = './Contents/2027/AncadXlsx.AutoCAD.2027.dll'; Min = 'R26.0'; Max = 'R26.0'; Target = 'net10.0' }
)
$components = @($package.Components.ComponentEntry)
if ($components.Count -ne $expectedComponents.Count) {
    throw 'Expected four components for AutoCAD 2020-2027.'
}

foreach ($expected in $expectedComponents) {
    $component = $components | Where-Object { $_.ModuleName -ceq $expected.Module }
    $requirements = $component.RuntimeRequirements
    if ($requirements.OS -cne 'Win64' -or $requirements.Platform -cne 'AutoCAD*' -or
        $requirements.SeriesMin -cne $expected.Min -or $requirements.SeriesMax -cne $expected.Max -or
        $component.AppType -cne '.Net' -or $component.LoadOnAutoCADStartup -cne 'True') {
        throw "Incorrect manifest entry for $($expected.Module)."
    }

    # Run the same workbook check exposed by ANCADXLSXCHECK, using only the archive's DLLs.
    $module = Join-Path $bundle $component.ModuleName
    if ($expected.Target) {
        $null = Get-Item -LiteralPath ([System.IO.Path]::ChangeExtension($module, '.deps.json'))
        $project = Join-Path $PSScriptRoot 'RuntimeCheck/RuntimeCheck.csproj'
        dotnet run --project $project --framework $expected.Target --configuration Release -- $module
        if ($LASTEXITCODE -ne 0) {
            throw "Workbook check failed on $($expected.Target) for $module."
        }
        continue
    }

    $null = Get-Item -LiteralPath "$module.config"
    $assembly = [System.Reflection.Assembly]::LoadFrom($module)
    if ($assembly.GetName().ProcessorArchitecture -ne 'Amd64') {
        throw "$module must target x64."
    }
    $commands = $assembly.GetType('AncadXlsx.AutoCAD.Commands', $true)
    $flags = [System.Reflection.BindingFlags]'Static, NonPublic'
    $check = $commands.GetMethod('CheckWorkbook', $flags)
    try {
        $check.Invoke($null, $null)
    } catch {
        throw $_.Exception.ToString()
    }
    Write-Host "Workbook check passed on .NET Framework for $($module)."
}
