param(
    [string]$EplanBinDir = "C:\Program Files\EPLAN\Platform\2025.0.3\Bin",
    [string]$OutDir = ""
)

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $OutDir = Join-Path $scriptDir "bin\Release"
}
if (-not (Test-Path $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { throw "未找到 .NET Framework 4.8 64位编译器：$csc" }
if (-not (Test-Path $EplanBinDir)) { throw "未找到 EPLAN Bin 目录：$EplanBinDir" }

$nuget = Join-Path $env:USERPROFILE ".nuget\packages"
$depDlls = @(
    (Join-Path $nuget "acadsharp\3.8.35\lib\net48\ACadSharp.dll"),
    (Join-Path $nuget "system.memory\4.6.3\lib\net462\System.Memory.dll"),
    (Join-Path $nuget "system.buffers\4.6.1\lib\net462\System.Buffers.dll"),
    (Join-Path $nuget "system.numerics.vectors\4.6.1\lib\net462\System.Numerics.Vectors.dll"),
    (Join-Path $nuget "system.runtime.compilerservices.unsafe\6.1.2\lib\net462\System.Runtime.CompilerServices.Unsafe.dll")
)

foreach ($d in $depDlls) {
    if (-not (Test-Path $d)) { throw "缺少 ACadSharp 依赖 DLL：$d" }
    Copy-Item $d -Destination $OutDir -Force
}

$outDll = Join-Path $OutDir "EplanTools.EplAddin.DwgDxfMergePro.dll"
$sources = @(
    (Join-Path $scriptDir "Properties\AssemblyInfo.cs"),
    (Join-Path $scriptDir "Models.cs"),
    (Join-Path $scriptDir "EplanDataModelService.cs"),
    (Join-Path $scriptDir "AcadSharpMergeEngine.cs"),
    (Join-Path $scriptDir "MergeEngines.cs"),
    (Join-Path $scriptDir "LayoutPreviewCanvas.cs"),
    (Join-Path $scriptDir "AdvancedSettingsDialog.cs"),
    (Join-Path $scriptDir "WorkbenchForm.cs"),
    (Join-Path $scriptDir "AddInModule.cs")
)

$refs = @(
    "System.dll",
    "System.Core.dll",
    "System.Drawing.dll",
    "System.Windows.Forms.dll",
    "System.Xml.dll",
    $depDlls[0],
    $depDlls[1],
    (Join-Path $EplanBinDir "Eplan.EplApi.AFu.dll"),
    (Join-Path $EplanBinDir "Eplan.EplApi.Baseu.dll"),
    (Join-Path $EplanBinDir "Eplan.EplApi.DataModelu.dll"),
    (Join-Path $EplanBinDir "Eplan.EplApi.Guiu.dll"),
    (Join-Path $EplanBinDir "Eplan.EplApi.HEServicesu.dll"),
    (Join-Path $EplanBinDir "Eplan.EplApi.MasterDatau.dll")
)

$argsList = @(
    "/nologo",
    "/target:library",
    "/platform:x64",
    "/optimize+",
    "/warn:4",
    "/utf8output",
    "/out:$outDll"
)
foreach ($r in $refs) { $argsList += "/r:$r" }
foreach ($s in $sources) { $argsList += $s }

Write-Host "Compiling EplanTools.EplAddin.DwgDxfMergePro.dll (v3.0 Tri-Engine) ..."
& $csc @argsList
if ($LASTEXITCODE -ne 0) { throw "编译失败（退出码 $LASTEXITCODE）" }

$fi = Get-Item $outDll
Write-Host ("编译成功：{0} ({1:N0} 字节)" -f $fi.FullName, $fi.Length)
