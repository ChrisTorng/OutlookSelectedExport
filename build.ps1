# Build .NET Framework COM DLL and run the standalone regression tests without NuGet.
[CmdletBinding()]
param([switch]$SkipTests)
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $csc)) {
    throw '.NET Framework 4.x C# compiler not found. Install/enable .NET Framework 4.8.'
}
$bin = Join-Path $root 'bin'
New-Item -Path $bin -ItemType Directory -Force | Out-Null
$sources = @(Get-ChildItem (Join-Path $root 'src') -Filter '*.cs' | ForEach-Object FullName)
& $csc /nologo /target:library /platform:anycpu /optimize+ /codepage:65001 "/out:$bin\OutlookSelectedExport.dll" /r:System.dll /r:System.Core.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll @sources
if ($LASTEXITCODE -ne 0) { throw 'Add-in compilation failed.' }
if (-not $SkipTests) {
    $engine = Join-Path $root 'src\ExportEngine.cs'
    $test = Join-Path $root 'tests\ExportEngineTests.cs'
    & $csc /nologo /target:exe /platform:anycpu /codepage:65001 "/out:$bin\OutlookSelectedExport.Tests.exe" /r:System.dll /r:System.Core.dll $engine $test
    if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed.' }
    & "$bin\OutlookSelectedExport.Tests.exe"
    if ($LASTEXITCODE -ne 0) { throw 'Regression tests failed.' }
}
Write-Host "Built: $bin\OutlookSelectedExport.dll"
