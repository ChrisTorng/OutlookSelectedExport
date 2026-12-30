[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) {
    throw 'Close Classic Outlook completely before uninstalling the add-in.'
}
$clsid = '{7BEA6EDD-9C43-4584-A939-ED37F25B379D}'
$progId = 'OutlookSelectedExport.Connect'
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ([Environment]::Is64BitOperatingSystem) { $views += [Microsoft.Win32.RegistryView]::Registry64 }
foreach ($view in $views) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        foreach ($key in @(
            "Software\Microsoft\Office\Outlook\Addins\$progId",
            "Software\Classes\CLSID\$clsid",
            "Software\Classes\$progId",
            'Software\ChrisTorng\OutlookSelectedExport'
        )) { $hkcu.DeleteSubKeyTree($key, $false) }
    } finally { $hkcu.Dispose() }
}
$target = Join-Path $env:LOCALAPPDATA 'ChrisTorng\OutlookSelectedExport'
$dll = Join-Path $target 'OutlookSelectedExport.dll'
if (Test-Path -LiteralPath $dll) { Remove-Item -LiteralPath $dll -Force }
if ((Test-Path -LiteralPath $target) -and @(Get-ChildItem -LiteralPath $target -Force).Count -eq 0) { Remove-Item -LiteralPath $target }
Write-Host 'Outlook Selected Export uninstalled. Exported mail files were not modified.'
