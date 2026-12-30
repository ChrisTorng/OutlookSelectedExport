[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) {
    throw 'Close Classic Outlook completely before installing or updating the add-in.'
}

$source = Join-Path $PSScriptRoot 'bin\OutlookSelectedExport.dll'
if (-not (Test-Path -LiteralPath $source)) {
    $build = Join-Path $PSScriptRoot 'build.ps1'
    if (-not (Test-Path -LiteralPath $build)) { throw 'Add-in DLL is missing. Extract the complete release package.' }
    & $build
}
# For normal, non-elevated Outlook. No HKLM writes.
$target = Join-Path $env:LOCALAPPDATA 'ChrisTorng\OutlookSelectedExport'
New-Item -Path $target -ItemType Directory -Force | Out-Null
$dll = Join-Path $target 'OutlookSelectedExport.dll'
Copy-Item -LiteralPath $source -Destination $dll -Force
Unblock-File -LiteralPath $dll

$assembly = [Reflection.AssemblyName]::GetAssemblyName($dll)
$clsid = '{7BEA6EDD-9C43-4584-A939-ED37F25B379D}'
$progId = 'OutlookSelectedExport.Connect'
$class = 'OutlookSelectedExport.Connect'
$codeBase = ([Uri]$dll).AbsoluteUri
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ([Environment]::Is64BitOperatingSystem) { $views += [Microsoft.Win32.RegistryView]::Registry64 }

function Set-Values($base, [string] $path, [hashtable] $values) {
    $key = $base.CreateSubKey($path)
    try {
        foreach ($name in $values.Keys) { $key.SetValue([string]$name, $values[$name]) }
    } finally { $key.Dispose() }
}

foreach ($view in $views) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        $base = "Software\Classes\CLSID\$clsid"
        Set-Values $hkcu $base @{ '' = $class }
        Set-Values $hkcu "$base\ProgId" @{ '' = $progId }
        Set-Values $hkcu "Software\Classes\$progId" @{ '' = $class }
        Set-Values $hkcu "Software\Classes\$progId\CLSID" @{ '' = $clsid }
        $values = @{
            'Class' = $class
            'Assembly' = $assembly.FullName
            'RuntimeVersion' = 'v4.0.30319'
            'CodeBase' = $codeBase
        }
        Set-Values $hkcu "$base\InprocServer32" ($values + @{ '' = 'mscoree.dll'; 'ThreadingModel' = 'Both' })
        Set-Values $hkcu "$base\InprocServer32\$($assembly.Version)" $values
        Set-Values $hkcu "Software\Microsoft\Office\Outlook\Addins\$progId" @{
            'FriendlyName' = 'Outlook Selected Export'
            'Description' = 'Export selected emails as Unicode MSG or merged UTF-8 TXT.'
            'LoadBehavior' = [int]3
        }
    } finally { $hkcu.Dispose() }
}
Write-Host 'Installed for the current user. Restart Classic Outlook and open Home > Export selected.'
Write-Host "Installed DLL: $dll"
