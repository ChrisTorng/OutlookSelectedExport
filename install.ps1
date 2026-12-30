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

$progId = 'OutlookSelectedExport.Connect'
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ([Environment]::Is64BitOperatingSystem) { $views += [Microsoft.Win32.RegistryView]::Registry64 }

# Generate canonical CLR COM registration with RegAsm, but import it into
# the current user's Classes hive instead of writing to machine-wide HKCR.
$regasm = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\RegAsm.exe'
$regFile = Join-Path ([IO.Path]::GetTempPath()) ("OutlookSelectedExport-" + [Guid]::NewGuid().ToString("N") + ".reg")
try {
    & $regasm $dll /nologo /codebase "/regfile:$regFile"
    if ($LASTEXITCODE -ne 0) { throw 'RegAsm registration generation failed.' }
    $registration = [IO.File]::ReadAllText($regFile)
    $registration = $registration.Replace('[HKEY_CLASSES_ROOT\', '[HKEY_CURRENT_USER\Software\Classes\')
    [IO.File]::WriteAllText($regFile, $registration, [Text.Encoding]::Unicode)
    foreach ($view in $views) {
        $bits = if ($view -eq [Microsoft.Win32.RegistryView]::Registry64) { '64' } else { '32' }
        & reg.exe import $regFile "/reg:$bits"
        if ($LASTEXITCODE -ne 0) { throw "COM registry import failed ($bits-bit)." }
        $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try {
            $key = $hkcu.CreateSubKey("Software\Microsoft\Office\Outlook\Addins\$progId")
            try {
                $key.SetValue('FriendlyName', 'Outlook Selected Export')
                $key.SetValue('Description', 'Export selected emails as Unicode MSG or merged UTF-8 TXT.')
                $key.SetValue('LoadBehavior', 3, [Microsoft.Win32.RegistryValueKind]::DWord)
            } finally { $key.Dispose() }
        } finally { $hkcu.Dispose() }
    }
} finally {
    if (Test-Path -LiteralPath $regFile) { Remove-Item -LiteralPath $regFile -Force }
}
Write-Host 'Installed for the current user. Restart Classic Outlook and open Home > Export selected.'
Write-Host "Installed DLL: $dll"
