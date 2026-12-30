# Run on a disposable Windows CI runner with a normal, standard-user profile.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
try {
    & "$root\install.ps1"
    foreach ($exe in @(
        "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe",
        "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
    )) {
        if (Test-Path -LiteralPath $exe) {
            & $exe -NoProfile -File "$PSScriptRoot\ComSmoke.ps1"
            if ($LASTEXITCODE -ne 0) { throw "COM smoke test failed: $exe" }
        }
    }
} finally {
    & "$root\uninstall.ps1"
}
