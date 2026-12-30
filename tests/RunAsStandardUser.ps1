# CI only. Temporary account and files exist solely on the disposable runner.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$user = 'oseSmoke' + [Guid]::NewGuid().ToString('N').Substring(0, 8)
$password = ConvertTo-SecureString ("Z9!" + [Guid]::NewGuid().ToString('N') + "@a") -AsPlainText -Force
$stage = Join-Path $env:PUBLIC $user
try {
    New-LocalUser -Name $user -Password $password -Description 'Temporary COM registration smoke test' | Out-Null
    Add-LocalGroupMember -SID 'S-1-5-32-545' -Member $user
    New-Item -ItemType Directory -Path $stage -Force | Out-Null
    Copy-Item "$root\install.ps1", "$root\uninstall.ps1", "$root\bin", "$root\tests" -Destination $stage -Recurse
    & icacls.exe $stage /grant "${env:COMPUTERNAME}\${user}:(OI)(CI)RX"
    if ($LASTEXITCODE -ne 0) { throw 'Failed to grant read access to test files.' }
    $credential = [PSCredential]::new("$env:COMPUTERNAME\$user", $password)
    $stdout = Join-Path $stage 'stdout.txt'
    $stderr = Join-Path $stage 'stderr.txt'
    $args = @('-NoProfile', '-ExecutionPolicy', 'RemoteSigned', '-File', ('"' + "$stage\tests\RunComSmoke.ps1" + '"'))
    $proc = Start-Process "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -Credential $credential -LoadUserProfile -ArgumentList $args -WorkingDirectory $stage -RedirectStandardOutput $stdout -RedirectStandardError $stderr -Wait -PassThru
    Get-Content -LiteralPath $stdout
    Get-Content -LiteralPath $stderr
    if ($proc.ExitCode -ne 0) { throw "Standard-user COM smoke failed: $($proc.ExitCode)" }
} finally {
    if (Get-LocalUser -Name $user -ErrorAction SilentlyContinue) { Remove-LocalUser -Name $user }
    if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
}
