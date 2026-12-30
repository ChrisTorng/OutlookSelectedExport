# 匯出 Classic Outlook 目前選取的郵件為 .msg。
# 使用一般權限 PowerShell，且先在 Outlook 選取要匯出的郵件。
param(
    [Parameter(Position = 0)]
    [string] $OutputDir = '.'
)

$ErrorActionPreference = 'Stop'
$MaxBaseNameLength = 150

New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
$OutputDir = (Resolve-Path -LiteralPath $OutputDir).ProviderPath

function Get-SafeFileName {
    param([string] $Name, [int] $MaxLength = 150)

    if ([string]::IsNullOrWhiteSpace($Name)) { $Name = '(No Subject)' }

    # 使用全型相應符號，不用底線抹去主旨原意。
    $fullwidth = @{
        '<' = '＜'; '>' = '＞'; ':' = '：'; '"' = '＂'
        '/' = '／'; '\' = '＼'; '|' = '｜'; '?' = '？'; '*' = '＊'
    }
    foreach ($char in $fullwidth.Keys) {
        $Name = $Name.Replace($char, $fullwidth[$char])
    }
    # 控制字元沒有合適的全型對應，改為空格。
    $Name = [regex]::Replace($Name, '[\x00-\x1F]', ' ')
    $Name = ($Name -replace '\s+', ' ').Trim().TrimEnd('.')
    if ($Name.Length -gt $MaxLength) {
        $Name = $Name.Substring(0, $MaxLength).Trim().TrimEnd('.')
    }
    if ([string]::IsNullOrWhiteSpace($Name)) { return '(No Subject)' }
    # Windows 特殊保留裝置名稱不可當檔名使用。
    if ($Name -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\..*)?$') {
        $Name = "($Name)"
    }
    return $Name
}

function Get-AvailablePath {
    param(
        [string] $Directory,
        [string] $BaseName,
        [bool] $Numbered,
        [int] $Number
    )

    $suffix = if ($Numbered) { " ($Number)" } else { '' }
    $name = $BaseName
    $max = [Math]::Max(1, $MaxBaseNameLength - $suffix.Length)
    if ($name.Length -gt $max) { $name = $name.Substring(0, $max).TrimEnd(' ', '.') }
    $path = Join-Path $Directory ($name + $suffix + '.msg')
    while (Test-Path -LiteralPath $path) {
        # 不覆寫原有 MSG。遇到已存在的檔名，就加大編號。
        if (-not $Numbered) { $Numbered = $true; $Number = 1 }
        else { $Number++ }
        $suffix = " ($Number)"
        $max = [Math]::Max(1, $MaxBaseNameLength - $suffix.Length)
        $name = $BaseName
        if ($name.Length -gt $max) { $name = $name.Substring(0, $max).TrimEnd(' ', '.') }
        $path = Join-Path $Directory ($name + $suffix + '.msg')
    }
    return $path
}

try {
    $Outlook = New-Object -ComObject Outlook.Application
    $Explorer = $Outlook.ActiveExplorer()
    if ($null -eq $Explorer) { throw '找不到 Outlook Explorer 視窗。' }
    $Selection = $Explorer.Selection
    if ($Selection.Count -eq 0) { throw '目前 Outlook 沒有選取任何項目。' }
} catch {
    throw "無法讀取 Classic Outlook 選取郵件：$($_.Exception.Message)。請使用一般權限 PowerShell。"
}

# 先收集資料，再排序及計算同名數量；匯出時保留 COM 物件以便 SaveAs。
$mails = [System.Collections.Generic.List[object]]::new()
$failed = 0
for ($i = 1; $i -le $Selection.Count; $i++) {
    $item = $null
    try {
        $item = $Selection.Item($i)
        if ($item.Class -ne 43) { continue }  # olMail
        $sent = [datetime] $item.SentOn
        $received = [datetime] $item.ReceivedTime
        $subject = Get-SafeFileName -Name ([string] $item.Subject) -MaxLength $MaxBaseNameLength
        $mails.Add([pscustomobject]@{
            Item = $item; Subject = $subject; SentOn = $sent
            ReceivedTime = $received; OriginalIndex = $i
        })
        $item = $null # 交由 $mails 在匯出完成後釋放
    } catch {
        $failed++
        Write-Warning "讀取第 $i 封郵件失敗：$($_.Exception.Message)"
    } finally {
        if ($null -ne $item) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($item) }
    }
}

$sorted = @($mails | Sort-Object SentOn, OriginalIndex)
$counts = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::OrdinalIgnoreCase)
foreach ($mail in $sorted) {
    if (-not $counts.ContainsKey($mail.Subject)) { $counts[$mail.Subject] = 0 }
    $counts[$mail.Subject]++
}
$indices = [System.Collections.Generic.Dictionary[string,int]]::new([System.StringComparer]::OrdinalIgnoreCase)
$success = 0
$total = $sorted.Count
$sequenceWidth = ([string]$total).Length
$current = 0
try {
    foreach ($mail in $sorted) {
        $current++
        $subject = $mail.Subject
        if (-not $indices.ContainsKey($subject)) { $indices[$subject] = 0 }
        $indices[$subject]++
        $numbered = $counts[$subject] -gt 1
        $path = Get-AvailablePath -Directory $OutputDir -BaseName $subject -Numbered $numbered -Number $indices[$subject]
        try {
            $mail.Item.SaveAs($path, 9) # olMSGUnicode
            $file = Get-Item -LiteralPath $path
            if ($mail.SentOn.Year -gt 1900) { $file.CreationTime = $mail.SentOn }
            if ($mail.ReceivedTime.Year -gt 1900) { $file.LastWriteTime = $mail.ReceivedTime }
            $success++
            $sequence = $current.ToString().PadLeft($sequenceWidth)
            $sentTime = $mail.SentOn.ToString('MM-dd HH:mm:ss')
            $fileName = [IO.Path]::GetFileNameWithoutExtension($path)
            Write-Host ('{0}/{1} {2} {3}' -f $sequence, $total, $sentTime, $fileName)
        } catch {
            $failed++
            Write-Warning "匯出失敗：$([IO.Path]::GetFileName($path))：$($_.Exception.Message)"
        }
    }
} finally {
    foreach ($mail in $mails) {
        if ($null -ne $mail.Item) {
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($mail.Item)
        }
    }
}
