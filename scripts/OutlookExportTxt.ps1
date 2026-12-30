param(
    [Parameter(Position = 0)]
    [string] $Folder = "."
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# The destination folder defaults to the current PowerShell working directory.
$destination = (Resolve-Path -LiteralPath $Folder -ErrorAction Stop).ProviderPath
if (-not (Test-Path -LiteralPath $destination -PathType Container)) {
    throw "指定路徑不是資料夾：$destination"
}

# Avoid overwriting the output of Merge-Msg.ps1.
$folderName = Split-Path -Path $destination -Leaf
if ([string]::IsNullOrWhiteSpace($folderName)) { $folderName = 'Outlook' }
$outputFile = Join-Path $destination "$folderName - OutlookSelected.txt"

$outlook = $null
$explorer = $null
$selection = $null
$mails = [System.Collections.Generic.List[object]]::new()
$failed = 0
$skipped = 0

try {
    try {
        # Run from a non-elevated PowerShell process, matching normal Outlook.
        $outlook = New-Object -ComObject Outlook.Application
        $explorer = $outlook.ActiveExplorer()
        if ($null -eq $explorer) { throw '找不到 Outlook 郵件清單視窗。' }
        $selection = $explorer.Selection
        if ($selection.Count -eq 0) { throw '目前 Outlook 沒有選取郵件。' }
    }
    catch {
        throw "無法取得 Outlook 選取的郵件：$($_.Exception.Message)`n請使用一般權限 PowerShell，不要使用 Administrator。"
    }

    for ($i = 1; $i -le $selection.Count; $i++) {
        $item = $null
        try {
            $item = $selection.Item($i)
            if ([int]$item.Class -ne 43) {
                $skipped++
                continue
            }

            $sentOn = [datetime]$item.SentOn
            if ($sentOn.Year -le 1900) {
                # Keep a deterministic ordering when SentOn is missing.
                $sentOn = [datetime]$item.ReceivedTime
            }
            if ($sentOn.Year -le 1900) {
                throw '找不到有效的發信時間（SentOn / ReceivedTime）。'
            }

            $mails.Add([pscustomobject]@{
                Subject = [string]$item.Subject
                SentOn = $sentOn
                Body = [string]$item.Body
                SelectionIndex = $i
            })
        }
        catch {
            $failed++
            Write-Warning ("第 {0} 個選取項目讀取失敗：{1}" -f $i, $_.Exception.Message)
        }
        finally {
            if ($null -ne $item) {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($item)
            }
        }
    }

    if ($mails.Count -eq 0) { throw '沒有成功讀取任何郵件，未建立文字檔。' }

    $sorted = @($mails | Sort-Object SentOn, SelectionIndex)
    $total = $sorted.Count
    $sequenceWidth = ([string]$total).Length
    $blocks = [System.Collections.Generic.List[string]]::new()

    for ($i = 0; $i -lt $total; $i++) {
        $mail = $sorted[$i]
        $sequence = ($i + 1).ToString().PadLeft($sequenceWidth)
        $time = $mail.SentOn.ToString('MM-dd HH:mm:ss')
        $subject = $mail.Subject
        Write-Host ('{0}/{1} {2} {3}' -f $sequence, $total, $time, $subject)

        $body = $mail.Body.Trim()
        $blocks.Add("標題：$subject`r`n發出時間：$($mail.SentOn.ToString('yyyy-MM-dd HH:mm:ss'))`r`n`r`n$body")
    }

    $content = $blocks -join "`r`n---`r`n"
    [IO.File]::WriteAllText($outputFile, $content, [Text.UTF8Encoding]::new($true))

    Write-Host ''
    Write-Host ("完成：{0} 封，略過 {1} 個非郵件項目，失敗 {2} 個。" -f $total, $skipped, $failed)
    Write-Host "輸出檔案：$outputFile"
}
finally {
    if ($null -ne $selection) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($selection) }
    if ($null -ne $explorer) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($explorer) }
    if ($null -ne $outlook) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) }
}
