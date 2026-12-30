# Outlook Selected Export

[![Windows build](https://github.com/ChrisTorng/OutlookSelectedExport/actions/workflows/build.yml/badge.svg)](https://github.com/ChrisTorng/OutlookSelectedExport/actions/workflows/build.yml)

Classic Outlook COM add-in: export selected emails as Unicode Outlook MSG files or one merged UTF-8 text file, directly from the Home ribbon. All processing is local; the add-in does not modify or send email.

## 安裝（Windows / Classic Outlook）

1. 從 [Releases](https://github.com/ChrisTorng/OutlookSelectedExport/releases) 下載 OutlookSelectedExport 安裝套件（不是 Source code），若檔案內容已確認可信任，可在 ZIP 的 Properties > Unblock 解除下載標記，再解壓縮。
2. 完全關閉 Classic Outlook（Task Manager 中也不應有 OUTLOOK.EXE）。
3. 以一般使用者身分執行 `Install.cmd`（或在 Windows PowerShell 執行 ` .\install.ps1 `）。不需要系統管理員權限，不會變更系統的 ExecutionPolicy。
4. 重啟 Outlook，切到 Mail 的 **Home > Export selected**，應可看到 **Export MSG**、**Export TXT**。

支援 32-bit 與 64-bit Classic Outlook（Windows、.NET Framework 4.8，Office 2010 以上的 RibbonX；實際 Outlook 版本相容性尚待桌面測試）。不支援 New Outlook、Outlook on the web 或 Mac。這是傳統 COM 外掛，不是 Office.js 網頁外掛；不需要 VSTO Runtime 或 Visual Studio。

若按鈕未顯示：在 **File > Options > Add-ins** 的 **Manage: COM Add-ins > Go...** 確認 **Outlook Selected Export** 已勾選。如果遭 Outlook 停用，檢查 **Disabled Items** 與 **File > Info > Slow and Disabled COM Add-ins**。公司群組原則可能限制未簽章或使用者層級 COM 外掛；本專案不會更改該限制。

## 使用

1. 在郵件清單用 Ctrl、Shift 或 Ctrl+A 選取郵件。
2. 按 **Export MSG** 或 **Export TXT**。
3. 選取輸出資料夾（可新增資料夾，並記住上次選擇的路徑）。
4. 查看進度與完成／略過／失敗數量，可直接按 **Open folder** 檢視輸出。

### Export MSG

- 依 SentOn 由舊至新排序；同時間依選取順序。
- 每封郵件一個 Unicode `.msg`（Outlook SaveAs，olMSGUnicode = 9），保留 Outlook 原生訊息及附件。
- 檔名為郵件主旨；Windows 不允許的檔名字元改為相應全型符號、整理空白、處理保留名稱，檔名本體（含編號）最多 150 字元。
- 同名主旨（不區分大小寫）依序加上 ` (1)`、` (2)` 等編號；若目標已有相同檔名，繼續增加編號，不覆寫。
- 檔案建立時間 = 原始發信時間（SentOn）；修改時間 = 原始收信時間（ReceivedTime）；無效時間不設定。
- 進度為 `目前序號/總數量 MM-dd HH:mm:ss 檔名`，不含副檔名。

### Export TXT

- 所有成功讀取的選取郵件合併成一個 `<資料夾名稱> - OutlookSelected.txt`（UTF-8 BOM）。
- 依發信時間由舊至新排序；若 SentOn 無效，使用 ReceivedTime；兩者都無效則略過並列為讀取失敗。同時間依選取順序。
- 保留原始主旨與純文字內文（前後空白移除），格式與附上的 PS1 相同；不包含附件。
- 每封以一行 `---` 分隔，無最後多餘分隔線。

```text
標題：郵件主旨
發出時間：2026-12-30 10:00:00

郵件內容
---
標題：另一封郵件
發出時間：2026-12-30 10:01:00

另一封郵件的內容
```

- 同名 TXT 已存在時先詢問是否覆寫；取消不修改原檔。這是相對原始 PS1 的安全性改善。

兩種操作均只處理 MailItem（Class = 43），其他選取項目會略過。匯出期間保留 Outlook COM 操作在 UI 執行緒上，不將 Outlook 物件交給背景執行緒。

## 更新 / 移除

關閉 Outlook 後，執行新版的 Install.cmd 即可更新。執行 Uninstall.cmd 移除外掛與其設定；已匯出郵件不會被刪除。

## 直接由原始碼安裝

```powershell
git clone https://github.com/ChrisTorng/OutlookSelectedExport.git
cd OutlookSelectedExport
.\build.ps1
.\install.ps1
```

build.ps1 使用 Windows 內建 .NET Framework C# 編譯器，無 NuGet、SDK 或 Visual Studio 依賴。亦可用 Visual Studio 開啟 OutlookSelectedExport.csproj（.NET Framework 4.8 targeting pack）。由 source build 的二進位檔會輸出到 bin/。

安裝為 per-user COM registration：DLL 放在 `%LOCALAPPDATA%\ChrisTorng\OutlookSelectedExport`，註冊 HKCU 的 COM CLSID/ProgID 及 Outlook Addins（在 64-bit Windows 同時處理 32/64-bit registry view），不使用 HKLM。

## 原始 PowerShell 腳本

原始使用者提供的腳本原樣保存在：

- [OutlookExportMsg.ps1](scripts/OutlookExportMsg.ps1)
- [OutlookExportTxt.ps1](scripts/OutlookExportTxt.ps1)

可獨立執行，與外掛不互相依賴：

```powershell
.\scripts\OutlookExportMsg.ps1 "D:\MailExport"
.\scripts\OutlookExportTxt.ps1 "D:\MailExport"
```

TXT 腳本要求目標資料夾先存在，並會直接覆寫其輸出 TXT，與外掛的確認機制不同。

## Tests

Windows GitHub Actions builds the DLL, tests export formatting, naming, time metadata, collision handling using temporary mock mail files, and runs COM registration, activation and Ribbon dispatch smoke tests in 32-bit and 64-bit Windows PowerShell. The hosted runner does not contain a configured Classic Outlook mailbox; actual Outlook ribbon/load, SaveAs and selected-mail integration require a manual test on a Windows computer with Outlook.

## Microsoft references

- [Implementing IRibbonExtensibility in Outlook](https://learn.microsoft.com/en-us/office/vba/outlook/how-to/office-fluent-ui-extensibility/implementing-the-iribbonextensibility-interface)
- [IRibbonExtensibility](https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.core.iribbonextensibility?view=office-pia)

MIT license.
