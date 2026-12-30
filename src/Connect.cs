using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: ComVisible(false)]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.0.0.0")]
[assembly: System.Reflection.AssemblyTitle("Outlook Selected Export")]

namespace OutlookSelectedExport
{
    [ComVisible(true), Guid("7BEA6EDD-9C43-4584-A939-ED37F25B379D")]
    [ProgId("OutlookSelectedExport.Connect"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCallbacks))]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, IRibbonCallbacks
    {
        private object app;
        private bool busy;
        private const string SettingsKey = @"Software\ChrisTorng\OutlookSelectedExport";
        private const string Title = "Outlook Selected Export";

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom) { app = application; }
        public void OnDisconnection(int removeMode, ref Array custom) { app = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { app = null; }

        public string GetCustomUI(string ribbonId)
        {
            if (ribbonId != "Microsoft.Outlook.Explorer") return "";
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">
  <ribbon><tabs><tab idMso=""TabMail"">
    <group id=""oseExportGroup"" label=""Export selected"">
      <button id=""oseMsg"" label=""Export MSG"" size=""large"" imageMso=""FileSaveAs"" onAction=""ExportMsg"" screentip=""Export selected emails as MSG""/>
      <button id=""oseTxt"" label=""Export TXT"" size=""large"" imageMso=""FileSave"" onAction=""ExportTxt"" screentip=""Merge selected emails into one text file""/>
    </group>
  </tab></tabs></ribbon>
</customUI>";
        }

        public void ExportMsg(object control) { Export(control, false); }
        public void ExportTxt(object control) { Export(control, true); }

        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();

        private sealed class WindowOwner : IWin32Window
        {
            public WindowOwner(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; private set; }
        }

        private static void Release(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
                Marshal.ReleaseComObject(obj);
        }

        private static string LastFolder()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(SettingsKey))
                {
                    var folder = key == null ? null : key.GetValue("LastFolder") as string;
                    if (Directory.Exists(folder)) return folder;
                }
            }
            catch { }
            return Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        }

        private static void RememberFolder(string folder)
        {
            try { using (var key = Registry.CurrentUser.CreateSubKey(SettingsKey)) key.SetValue("LastFolder", folder); }
            catch { }
        }

        private void Export(object control, bool txt)
        {
            if (busy) return;
            busy = true;
            object explorer = null, selected = null;
            var owner = new WindowOwner(GetForegroundWindow());
            try
            {
                if (app == null) throw new InvalidOperationException("Outlook 尚未完成初始化。");
                // Prefer the window whose ribbon was clicked, not another window.
                try
                {
                    explorer = ((dynamic)control).Context;
                    selected = ((dynamic)explorer).Selection;
                }
                catch
                {
                    Release(selected); selected = null;
                    Release(explorer); explorer = null;
                    explorer = ((dynamic)app).ActiveExplorer();
                    if (explorer == null) throw new InvalidOperationException("找不到 Outlook 郵件清單視窗。");
                    selected = ((dynamic)explorer).Selection;
                }
                int count = (int)((dynamic)selected).Count;
                if (count == 0)
                {
                    MessageBox.Show(owner, "請先選取要匯出的郵件。", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                string directory;
                using (var picker = new FolderBrowserDialog())
                {
                    picker.Description = txt ? "選取合併 TXT 的輸出資料夾" : "選取 MSG 的輸出資料夾";
                    picker.ShowNewFolderButton = true;
                    picker.SelectedPath = LastFolder();
                    if (picker.ShowDialog(owner) != DialogResult.OK) return;
                    directory = picker.SelectedPath;
                }

                var txtPath = txt ? ExportEngine.TxtPath(directory) : null;
                bool overwrite = txt && File.Exists(txtPath);
                if (overwrite && MessageBox.Show(owner, "文字檔已存在，是否覆寫？\r\n" + txtPath, Title,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                RememberFolder(directory);

                using (var progress = new ProgressDialog(directory, txt ? "Export TXT" : "Export MSG"))
                {
                    var result = new ExportResult();
                    var mails = new List<MailRecord>();
                    var retained = new List<object>();
                    progress.Run(owner, delegate(Action<string> log)
                    {
                        try
                        {
                            for (int i = 1; i <= count; i++)
                            {
                                object item = null;
                                try
                                {
                                    item = ((dynamic)selected).Item(i);
                                    dynamic mail = item;
                                    if ((int)mail.Class != 43) { result.Skipped++; continue; }
                                    DateTime sent = (DateTime)mail.SentOn;
                                    if (txt && sent.Year <= 1900) sent = (DateTime)mail.ReceivedTime;
                                    if (txt && sent.Year <= 1900) throw new InvalidOperationException("找不到有效發信時間。");
                                    var record = new MailRecord { Index = i, SentOn = sent, Subject = (string)mail.Subject };
                                    if (txt) record.Body = (string)mail.Body;
                                    else
                                    {
                                        record.Subject = ExportEngine.SafeName(record.Subject);
                                        record.ReceivedTime = (DateTime)mail.ReceivedTime;
                                        object savedItem = item;
                                        record.SaveMsg = path => ((dynamic)savedItem).SaveAs(path, 9);
                                        retained.Add(item);
                                        item = null;
                                    }
                                    mails.Add(record);
                                }
                                catch (Exception ex)
                                {
                                    result.Failed++;
                                    log("第 " + i + " 個選取項目讀取失敗：" + ex.Message);
                                }
                                finally { Release(item); }
                            }
                            if (mails.Count == 0) log("沒有成功讀取任何郵件，未建立檔案。");
                            else if (txt)
                            {
                                try { ExportEngine.ExportTxt(mails, txtPath, overwrite, result, log); }
                                catch (Exception ex) { result.Failed += mails.Count; log("文字檔寫入失敗：" + ex.Message); }
                            }
                            else ExportEngine.ExportMsg(mails, directory, result, log);

                            log("");
                            log("完成：" + result.Success + " 封，略過 " + result.Skipped + " 個非郵件項目，失敗 " + result.Failed + " 個。");
                            if (result.OutputFile != null) log("輸出檔案：" + result.OutputFile);
                            else log("目標資料夾：" + directory);
                        }
                        finally
                        {
                            foreach (var item in retained) Release(item);
                        }
                    });
                }
            }
            catch (Exception ex) { MessageBox.Show(owner, ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error); }
            finally
            {
                Release(selected);
                Release(explorer);
                busy = false;
            }
        }
    }
}
