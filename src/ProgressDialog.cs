using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace OutlookSelectedExport
{
    internal sealed class ProgressDialog : Form
    {
        private readonly TextBox logBox;
        private readonly Button closeButton, openButton;
        private bool running = true;

        internal ProgressDialog(string directory, string title)
        {
            Text = title;
            StartPosition = FormStartPosition.CenterParent;
            MinimumSize = new Size(480, 260);
            Size = new Size(760, 430);
            ShowInTaskbar = false;
            MaximizeBox = false;

            var path = new Label { Text = directory, Dock = DockStyle.Top, AutoEllipsis = true, Height = 26 };
            logBox = new TextBox { Multiline = true, WordWrap = false, ReadOnly = true, ScrollBars = ScrollBars.Both,
                Dock = DockStyle.Fill, Font = new Font("Consolas", 10) };
            var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(5) };
            closeButton = new Button { Text = "Close", AutoSize = true, Enabled = false };
            openButton = new Button { Text = "Open folder", AutoSize = true, Enabled = false };
            closeButton.Click += (s, e) => Close();
            openButton.Click += (s, e) =>
            {
                try { Process.Start(new ProcessStartInfo(directory) { UseShellExecute = true }); }
                catch (Exception ex) { MessageBox.Show(this, ex.Message); }
            };
            bar.Controls.Add(closeButton); bar.Controls.Add(openButton);
            Controls.Add(logBox); Controls.Add(path); Controls.Add(bar);
            FormClosing += (s, e) => { if (running) e.Cancel = true; };
        }

        internal void Run(IWin32Window owner, Action<Action<string>> action)
        {
            Shown += (s, e) => BeginInvoke((Action)delegate
            {
                try { action(Append); }
                catch (Exception ex) { Append("發生錯誤：" + ex.Message); }
                finally
                {
                    running = false;
                    closeButton.Enabled = true;
                    openButton.Enabled = true;
                    AcceptButton = closeButton;
                }
            });
            ShowDialog(owner);
        }

        private void Append(string value)
        {
            logBox.AppendText(value + Environment.NewLine);
            logBox.Refresh();
            // Keep the modal progress dialog responsive. The owner is disabled,
            // and Connect also guards against a second export.
            Application.DoEvents();
        }
    }
}
