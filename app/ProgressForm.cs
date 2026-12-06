using System;
using System.Diagnostics;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>Visible only while downloading; hidden during installation.</summary>
    public sealed class ProgressForm : Form
    {
        private readonly ProgressBar _bar;
        private readonly Label _title;
        private readonly Label _detail;
        private readonly Label _speed;
        private readonly Label _file;
        private readonly Label _mode;
        private readonly CancellationTokenSource _cts;
        private readonly Button _cancel;

        public bool Cancelled { get; private set; }

        public bool Completed { get; private set; }

        public void MarkCompleted()
        {
            Completed = true;
        }

        public ProgressForm(string version, CancellationTokenSource cts = null)
        {
            _cts = cts;
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "OfficeGO - 下载";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = true;
            ControlBox = true;
            ShowInTaskbar = true;
            ClientSize = new Size(560, 205);
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);

            _title = new Label();
            _title.Text = "正在下载 Office " + version;
            _title.Location = new Point(18, 16);
            _title.AutoSize = true;
            Controls.Add(_title);

            _bar = new ProgressBar();
            _bar.Location = new Point(18, 48);
            _bar.Width = ClientSize.Width - 36;
            _bar.Height = 24;
            _bar.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            _bar.Minimum = 0;
            _bar.Maximum = 1000;
            _bar.Style = ProgressBarStyle.Continuous;
            Controls.Add(_bar);

            _detail = new Label();
            _detail.Text = "准备中...";
            _detail.Location = new Point(18, 84);
            _detail.Width = ClientSize.Width - 36 - 172 - 12;
            Controls.Add(_detail);

            _speed = new Label();
            _speed.Text = "速度: --";
            _speed.Location = new Point(ClientSize.Width - 18 - 172, 84);
            _speed.Width = 172;
            _speed.TextAlign = ContentAlignment.TopRight;
            Controls.Add(_speed);

            _mode = new Label();
            _mode.Text = string.Empty;
            _mode.Location = new Point(ClientSize.Width - 18 - 242, 16);
            _mode.Width = 242;
            _mode.TextAlign = ContentAlignment.TopRight;
            _mode.ForeColor = Color.DimGray;
            Controls.Add(_mode);

            _file = new Label();
            _file.Text = string.Empty;
            _file.Location = new Point(18, 116);
            _file.Width = ClientSize.Width - 36;
            _file.Height = 40;
            _file.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            _file.AutoEllipsis = true;
            _file.ForeColor = Color.DimGray;
            Controls.Add(_file);

            _cancel = new Button();
            _cancel.Text = "取消下载";
            _cancel.AutoSize = true;
            _cancel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _cancel.Padding = new Padding(14, 3, 14, 3);
            _cancel.Location = new Point(ClientSize.Width - 18 - _cancel.PreferredSize.Width, 158);
            _cancel.Anchor = AnchorStyles.Right | AnchorStyles.Bottom;
            _cancel.Click += delegate { RequestCancel(); };
            Controls.Add(_cancel);

            // The close button acts as cancel: leaving the dialog while the
            // download keeps running would block the caller on task.Wait().
            // Note: programmatic Close() also reports CloseReason.UserClosing,
            // so only intercept while the download is still running. Otherwise
            // the dialog could never be closed by the completion path.
            FormClosing += delegate(object sender, FormClosingEventArgs e)
            {
                if (e.CloseReason == CloseReason.UserClosing && !Completed && !Cancelled)
                {
                    e.Cancel = true;
                    RequestCancel();
                }
            };

            LinkLabel author = new LinkLabel();
            author.Text = "© 2026 ASYS科技  |  B站主页";
            author.Location = new Point(18, 164);
            author.AutoSize = true;
            author.LinkClicked += delegate
            {
                try
                {
                    ProcessStartInfo info = new ProcessStartInfo("https://space.bilibili.com/1052798387");
                    info.UseShellExecute = true;
                    Process.Start(info);
                }
                catch
                {
                    // Ignore shell failures.
                }
            };
            Controls.Add(author);

            try
            {
                this.Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                // Keep default icon.
            }

            Shown += delegate { DpiHelper.ScaleFormIfNeeded(this, new Size(560, 205)); };
        }

        private void RequestCancel()
        {
            if (Cancelled || Completed)
            {
                return;
            }
            Cancelled = true;
            _cancel.Enabled = false;
            _cancel.Text = "正在取消…";
            try { Hide(); } catch { }

            // CancellationTokenSource.Cancel() runs callbacks synchronously on
            // the calling thread, and HttpWebRequest.Abort() can block on a lock
            // held by a thread that is stuck in I/O — doing that on the UI
            // thread freezes the window. Cancel on a dedicated background thread.
            CancellationTokenSource cts = _cts;
            if (cts != null)
            {
                System.Threading.Thread cancelThread = new System.Threading.Thread(
                    new System.Threading.ThreadStart(delegate
                    {
                        try { cts.Cancel(); } catch { }
                    }));
                cancelThread.IsBackground = true;
                cancelThread.Start();
            }

            // Close immediately; the caller no longer waits for the worker.
            // Queue it so the close also works from the FormClosing (X) path.
            try
            {
                if (IsHandleCreated && !IsDisposed)
                {
                    BeginInvoke(new Action(delegate
                    {
                        try { DialogResult = DialogResult.Cancel; } catch { }
                        try { Close(); } catch { }
                    }));
                }
            }
            catch
            {
                // Form already gone.
            }
        }

        public void Report(DownloadProgress progress)
        {
            if (progress == null || IsDisposed || Disposing)
            {
                return;
            }

            if (InvokeRequired)
            {
                try
                {
                    BeginInvoke(new Action<DownloadProgress>(Report), progress);
                }
                catch (InvalidOperationException)
                {
                    // Form is closing.
                }
                return;
            }

            if (progress.Merging)
            {
                double mergePercent = progress.MergeTotal > 0
                    ? progress.MergeBytes * 100.0 / progress.MergeTotal
                    : 0.0;
                if (mergePercent > 100.0)
                {
                    mergePercent = 100.0;
                }
                int mergeValue = (int)Math.Round(mergePercent * 10.0);
                _bar.Style = ProgressBarStyle.Continuous;
                _bar.Value = Math.Max(0, Math.Min(1000, mergeValue));
                _detail.Text = "合并分片 " + mergePercent.ToString("0.0") + "%（" +
                               C2RDownloader.FormatSize(progress.MergeBytes) + " / " +
                               C2RDownloader.FormatSize(progress.MergeTotal) + "）";
                _speed.Text = "合并速度: " + C2RDownloader.FormatSize((long)progress.BytesPerSecond) + "/s";
                _file.Text = progress.CurrentFile ?? string.Empty;
                _mode.Text = "合并分片";
                return;
            }

            if (progress.TotalKnown && progress.TotalBytes > 0)
            {
                double percent = progress.BytesDownloaded * 100.0 / progress.TotalBytes;
                if (percent > 100.0)
                {
                    percent = 100.0;
                }
                int value = (int)Math.Round(percent * 10.0);
                _bar.Style = ProgressBarStyle.Continuous;
                _bar.Value = Math.Max(0, Math.Min(1000, value));
                _detail.Text = C2RDownloader.FormatSize(progress.BytesDownloaded) + " / " +
                               C2RDownloader.FormatSize(progress.TotalBytes) +
                               "  (" + percent.ToString("0.0") + "%)";
            }
            else
            {
                _bar.Style = ProgressBarStyle.Marquee;
                _detail.Text = C2RDownloader.FormatSize(progress.BytesDownloaded);
            }

            _speed.Text = "速度: " + C2RDownloader.FormatSize((long)progress.BytesPerSecond) + "/s";
            _file.Text = progress.CurrentFile ?? string.Empty;
            _mode.Text = string.IsNullOrEmpty(progress.Status)
                ? (progress.Mode ?? string.Empty)
                : progress.Status;
        }
    }
}
