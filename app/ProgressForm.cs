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
        private readonly TableLayoutPanel _layout;

        public bool Cancelled { get; private set; }

        public bool Completed { get; private set; }

        public void MarkCompleted()
        {
            Completed = true;
        }

        public ProgressForm(string version, CancellationTokenSource cts = null)
        {
            _cts = cts;
            AutoScaleMode = AutoScaleMode.None;
            Text = "OfficeGO - 下载";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = true;
            ControlBox = true;
            ShowInTaskbar = true;
            ClientSize = new Size(560, 205);
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);

            TableLayoutPanel layout = new TableLayoutPanel();
            _layout = layout;
            layout.Dock = DockStyle.Fill;
            layout.Padding = new Padding(18, 16, 18, 12);
            layout.ColumnCount = 2;
            layout.RowCount = 5;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _title = new Label();
            _title.Text = "正在下载 Office " + version;
            _title.AutoSize = false;
            _title.AutoEllipsis = true;
            _title.Dock = DockStyle.Fill;
            _title.TextAlign = ContentAlignment.MiddleLeft;
            _title.Margin = new Padding(0, 0, 8, 0);

            _mode = new Label();
            _mode.Text = string.Empty;
            _mode.AutoSize = true;
            _mode.Anchor = AnchorStyles.Right;
            _mode.TextAlign = ContentAlignment.MiddleRight;
            _mode.ForeColor = Color.DimGray;
            _mode.Margin = new Padding(8, 0, 0, 0);

            _bar = new ProgressBar();
            _bar.Dock = DockStyle.Fill;
            _bar.Margin = new Padding(0, 8, 0, 6);
            _bar.Minimum = 0;
            _bar.Maximum = 1000;
            _bar.Style = ProgressBarStyle.Continuous;

            _detail = new Label();
            _detail.Text = "准备中...";
            _detail.AutoSize = false;
            _detail.AutoEllipsis = true;
            _detail.Dock = DockStyle.Fill;
            _detail.TextAlign = ContentAlignment.MiddleLeft;
            _detail.Margin = new Padding(0, 0, 8, 0);

            _speed = new Label();
            _speed.Text = "速度: --";
            _speed.AutoSize = true;
            _speed.Anchor = AnchorStyles.Right;
            _speed.TextAlign = ContentAlignment.MiddleRight;
            _speed.Margin = new Padding(8, 0, 0, 0);

            _file = new Label();
            _file.Text = string.Empty;
            _file.AutoSize = false;
            _file.AutoEllipsis = true;
            _file.Dock = DockStyle.Fill;
            _file.ForeColor = Color.DimGray;
            _file.Margin = new Padding(0, 6, 0, 0);
            _file.TextAlign = ContentAlignment.MiddleLeft;

            _cancel = new Button();
            _cancel.Text = "取消下载";
            _cancel.AutoSize = true;
            _cancel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _cancel.Padding = new Padding(14, 3, 14, 3);
            _cancel.Anchor = AnchorStyles.Right;
            _cancel.Margin = new Padding(8, 6, 0, 0);
            _cancel.Click += delegate { RequestCancel(); };

            layout.Controls.Add(_title, 0, 0);
            layout.Controls.Add(_mode, 1, 0);
            layout.Controls.Add(_bar, 0, 1);
            layout.SetColumnSpan(_bar, 2);
            layout.Controls.Add(_detail, 0, 2);
            layout.Controls.Add(_speed, 1, 2);
            layout.Controls.Add(_file, 0, 3);
            layout.SetColumnSpan(_file, 2);
            layout.Controls.Add(_cancel, 1, 4);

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
            author.AutoSize = true;
            author.Anchor = AnchorStyles.Left;
            author.Margin = new Padding(0, 6, 8, 0);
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
            layout.Controls.Add(author, 0, 4);
            Controls.Add(layout);

            try
            {
                this.Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                // Keep default icon.
            }

            Load += delegate { ApplyDpiSizes(); };
        }

        private void ApplyDpiSizes()
        {
            float scale = DpiHelper.GetScale(this);
            if (scale <= 1.01f)
            {
                return;
            }

            DpiHelper.ScaleControlMetrics(this, scale);
            _layout.Padding = DpiHelper.ScalePadding(new Padding(18, 16, 18, 12), scale);
            _layout.RowStyles[1].Height = (int)Math.Round(40 * scale);
            _layout.RowStyles[3].Height = (int)Math.Round(30 * scale);
            ClientSize = new Size(
                (int)Math.Round(560 * scale),
                (int)Math.Round(205 * scale));
            _layout.PerformLayout();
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
