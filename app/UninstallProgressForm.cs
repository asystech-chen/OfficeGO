using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeInstaller
{
    /// <summary>卸载进度窗口：步骤状态用颜色区分（黄=进行中，绿=完成，红=失败）。</summary>
    internal sealed class UninstallProgressForm : Form
    {
        private sealed class StepItem
        {
            public string Text;
            public int State; // 1 running, 2 done, 3 failed
            public override string ToString() { return Text; }
        }

        private readonly Label _header;
        private readonly ListBox _steps;
        private readonly Label _detail;
        private readonly ProgressBar _bar;
        private readonly Label _elapsed;
        private readonly Timer _timer;
        private readonly DateTime _started = DateTime.UtcNow;
        private bool _allowClose;

        public UninstallProgressForm(string headerText)
        {
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Text = "卸载 Office";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ControlBox = false;
            ClientSize = new Size(540, 380);
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.ColumnCount = 1;
            layout.RowCount = 5;
            layout.Padding = new Padding(16, 14, 16, 12);
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _header = new Label();
            _header.Text = headerText + "，请稍候…";
            _header.AutoSize = true;
            _header.Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            _header.Margin = new Padding(0, 0, 0, 8);

            _steps = new ListBox();
            _steps.Dock = DockStyle.Fill;
            _steps.IntegralHeight = false;
            _steps.SelectionMode = SelectionMode.None;
            _steps.DrawMode = DrawMode.OwnerDrawFixed;
            _steps.ItemHeight = 24;
            _steps.BorderStyle = BorderStyle.FixedSingle;
            _steps.DrawItem += DrawStep;

            _detail = new Label();
            _detail.Text = "准备中…";
            _detail.AutoSize = false;
            _detail.Height = 24;
            _detail.Dock = DockStyle.Fill;
            _detail.AutoEllipsis = true;
            _detail.TextAlign = ContentAlignment.MiddleLeft;
            _detail.ForeColor = Color.DimGray;
            _detail.Margin = new Padding(0, 6, 0, 2);

            _bar = new ProgressBar();
            _bar.Dock = DockStyle.Fill;
            _bar.Minimum = 0;
            _bar.Maximum = 100;
            _bar.Style = ProgressBarStyle.Continuous;
            _bar.Margin = new Padding(0, 2, 0, 4);

            TableLayoutPanel footer = new TableLayoutPanel();
            footer.Dock = DockStyle.Fill;
            footer.ColumnCount = 2;
            footer.RowCount = 1;
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

            _elapsed = new Label();
            _elapsed.Text = "已用 00:00";
            _elapsed.AutoSize = true;
            _elapsed.ForeColor = Color.Gray;

            Label hint = new Label();
            hint.Text = "请勿关闭此窗口";
            hint.AutoSize = true;
            hint.ForeColor = Color.Gray;
            hint.Anchor = AnchorStyles.Right;
            hint.TextAlign = ContentAlignment.MiddleRight;

            footer.Controls.Add(_elapsed, 0, 0);
            footer.Controls.Add(hint, 1, 0);

            layout.Controls.Add(_header, 0, 0);
            layout.Controls.Add(_steps, 0, 1);
            layout.Controls.Add(_detail, 0, 2);
            layout.Controls.Add(_bar, 0, 3);
            layout.Controls.Add(footer, 0, 4);
            Controls.Add(layout);

            _timer = new Timer();
            _timer.Interval = 500;
            _timer.Tick += delegate
            {
                TimeSpan span = DateTime.UtcNow - _started;
                _elapsed.Text = "已用 " + span.ToString(@"mm\:ss");
            };
            _timer.Start();
        }

        public void ApplyUpdate(UninstallProgressUpdate update)
        {
            if (update == null || string.IsNullOrEmpty(update.Step) || IsDisposed)
            {
                return;
            }
            StepItem found = null;
            foreach (object item in _steps.Items)
            {
                StepItem step = item as StepItem;
                if (step != null && string.Equals(step.Text, update.Step, StringComparison.Ordinal))
                {
                    found = step;
                    break;
                }
            }
            if (found == null)
            {
                found = new StepItem();
                found.Text = update.Step;
                _steps.Items.Add(found);
            }
            found.State = update.State;
            if (!string.IsNullOrEmpty(update.Detail))
            {
                _detail.Text = update.Detail;
            }
            int percent = Math.Max(0, Math.Min(100, update.Percent));
            if (_bar.Value != percent)
            {
                _bar.Value = percent;
            }
            _steps.Invalidate();
        }

        public void AllowCloseNow()
        {
            _allowClose = true;
            _timer.Stop();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!_allowClose)
            {
                e.Cancel = true;
                return;
            }
            base.OnFormClosing(e);
        }

        private void DrawStep(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= _steps.Items.Count)
            {
                return;
            }
            StepItem step = _steps.Items[e.Index] as StepItem;
            if (step == null)
            {
                return;
            }
            e.DrawBackground();
            Color color = SystemColors.ControlText;
            if (step.State == 1)
            {
                color = Color.FromArgb(170, 115, 0);
            }
            else if (step.State == 2)
            {
                color = Color.FromArgb(0, 120, 60);
            }
            else if (step.State == 3)
            {
                color = Color.Firebrick;
            }
            string prefix = step.State == 2 ? "✔ " : (step.State == 3 ? "✘ " : "  ");
            TextRenderer.DrawText(e.Graphics, prefix + step.Text, _steps.Font, e.Bounds, color,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter |
                TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
        }
    }
}
