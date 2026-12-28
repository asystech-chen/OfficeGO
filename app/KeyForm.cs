using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>
    /// Small dialog that asks for a product key, formats it as the user
    /// types and recognizes the product offline (Office 2013+ keys carry
    /// their SKU group id inside the key).
    /// </summary>
    public sealed class KeyForm : Form
    {
        private readonly TextBox _key;
        private readonly Label _status;
        private readonly LinkLabel _redeem;
        private readonly Button _ok;
        private readonly Label _label;
        private readonly FlowLayoutPanel _buttons;
        private KeyLookupResult _match;
        private bool _formatting;

        public string ProductKey { get; private set; }
        public KeyLookupResult Match { get { return _match; } }

        public KeyForm()
        {
            AutoScaleMode = AutoScaleMode.None;

            Text = "我有密钥";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(560, 252);
            Font = new Font("Microsoft YaHei UI", 9F);

            Label label = new Label();
            _label = label;
            label.Text = "请粘贴你的 Office 产品密钥（会自动补上短横线）：";
            label.AutoSize = true;
            label.Location = new Point(16, 16);

            _key = new TextBox();
            _key.Location = new Point(18, 42);
            _key.Width = ClientSize.Width - 36;
            _key.Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top;
            _key.Font = new Font("Consolas", 10.5F, FontStyle.Regular);
            _key.MaxLength = ProductKeyFormat.FormattedLength;
            _key.TextChanged += delegate { Reformat(); };

            _status = new Label();
            _status.Location = new Point(18, 76);
            _status.Size = new Size(ClientSize.Width - 36, 74);
            _status.Text = "请输入 25 位产品密钥。";

            _redeem = new LinkLabel();
            _redeem.Text = "打开 setup.office.com 兑换 →";
            _redeem.AutoSize = true;
            _redeem.Location = new Point(18, 154);
            _redeem.Visible = false;
            _redeem.LinkClicked += delegate { OpenSetupPage(); };

            Button cancel = new Button();
            cancel.Text = "取消";
            cancel.AutoSize = true;
            cancel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            cancel.Padding = new Padding(14, 3, 14, 3);
            cancel.Margin = new Padding(6, 0, 0, 0);
            cancel.DialogResult = DialogResult.Cancel;

            _ok = new Button();
            _ok.Text = "使用此密钥";
            _ok.AutoSize = true;
            _ok.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _ok.Padding = new Padding(14, 3, 14, 3);
            _ok.Margin = new Padding(6, 0, 0, 0);
            _ok.Enabled = false;
            _ok.Click += delegate { AcceptKey(); };

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            _buttons = buttons;
            buttons.Dock = DockStyle.Bottom;
            buttons.AutoSize = true;
            buttons.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Padding = new Padding(10, 8, 10, 8);
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(_ok);

            Controls.Add(_redeem);
            Controls.Add(_status);
            Controls.Add(_key);
            Controls.Add(label);
            Controls.Add(buttons);

            AcceptButton = _ok;
            CancelButton = cancel;

            try
            {
                Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                // Keep the default icon.
            }

            UpdateStatus();
            Load += delegate { ApplyDpiSizes(); };
        }

        private void ApplyDpiSizes()
        {
            float scale = DpiHelper.GetScale(this);
            if (scale <= 1.01f)
            {
                return;
            }
            int Scale(int value)
            {
                return (int)Math.Round(value * scale);
            }

            DpiHelper.ScaleControlMetrics(this, scale);
            ClientSize = new Size(Scale(560), Scale(252));
            _label.Location = new Point(Scale(16), Scale(16));
            _key.Location = new Point(Scale(18), Scale(42));
            _key.Width = ClientSize.Width - Scale(36);
            _status.Location = new Point(Scale(18), Scale(76));
            _status.Size = new Size(ClientSize.Width - Scale(36), Scale(74));
            _redeem.Location = new Point(Scale(18), Scale(154));
            _buttons.PerformLayout();
        }

        /// <summary>Uppercases, drops invalid characters and inserts dashes while typing.</summary>
        private void Reformat()
        {
            if (_formatting)
            {
                return;
            }
            _formatting = true;
            try
            {
                int caret = _key.SelectionStart;
                int newCaret;
                bool hadInvalid;
                bool hadOverflow;
                string formatted = ProductKeyFormat.Format(_key.Text, caret, out newCaret, out hadInvalid, out hadOverflow);
                if (formatted != _key.Text)
                {
                    _key.Text = formatted;
                    _key.SelectionStart = Math.Min(newCaret, formatted.Length);
                }
                UpdateStatus();
            }
            finally
            {
                _formatting = false;
            }
        }

        private void UpdateStatus()
        {
            KeyLookupResult match = QuickSetup.MatchKey(_key.Text);
            _match = null;
            _ok.Enabled = false;
            _redeem.Visible = false;

            if (string.IsNullOrWhiteSpace(_key.Text))
            {
                _status.ForeColor = Color.Gray;
                _status.Text = "请输入 25 位产品密钥。";
                return;
            }

            if (match.Status == KeyLookupStatus.InvalidFormat)
            {
                _status.ForeColor = Color.Firebrick;
                _status.Text = match.Message ?? "密钥格式不正确。";
                return;
            }

            if (match.Status == KeyLookupStatus.WindowsKey)
            {
                _status.ForeColor = Color.DarkOrange;
                _status.Text = match.Message;
                return;
            }

            if (match.Status == KeyLookupStatus.Unknown)
            {
                _status.ForeColor = Color.Firebrick;
                _status.Text = match.Message ?? "无法识别该密钥对应的版本。";
                return;
            }

            _match = match;
            _ok.Enabled = true;
            _status.ForeColor = Color.ForestGreen;
            if (match.AccountBound)
            {
                _status.Text = "识别为：" + match.ProductName + "（绑定型密钥）\r\n" +
                               "仍可继续安装；请到 setup.office.com 兑换并绑定账户，安装后登录激活。";
                _redeem.Visible = true;
            }
            else
            {
                _status.Text = "识别为：" + match.ProductName + "\r\n" +
                               "类型：" + (match.KeyType ?? "-") + "    部件号：" + (match.PartNumber ?? "-");
            }
        }

        private static void OpenSetupPage()
        {
            try
            {
                Process.Start(new ProcessStartInfo("https://setup.office.com") { UseShellExecute = true });
            }
            catch
            {
                MessageBox.Show("无法打开浏览器，请手动访问 https://setup.office.com",
                    "OfficeGO", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void AcceptKey()
        {
            if (_match == null)
            {
                return;
            }
            string canonical;
            string digits;
            if (ProductKeyFormat.Validate(_key.Text, out canonical, out digits) != null)
            {
                return;
            }
            ProductKey = canonical;
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
