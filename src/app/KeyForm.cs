using System;
using System.Drawing;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>
    /// Small dialog that asks for a product key and recognizes it offline.
    /// Only public KMS client keys can be resolved; retail and MAK keys are
    /// unique and cannot be mapped to a product without contacting Microsoft.
    /// </summary>
    public sealed class KeyForm : Form
    {
        private readonly TextBox _key;
        private readonly CheckBox _show;
        private readonly Label _status;
        private readonly Button _ok;
        private KeyLookupResult _match;

        public string ProductKey { get; private set; }
        public KeyLookupResult Match { get { return _match; } }

        public KeyForm()
        {
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;

            Text = "我有密钥";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(520, 190);
            Font = new Font("Microsoft YaHei UI", 9F);

            Label label = new Label();
            label.Text = "请粘贴你的 Office 产品密钥：";
            label.AutoSize = true;
            label.Location = new Point(16, 16);

            _key = new TextBox();
            _key.Location = new Point(18, 42);
            _key.Width = 484;
            _key.PasswordChar = '●';
            _key.Font = new Font("Consolas", 10.5F, FontStyle.Regular);
            _key.TextChanged += delegate { UpdateStatus(); };

            _show = new CheckBox();
            _show.Text = "显示";
            _show.AutoSize = true;
            _show.Location = new Point(18, 74);
            _show.CheckedChanged += delegate
            {
                _key.PasswordChar = _show.Checked ? '\0' : '●';
            };

            _status = new Label();
            _status.Location = new Point(18, 100);
            _status.Size = new Size(484, 42);
            _status.Text = "请输入 25 位产品密钥。";

            Button cancel = new Button();
            cancel.Text = "取消";
            cancel.Width = 90;
            cancel.Height = 28;
            cancel.DialogResult = DialogResult.Cancel;

            _ok = new Button();
            _ok.Text = "使用此密钥";
            _ok.Width = 110;
            _ok.Height = 28;
            _ok.Enabled = false;
            _ok.Click += delegate { AcceptKey(); };

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Bottom;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.Height = 46;
            buttons.Padding = new Padding(10, 8, 10, 8);
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(_ok);

            Controls.Add(_status);
            Controls.Add(_key);
            Controls.Add(label);
            Controls.Add(_show);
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
        }

        private void UpdateStatus()
        {
            KeyLookupResult match = QuickSetup.MatchKey(_key.Text);
            _match = null;
            _ok.Enabled = false;

            if (string.IsNullOrWhiteSpace(_key.Text))
            {
                _status.ForeColor = Color.Gray;
                _status.Text = "请输入 25 位产品密钥。";
                return;
            }

            if (match.Status == KeyLookupStatus.InvalidFormat)
            {
                _status.ForeColor = Color.Firebrick;
                _status.Text = "格式不正确：应为 5 组、每组 5 位，例如 XXXXX-XXXXX-XXXXX-XXXXX-XXXXX。";
                return;
            }

            if (match.Status == KeyLookupStatus.Unknown)
            {
                _status.ForeColor = Color.Firebrick;
                _status.Text = "无法识别该密钥对应的版本，无法自动选择。\r\n" +
                               "零售版和 MAK 密钥不包含可离线解析的版本信息，请取消后手动选择。";
                return;
            }

            _match = match;
            _ok.Enabled = true;
            _status.ForeColor = Color.ForestGreen;
            _status.Text = "识别为：" + match.ProductName + "（" + match.ProductId + "）";
        }

        private void AcceptKey()
        {
            if (_match == null)
            {
                return;
            }
            ProductKey = _key.Text.Trim();
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
