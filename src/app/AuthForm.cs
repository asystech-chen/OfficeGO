using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeInstaller.Core;
using ToolAuth;

namespace OfficeInstaller
{
    /// <summary>The only visible window: TOTP verification.</summary>
    public sealed class AuthForm : Form
    {
        private readonly string _serverUrl;
        private readonly int _maxAttempts;
        private readonly Logger _log;

        private readonly TextBox _codeBox;
        private readonly Button _verifyButton;
        private readonly Label _statusLabel;

        private int _attemptsLeft;

        public AuthForm(string serverUrl, int maxAttempts, Logger log)
        {
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            _serverUrl = serverUrl;
            _maxAttempts = maxAttempts < 1 ? 1 : maxAttempts;
            _attemptsLeft = _maxAttempts;
            _log = log;

            Text = "Office 安装器 - 验证";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = true;
            ClientSize = new Size(340, 150);
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);

            Label prompt = new Label();
            prompt.Text = "请输入 6 位验证码：";
            prompt.Location = new Point(20, 22);
            prompt.AutoSize = true;
            Controls.Add(prompt);

            _codeBox = new TextBox();
            _codeBox.Location = new Point(20, 52);
            _codeBox.Width = 210;
            _codeBox.MaxLength = 6;
            _codeBox.Font = new Font("Consolas", 14F, FontStyle.Regular);
            _codeBox.KeyPress += OnCodeKeyPress;
            Controls.Add(_codeBox);

            _verifyButton = new Button();
            _verifyButton.Text = "验证";
            _verifyButton.Location = new Point(245, 50);
            _verifyButton.Width = 75;
            _verifyButton.Height = 30;
            _verifyButton.Click += OnVerifyClick;
            Controls.Add(_verifyButton);

            _statusLabel = new Label();
            _statusLabel.Location = new Point(20, 95);
            _statusLabel.Width = 300;
            _statusLabel.Height = 40;
            _statusLabel.ForeColor = Color.Firebrick;
            Controls.Add(_statusLabel);

            Button cancelButton = new Button();
            cancelButton.Text = "取消";
            cancelButton.DialogResult = DialogResult.Cancel;
            cancelButton.Location = new Point(245, 120);
            cancelButton.Width = 75;
            cancelButton.Height = 24;
            Controls.Add(cancelButton);

            AcceptButton = _verifyButton;
            CancelButton = cancelButton;

            try
            {
                this.Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            }
            catch
            {
                // Keep the default icon if extraction fails.
            }

            Shown += OnShown;
        }

        private void OnShown(object sender, EventArgs e)
        {
            _codeBox.Focus();
        }

        private void OnCodeKeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar))
            {
                e.Handled = true;
            }
        }

        private async void OnVerifyClick(object sender, EventArgs e)
        {
            string code = _codeBox.Text.Trim();
            if (code.Length != 6)
            {
                _statusLabel.Text = "请输入 6 位数字验证码";
                return;
            }

            SetBusy(true);
            _statusLabel.Text = "正在验证...";

            try
            {
                ToolAuthOptions options = new ToolAuthOptions();
                options.ServerUrl = _serverUrl;
                options.TimeoutSeconds = 15.0;

                ToolAuthResult result = await ToolAuthClient.VerifyAsync(code, options);
                if (result.Ok)
                {
                    _log.Info("鉴权通过");
                    DialogResult = DialogResult.OK;
                    Close();
                    return;
                }

                _log.Warn("鉴权失败: " + result.Reason + " | " + result.Message);
                _attemptsLeft--;
                if (_attemptsLeft <= 0)
                {
                    _log.Error("鉴权次数用尽");
                    DialogResult = DialogResult.Cancel;
                    Close();
                    return;
                }

                _statusLabel.Text = "验证失败（" + result.Reason + "），还剩 " + _attemptsLeft + " 次";
                _codeBox.SelectAll();
                _codeBox.Focus();
            }
            catch (Exception ex)
            {
                _log.Error("鉴权异常", ex);
                _attemptsLeft--;
                if (_attemptsLeft <= 0)
                {
                    DialogResult = DialogResult.Cancel;
                    Close();
                    return;
                }
                _statusLabel.Text = "网络错误，还剩 " + _attemptsLeft + " 次";
            }
            finally
            {
                if (!IsDisposed)
                {
                    SetBusy(false);
                }
            }
        }

        private void SetBusy(bool busy)
        {
            _verifyButton.Enabled = !busy;
            _codeBox.Enabled = !busy;
            UseWaitCursor = busy;
        }
    }
}
