using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    public sealed partial class ConfigForm
    {
        private void RunUninstallFromTab(bool clean)
        {
            string info = OfficeUninstaller.DescribeInstalled();
            bool runAll = _uninstallAllCheck != null && _uninstallAllCheck.Checked;
            string title = runAll ? "卸载全部 Office" : (clean ? "强力卸载并清理残留" : "卸载当前安装的 Office");
            string prompt;
            if (runAll)
            {
                prompt = "已勾选「卸载全部 Office」，将执行 OfficeScrubber 的 Scrub ALL 流程：" +
                    "卸载检测到的 Office 版本，在 Windows 7+ 上强制清理 C2R / Office 2016 MSI，并清理许可证和残留。" +
                    "\r\n\r\n检测到：\r\n" + info + "\r\n\r\n继续吗？";
            }
            else
            {
                prompt = clean
                    ? "将卸载当前安装的 Office，并彻底清理残留注册表、缓存和激活信息。\r\n\r\n检测到：\r\n" + info + "\r\n\r\n继续吗？"
                    : "将卸载当前安装的 Office（保留个人设置和激活残留）。\r\n\r\n检测到：\r\n" + info + "\r\n\r\n继续吗？";
            }
            if (MessageBox.Show(this, prompt, title, MessageBoxButtons.YesNo,
                    (clean || runAll) ? MessageBoxIcon.Warning : MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }

            OfficeUninstaller.Result result = null;
            using (Form wait = CreateUninstallWaitForm(runAll
                ? "正在执行 OfficeScrubber ALL 流程，请稍候…"
                : (clean ? "正在彻底卸载 Office，请稍候…" : "正在卸载 Office，请稍候…")))
            {
                Task task = Task.Factory.StartNew(delegate
                {
                    result = runAll
                        ? OfficeUninstaller.RunAllScrub(_log)
                        : OfficeUninstaller.Run(clean, _log);
                });
                Timer timer = new Timer();
                timer.Interval = 200;
                timer.Tick += delegate
                {
                    if (task.IsCompleted)
                    {
                        timer.Stop();
                        wait.DialogResult = DialogResult.OK;
                        wait.Close();
                    }
                };
                timer.Start();
                wait.ShowDialog(this);
                timer.Stop();
                timer.Dispose();
                try { task.Wait(); } catch { }
            }

            string message = result == null
                ? "卸载操作未返回结果。"
                : result.Message;
            MessageBox.Show(this, message, "卸载 Office", MessageBoxButtons.OK,
                result != null && result.Success ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            if (_uninstallInfo != null)
            {
                _uninstallInfo.Text = OfficeUninstaller.DescribeInstalled();
            }
        }

        private Form CreateUninstallWaitForm(string message)
        {
            Form wait = new Form();
            wait.Text = "卸载 Office";
            wait.FormBorderStyle = FormBorderStyle.FixedDialog;
            wait.StartPosition = FormStartPosition.CenterParent;
            wait.MaximizeBox = false;
            wait.MinimizeBox = false;
            wait.ShowInTaskbar = false;
            wait.ControlBox = false;
            wait.AutoScaleMode = AutoScaleMode.Dpi;
            wait.ClientSize = new Size(420, 110);
            wait.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);

            Label label = new Label();
            label.Text = message;
            label.AutoSize = false;
            label.Dock = DockStyle.Top;
            label.Height = 44;
            label.TextAlign = ContentAlignment.MiddleCenter;

            ProgressBar bar = new ProgressBar();
            bar.Style = ProgressBarStyle.Marquee;
            bar.MarqueeAnimationSpeed = 30;
            bar.Dock = DockStyle.Fill;

            Panel body = new Panel();
            body.Dock = DockStyle.Fill;
            body.Padding = new Padding(16, 0, 16, 14);
            body.Controls.Add(bar);
            wait.Controls.Add(body);
            wait.Controls.Add(label);
            return wait;
        }
    }
}
