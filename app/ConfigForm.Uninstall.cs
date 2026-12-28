using System;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    public sealed partial class ConfigForm
    {
        private void UninstallOfficeFromUi()
        {
            string info = OfficeUninstaller.DescribeInstalled();
            DialogResult answer = MessageBox.Show(this,
                "当前检测到：\r\n" + info + "\r\n\r\n" +
                "要如何卸载 Office？\r\n\r\n" +
                "「是」：正常卸载（推荐）\r\n" +
                "「否」：彻底卸载（卸载后清理残留注册表、缓存和激活信息）\r\n" +
                "「取消」：不做任何操作",
                "卸载 Office", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Cancel)
            {
                return;
            }
            bool clean = answer == DialogResult.No;

            OfficeUninstaller.Result result = null;
            using (Form wait = CreateUninstallWaitForm(clean))
            {
                Task task = Task.Factory.StartNew(delegate
                {
                    result = OfficeUninstaller.Run(clean, _log);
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
        }

        private Form CreateUninstallWaitForm(bool clean)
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
            wait.ClientSize = new Size(380, 110);
            wait.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);

            Label label = new Label();
            label.Text = clean ? "正在彻底卸载 Office，请稍候…" : "正在卸载 Office，请稍候…";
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
