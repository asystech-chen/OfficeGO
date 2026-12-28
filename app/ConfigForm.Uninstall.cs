using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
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
            string title = runAll ? "清理所有版本的 Office" : (clean ? "强力卸载并清理残留" : "卸载当前安装的 Office");
            string prompt;
            if (runAll)
            {
                prompt = "已勾选「清理所有版本的 Office」，将执行 AIO 全量清理流程：" +
                    "清理 C2R、MSI 版 Office（2000/XP/2003/2007/2010/2013/2016）、UWP Store 版、许可证和相关残留。" +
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

            string logPath = CreateUninstallLogPath();
            Logger uninstallLog = _log;
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(logPath));
                uninstallLog = Logger.Create(true, logPath, LogLevel.Info);
            }
            catch
            {
                uninstallLog = _log;
            }

            string header = runAll ? "正在清理所有版本的 Office" :
                (clean ? "正在彻底卸载 Office" : "正在卸载 Office");
            OfficeUninstaller.Result result = null;
            using (UninstallProgressForm wait = new UninstallProgressForm(header))
            {
                Action<UninstallProgressUpdate> onProgress = delegate(UninstallProgressUpdate update)
                {
                    try
                    {
                        if (!wait.IsDisposed && wait.IsHandleCreated)
                        {
                            wait.BeginInvoke(new Action(delegate
                            {
                                if (!wait.IsDisposed)
                                {
                                    wait.ApplyUpdate(update);
                                }
                            }));
                        }
                    }
                    catch
                    {
                        // Ignore UI dispatch failures during closing.
                    }
                };
                Task task = Task.Factory.StartNew(delegate
                {
                    result = runAll
                        ? OfficeUninstaller.RunAllScrub(uninstallLog, onProgress)
                        : OfficeUninstaller.Run(clean, uninstallLog, onProgress);
                });
                Timer timer = new Timer();
                timer.Interval = 200;
                timer.Tick += delegate
                {
                    if (task.IsCompleted)
                    {
                        timer.Stop();
                        wait.AllowCloseNow();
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
            bool hasLog = !string.IsNullOrEmpty(logPath) && File.Exists(logPath);
            if (hasLog)
            {
                message += "\r\n\r\n日志：" + logPath;
            }
            DialogResult answer = MessageBox.Show(this,
                message + (hasLog ? "\r\n\r\n是否打开卸载日志？" : string.Empty),
                "卸载 Office", hasLog ? MessageBoxButtons.YesNo : MessageBoxButtons.OK,
                result != null && result.Success ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            if (hasLog && answer == DialogResult.Yes)
            {
                try
                {
                    Process.Start("notepad.exe", "\"" + logPath + "\"");
                }
                catch { }
            }
            if (_uninstallInfo != null)
            {
                _uninstallInfo.Text = OfficeUninstaller.DescribeInstalled();
            }
        }

        private static string CreateUninstallLogPath()
        {
            string dir = Paths.LogDirectory;
            string name = "uninstall-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".log";
            try
            {
                Directory.CreateDirectory(dir);
            }
            catch
            {
                dir = Path.GetTempPath();
            }
            return Path.Combine(dir, name);
        }
    }
}
