using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    public sealed partial class ConfigForm
    {
        /// <summary>
        /// Downloads the full Click-to-Run package for the current selection
        /// so the current directory can be copied to another machine.
        /// </summary>
        private void PredownloadPackage()
        {
            InstallConfig config = BuildConfig();
            RunPinVersion(config);
            if (!VersionPinning.IsBuild(config.Version))
            {
                MessageBox.Show(this, "无法确定版本号，请先在版本框手动填写版本。", "预下载离线包",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string root = config.ResolveDownloadRoot();
            string languages = string.Join("、", config.Languages.ToArray());
            DialogResult answer = MessageBox.Show(this,
                "将下载完整离线包：\r\n\r\n版本：" + config.Version +
                "\r\n语言：" + languages +
                "\r\n下载到：" + root +
                "\r\n\r\n现在开始下载吗？",
                "预下载离线包", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (answer != DialogResult.Yes)
            {
                return;
            }

            try
            {
                C2RSource source = RunPackageDownload(config, config.Version);
                List<string> missing = new List<string>();
                if (!SourceScanner.IsComplete(source, missing))
                {
                    MessageBox.Show(this,
                        "下载完成但离线包不完整：\r\n" + string.Join("\r\n", missing.ToArray()),
                        "预下载离线包", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                _packageVersion = config.Version;
                _packagePlatform = config.Platform;
                _packageArch = config.Arch;
                _packageChannelFfn = config.ChannelFfn;
                _packageLanguages = CurrentLanguagesToken();
                _packageRoot = root;
                _packageDetected = false;

                _settingVersion = true;
                try
                {
                    _version.Text = config.Version;
                    _versionFromIni = true;
                }
                finally
                {
                    _settingVersion = false;
                }
                UpdatePackageState();

                DialogResult open = MessageBox.Show(this,
                    "离线包已下载完成。\r\n\r\n目录：" + root +
                    "\r\n\r\n整个文件夹可直接拷贝到其他电脑离线安装。是否打开文件夹？",
                    "预下载完成", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (open == DialogResult.Yes)
                {
                    OpenFolder(root);
                }
            }
            catch (OperationCanceledException)
            {
                _versionStatus.Text = "下载已取消";
                _versionStatus.ForeColor = Color.Gray;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "下载失败：" + ex.Message, "预下载离线包",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private C2RSource RunPackageDownload(InstallConfig config, string version)
        {
            CancellationTokenSource cts = new CancellationTokenSource();
            ProgressForm form = new ProgressForm(version, cts);
            try
            {
                C2RSource result = null;
                Exception error = null;
                Task task = null;

                form.Shown += delegate
                {
                    task = Task.Run(delegate
                    {
                        try
                        {
                            result = C2RDownloader.Ensure(
                                config, version, _log, form.Report, cts.Token);
                        }
                        catch (Exception ex)
                        {
                            error = ex;
                        }
                        finally
                        {
                            form.MarkCompleted();
                            try
                            {
                                if (form.IsHandleCreated && !form.IsDisposed)
                                {
                                    form.BeginInvoke(new Action(form.Close));
                                }
                            }
                            catch
                            {
                                // Form already gone.
                            }
                        }
                    });
                };

                form.ShowDialog(this);
                if (form.Cancelled)
                {
                    throw new OperationCanceledException();
                }
                if (task != null)
                {
                    try { task.Wait(); } catch { }
                }
                _log.Info("预下载任务结束");
                if (error != null)
                {
                    ExceptionDispatchInfo.Capture(error).Throw();
                }
                return result;
            }
            finally
            {
                if (!form.Cancelled)
                {
                    cts.Dispose();
                }
                form.Dispose();
            }
        }

        private bool ArchMatches(string packageArch)
        {
            string current = CurrentArch();
            if (string.Equals(current, "both", StringComparison.OrdinalIgnoreCase))
            {
                return string.Equals(packageArch, "x64", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(packageArch, "x86", StringComparison.OrdinalIgnoreCase);
            }
            return string.Equals(current, packageArch, StringComparison.OrdinalIgnoreCase);
        }

        private bool PackageSelectionMatches()
        {
            if (!ArchMatches(_packageArch) ||
                !string.Equals(CurrentLanguagesToken(), _packageLanguages, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            // A package found on disk does not carry the platform/channel it
            // was downloaded from; only compare what the files can prove.
            if (_packageDetected)
            {
                return true;
            }

            return string.Equals(SelectedPlatform(), _packagePlatform, StringComparison.OrdinalIgnoreCase)
                && string.Equals(CurrentChannelFfn(), _packageChannelFfn, StringComparison.OrdinalIgnoreCase);
        }

        private void UpdatePackageState()
        {
            if (IsDisposed)
            {
                return;
            }

            if (string.IsNullOrEmpty(_packageVersion))
            {
                if (_downloadLatest != null)
                {
                    _downloadLatest.Visible = false;
                }
                if (_versionFromIni || _versionEdited)
                {
                    _versionStatus.Text = "手动指定";
                    _versionStatus.ForeColor = Color.DimGray;
                }
                else if (string.IsNullOrWhiteSpace(_version.Text))
                {
                    _versionStatus.Text = string.Empty;
                    _versionStatus.ForeColor = Color.Gray;
                }
                return;
            }

            if (_downloadLatest != null)
            {
                bool canUpdate = !_versionEdited
                    && !string.IsNullOrEmpty(_latestVersion)
                    && SourceScanner.CompareVersions(_latestVersion, _packageVersion) > 0
                    && PackageSelectionMatches();
                _downloadLatest.Visible = canUpdate;
                if (canUpdate)
                {
                    _downloadLatest.Text = "下载最新版 " + _latestVersion;
                }
            }

            string prefix = _packageDetected ? "已检测到离线包 " : "已下载 ";

            if (!PackageSelectionMatches())
            {
                _versionStatus.Text = prefix + _packageVersion + "（选择已变更，需重新预下载）";
                _versionStatus.ForeColor = Color.DarkOrange;
                return;
            }

            string typed = _version.Text == null ? string.Empty : _version.Text.Trim();
            if (!string.IsNullOrEmpty(typed) &&
                !string.Equals(typed, _packageVersion, StringComparison.OrdinalIgnoreCase))
            {
                _versionStatus.Text = "离线包 " + _packageVersion + "（与当前版本不一致）";
                _versionStatus.ForeColor = Color.DarkOrange;
                return;
            }

            if (!string.IsNullOrEmpty(_latestVersion))
            {
                int compare = SourceScanner.CompareVersions(_latestVersion, _packageVersion);
                if (compare > 0)
                {
                    _versionStatus.Text = prefix + _packageVersion + "，最新 " + _latestVersion;
                    _versionStatus.ForeColor = Color.DarkOrange;
                }
                else
                {
                    _versionStatus.Text = prefix + _packageVersion + "（最新）";
                    _versionStatus.ForeColor = Color.ForestGreen;
                }
                return;
            }

            _versionStatus.Text = prefix + _packageVersion;
            _versionStatus.ForeColor = Color.ForestGreen;
        }

        private static void OpenFolder(string path)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo("explorer.exe", "\"" + path + "\"");
                info.UseShellExecute = true;
                Process.Start(info);
            }
            catch
            {
                // Opening Explorer is best-effort.
            }
        }

        /// <summary>
        /// Warns when the saved configuration no longer matches the package in
        /// the current directory, or would only download without installing.
        /// </summary>
        private bool ConfirmPackageUsage(InstallConfig config)
        {
            if (string.IsNullOrEmpty(_packageVersion) || string.IsNullOrEmpty(_packageRoot))
            {
                return true;
            }

            bool matches = string.Equals(config.Version, _packageVersion, StringComparison.OrdinalIgnoreCase)
                && PackageSelectionMatches();

            if (!matches)
            {
                DialogResult answer = MessageBox.Show(this,
                    "当前选择与已下载的离线包不一致。\r\n\r\n已下载：" + _packageVersion + "，" +
                    _packageArch + "，" + _packageLanguages + "\r\n" +
                    "当前选择：" + config.Version + "，" + config.Arch + "，" +
                    CurrentLanguagesToken() + "\r\n\r\n继续保存后，本次下载的离线包将无法使用。是否继续？",
                    "离线包不一致", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (answer != DialogResult.Yes)
                {
                    return false;
                }
            }

            if (string.Equals(config.DownloadMode, "DownloadOnly", StringComparison.OrdinalIgnoreCase))
            {
                DialogResult answer = MessageBox.Show(this,
                    "当前下载模式是「仅下载，不安装」。\r\n\r\n" +
                    "拷到其他电脑后只会下载、不会安装。是否改为「自动（离线优先）」？",
                    "下载模式", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (answer == DialogResult.Yes)
                {
                    SelectChoice(_downloadMode, "Auto", "Auto");
                    config.DownloadMode = "Auto";
                }
            }

            return true;
        }
    }
}
