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
        /// Background lookup; the window must stay responsive and must not
        /// show a modal warning when the machine is offline.
        /// </summary>
        private void StartVersionLookup()
        {
            if (_versionEdited || _versionFromIni)
            {
                return;
            }
            if (SelectedPlatform() == PlatformCatalog.PlatformWin7)
            {
                _versionStatus.Text = "Windows 7 固定使用 " + PlatformCatalog.Win7FrozenBuild;
                _versionStatus.ForeColor = Color.Gray;
                return;
            }

            string ffn = CurrentChannelFfn();
            _versionStatus.Text = "正在获取最新版本…";
            _versionStatus.ForeColor = Color.Gray;

            Task.Run(delegate
            {
                string latest = null;
                try
                {
                    latest = C2RVersion.GetLatestBuild(ffn, _log, 10);
                }
                catch
                {
                    // Offline or blocked: snapshot is used below.
                }

                try
                {
                    if (IsDisposed || !IsHandleCreated)
                    {
                        return;
                    }
                    BeginInvoke(new Action(delegate
                    {
                        if (_versionEdited || !string.Equals(CurrentChannelFfn(), ffn, StringComparison.OrdinalIgnoreCase))
                        {
                            return;
                        }
                        if (!string.IsNullOrEmpty(_packageVersion))
                        {
                            if (VersionPinning.IsBuild(latest))
                            {
                                _latestVersion = latest;
                                _latestVersionChannel = ffn;
                            }
                            UpdatePackageState();
                            return;
                        }
                        if (VersionPinning.IsBuild(latest))
                        {
                            _latestVersion = latest;
                            _latestVersionChannel = ffn;
                            _versionStatus.Text = "已获取 " + latest;
                            _versionStatus.ForeColor = Color.ForestGreen;
                        }
                        else
                        {
                            _latestVersion = null;
                            _latestVersionChannel = ffn;
                            _versionStatus.Text = "离线，将使用快照 " + SnapshotVersionFor(ffn);
                            _versionStatus.ForeColor = Color.Gray;
                        }
                    }));
                }
                catch
                {
                    // Form may be closing.
                }
            });
        }

        /// <summary>
        /// Pins the build that the saved INI should use. Without this the
        /// installer resolves the newest online build later and may download
        /// the source package again.
        /// </summary>
        private void RunPinVersion(InstallConfig config)
        {
            Cursor previous = Cursor;
            Cursor = Cursors.WaitCursor;
            try
            {
                PinVersion(config);
            }
            finally
            {
                Cursor = previous;
            }
        }

        private void PinVersion(InstallConfig config)
        {
            string explicitVersion = (_versionEdited || _versionFromIni)
                ? _version.Text.Trim()
                : string.Empty;
            if (VersionPinning.IsBuild(explicitVersion))
            {
                config.Version = explicitVersion;
                return;
            }
            if (!string.IsNullOrEmpty(_packageVersion) &&
                string.Equals(SelectedPlatform(), _packagePlatform, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(CurrentChannelFfn(), _packageChannelFfn, StringComparison.OrdinalIgnoreCase))
            {
                config.Version = _packageVersion;
                return;
            }
            if (SelectedPlatform() == PlatformCatalog.PlatformWin7)
            {
                config.Version = PlatformCatalog.Win7FrozenBuild;
                return;
            }

            if (VersionPinning.IsBuild(_latestVersion) &&
                string.Equals(_latestVersionChannel, config.ChannelFfn, StringComparison.OrdinalIgnoreCase))
            {
                config.Version = _latestVersion;
                return;
            }

            // No live result yet: use the bundled snapshot silently. Offline
            // must not produce a modal warning or block saving.
            string warning;
            config.Version = VersionPinning.Resolve(
                config.Platform,
                config.ChannelFfn,
                false,
                string.Empty,
                null,
                out warning);
        }
    }
}
