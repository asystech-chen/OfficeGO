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
        private string CurrentArch()
        {
            return ChoiceValue(_arch, "x64");
        }

        private List<string> CurrentLanguages()
        {
            List<string> codes = new List<string>();
            LanguageEntry primary = _language.SelectedItem as LanguageEntry;
            if (primary != null)
            {
                codes.Add(primary.Code);
            }
            foreach (object item in _extraLanguages.CheckedItems)
            {
                LanguageEntry extra = item as LanguageEntry;
                if (extra != null && !ContainsIgnoreCase(codes, extra.Code))
                {
                    codes.Add(extra.Code);
                }
            }
            codes.Sort(StringComparer.OrdinalIgnoreCase);
            return codes;
        }

        private string CurrentLanguagesToken()
        {
            return string.Join(",", CurrentLanguages().ToArray());
        }

        /// <summary>
        /// Looks for a complete package in the executable/current directory and
        /// surfaces it in the version row. Runs in the background because the
        /// scan touches the file system.
        /// </summary>
        private void StartPackageScan()
        {
            List<string> languages = CurrentLanguages();
            if (languages.Count == 0)
            {
                return;
            }

            int seq = ++_packageScanSeq;
            InstallConfig snapshot = _source.Clone();
            snapshot.ScanDrives = false;
            snapshot.SourcePath = string.Empty;
            snapshot.ScanPaths = new List<string>();
            snapshot.Arch = CurrentArch();
            snapshot.Languages = languages;

            Task.Run(delegate
            {
                List<C2RSource> found = null;
                try
                {
                    found = SourceScanner.Scan(snapshot, Logger.Disabled());
                }
                catch
                {
                    // Scanning is best effort; a failure only hides the hint.
                }

                try
                {
                    if (IsDisposed || !IsHandleCreated)
                    {
                        return;
                    }
                    BeginInvoke(new Action(delegate
                    {
                        if (seq != _packageScanSeq || IsDisposed)
                        {
                            return;
                        }
                        ApplyPackageScan(found);
                    }));
                }
                catch (InvalidOperationException)
                {
                    // Form is closing.
                }
            });
        }

        private void ApplyPackageScan(List<C2RSource> found)
        {
            if (found == null || found.Count == 0)
            {
                if (_packageDetected)
                {
                    _packageDetected = false;
                    _packageVersion = null;
                    _packagePlatform = null;
                    _packageArch = null;
                    _packageChannelFfn = null;
                    _packageLanguages = null;
                    _packageRoot = null;
                    if (_packageTip != null)
                    {
                        _packageTip.SetToolTip(_versionStatus, string.Empty);
                    }
                }
                UpdatePackageState();
                StartVersionLookup();
                return;
            }

            C2RSource best = null;
            foreach (C2RSource candidate in found)
            {
                if (best == null || SourceScanner.CompareVersions(candidate.Version, best.Version) > 0)
                {
                    best = candidate;
                }
            }

            _packageDetected = true;
            _packageVersion = best.Version;
            _packageRoot = best.RootPath;
            _packageArch = best.Arch;
            _packageLanguages = string.Join(",", best.Languages.ToArray());
            _packagePlatform = SelectedPlatform();
            _packageChannelFfn = CurrentChannelFfn();
            if (_packageTip != null)
            {
                _packageTip.SetToolTip(_versionStatus, best.RootPath);
            }

            // Fill the box only when the user has not pinned/typed a version.
            if (string.IsNullOrWhiteSpace(_version.Text) && !_versionFromIni && !_versionEdited)
            {
                _settingVersion = true;
                try
                {
                    _version.Text = best.Version;
                }
                finally
                {
                    _settingVersion = false;
                }
            }

            UpdatePackageState();
        }

        private void DownloadLatestPackage()
        {
            if (string.IsNullOrEmpty(_latestVersion))
            {
                return;
            }
            _settingVersion = true;
            try
            {
                _version.Text = _latestVersion;
            }
            finally
            {
                _settingVersion = false;
            }
            _versionEdited = false;
            PredownloadPackage();
        }

        private static bool ContainsIgnoreCase(List<string> list, string value)
        {
            foreach (string item in list)
            {
                if (string.Equals(item, value, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }
    }
}
