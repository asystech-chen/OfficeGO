using System;
using System.Text.RegularExpressions;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Decides which build goes into the saved INI. Pinning the version keeps
    /// a downloaded source package valid: without it the installer resolves the
    /// newest online build at install time and may download again.
    /// </summary>
    public static class VersionPinning
    {
        private static readonly Regex BuildPattern =
            new Regex(@"^\d+\.\d+\.\d+\.\d+$");

        /// <summary>
        /// Resolves the Version value for a configuration.
        /// </summary>
        /// <param name="platform">Win7 / Win10Or11.</param>
        /// <param name="channelFfn">Channel FFN used for the live query.</param>
        /// <param name="autoUpdate">User chose to always use the newest build.</param>
        /// <param name="explicitVersion">Value typed by the user, if any.</param>
        /// <param name="liveLookup">Queries the newest build; may throw when offline.</param>
        /// <param name="warning">Set when the value could not be pinned cleanly.</param>
        public static string Resolve(
            string platform,
            string channelFfn,
            bool autoUpdate,
            string explicitVersion,
            Func<string, string> liveLookup,
            out string warning)
        {
            warning = null;

            if (autoUpdate)
            {
                return string.Empty;
            }

            string typed = (explicitVersion ?? string.Empty).Trim();
            if (IsBuild(typed))
            {
                return typed;
            }

            if (PlatformCatalog.NormalizePlatform(platform) == PlatformCatalog.PlatformWin7)
            {
                return PlatformCatalog.Win7FrozenBuild;
            }

            if (liveLookup != null)
            {
                try
                {
                    string live = liveLookup(channelFfn);
                    if (IsBuild(live))
                    {
                        return live.Trim();
                    }
                }
                catch
                {
                    // Offline or blocked; fall back to the bundled snapshot.
                }
            }

            string snapshot = PlatformCatalog.KnownLatestBuild(channelFfn);
            if (IsBuild(snapshot))
            {
                warning = "无法联网获取最新版本，已使用 " + PlatformCatalog.SnapshotDate +
                          " 的版本快照 " + snapshot + "。";
                return snapshot;
            }

            warning = "无法获取最新版本，Version 留空；离线安装时可能重新下载。";
            return string.Empty;
        }

        public static bool IsBuild(string value)
        {
            return !string.IsNullOrWhiteSpace(value) && BuildPattern.IsMatch(value.Trim());
        }
    }
}
