using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OfficeInstaller.Core
{
    /// <summary>Serializes an InstallConfig back to a full INI file.</summary>
    public static class IniWriter
    {
        public static string Build(InstallConfig cfg)
        {
            StringBuilder sb = new StringBuilder();

            sb.AppendLine("; OfficeGO 配置（由配置窗口生成）");
            sb.AppendLine();
            sb.AppendLine("[office]");
            sb.AppendLine("Product=" + cfg.Product);
            sb.AppendLine("SingleApps=" + string.Join(",", cfg.SingleApps.ToArray()));
            sb.AppendLine("Platform=" + cfg.Platform);
            sb.AppendLine("Channel=" + cfg.ChannelCanonical);
            sb.AppendLine("Arch=" + cfg.Arch);
            sb.AppendLine("Languages=" + string.Join(",", cfg.Languages.ToArray()));
            sb.AppendLine("Version=" + cfg.Version);
            sb.AppendLine("ExcludedApps=" + string.Join(",", cfg.ExcludedApps.ToArray()));
            sb.AppendLine("InstallVisio=" + Bool(cfg.InstallVisio));
            sb.AppendLine("VisioEdition=" + cfg.VisioEdition);
            sb.AppendLine("InstallProject=" + Bool(cfg.InstallProject));
            sb.AppendLine("ProjectEdition=" + cfg.ProjectEdition);
            sb.AppendLine();
            sb.AppendLine("[source]");
            sb.AppendLine("ScanPath=" + string.Join(";", cfg.ScanPaths.ToArray()));
            sb.AppendLine("SourcePath=" + cfg.SourcePath);
            sb.AppendLine("ScanDrives=" + Bool(cfg.ScanDrives));
            sb.AppendLine("Prefer=" + cfg.Prefer);
            sb.AppendLine("OfflineOnly=" + Bool(cfg.OfflineOnly));
            sb.AppendLine("DownloadMode=" + cfg.DownloadMode);
            sb.AppendLine("DownloadThenInstall=" + Bool(
                string.Equals(cfg.DownloadMode, "DownloadThenInstall", StringComparison.OrdinalIgnoreCase)));
            sb.AppendLine("DownloadOnly=" + Bool(
                string.Equals(cfg.DownloadMode, "DownloadOnly", StringComparison.OrdinalIgnoreCase)));
            sb.AppendLine("CachePath=" + cfg.CachePath);
            sb.AppendLine("KeepSource=" + Bool(cfg.KeepSource));
            sb.AppendLine("Threads=" + cfg.Threads);
            sb.AppendLine("MinSpeedKBps=" + cfg.MinSpeedKBps);
            sb.AppendLine("StallSeconds=" + cfg.StallSeconds);
            sb.AppendLine();
            sb.AppendLine("[install]");
            sb.AppendLine("ForceAppShutdown=" + Bool(cfg.ForceAppShutdown));
            sb.AppendLine("UpdatesEnabled=" + Bool(cfg.UpdatesEnabled));
            sb.AppendLine("ShowOfficeUI=" + Bool(cfg.ShowOfficeUI));
            sb.AppendLine("CreateDesktopShortcuts=" + Bool(cfg.CreateDesktopShortcuts));
            sb.AppendLine();
            sb.AppendLine("[activate]");
            sb.AppendLine("KmsEnabled=" + Bool(cfg.KmsEnabled));
            sb.AppendLine("KmsHost=" + cfg.KmsHost);
            sb.AppendLine("KmsPort=" + cfg.KmsPort);
            sb.AppendLine("; 勾选保存后，产品密钥以加密形式写入（防明文，仅此而已）");
            sb.AppendLine("SaveProductKey=" + Bool(cfg.SaveProductKey));
            if (cfg.SaveProductKey && !string.IsNullOrEmpty(cfg.ActivationProductKey))
            {
                sb.AppendLine("ProductKey=" + SecretProtector.Protect(cfg.ActivationProductKey));
            }
            else
            {
                sb.AppendLine("ProductKey=");
            }
            if (cfg.SaveProductKey && !string.IsNullOrEmpty(cfg.VisioProductKey))
            {
                sb.AppendLine("VisioProductKey=" + SecretProtector.Protect(cfg.VisioProductKey));
            }
            else
            {
                sb.AppendLine("VisioProductKey=");
            }
            if (cfg.SaveProductKey && !string.IsNullOrEmpty(cfg.ProjectProductKey))
            {
                sb.AppendLine("ProjectProductKey=" + SecretProtector.Protect(cfg.ProjectProductKey));
            }
            else
            {
                sb.AppendLine("ProjectProductKey=");
            }
            sb.AppendLine("FailOnActivationError=" + Bool(cfg.FailOnActivationError));
            sb.AppendLine();
            sb.AppendLine("[ui]");
            sb.AppendLine("Progress=" + Bool(cfg.ShowProgress));

            return sb.ToString();
        }

        public static void Save(InstallConfig cfg, string path)
        {
            string directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(directory))
            {
                Directory.CreateDirectory(directory);
            }
            File.WriteAllText(path, Build(cfg), new UTF8Encoding(false));
        }

        private static string Bool(bool value)
        {
            return value ? "True" : "False";
        }
    }
}
