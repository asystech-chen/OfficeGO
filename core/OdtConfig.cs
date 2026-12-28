using System;
using System.Collections.Generic;
using System.Text;
using System.Xml;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Builds an Office Deployment Tool (ODT) configuration.xml from the
    /// current InstallConfig. OfficeGO-only settings that ODT cannot express
    /// are reported through <paramref name="unsupported"/>.
    /// </summary>
    public static class OdtConfig
    {
        private static readonly Dictionary<string, string> ChannelMap =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "Current", "Current" },
                { "MonthlyEnterprise", "MonthlyEnterprise" },
                { "SemiAnnual", "SemiAnnual" },
                { "SemiAnnualPreview", "SemiAnnualPreview" },
                { "MonthlyPreview", "CurrentPreview" },
                { "Beta", "BetaChannel" },
                { "PerpetualVL2019", "PerpetualVL2019" },
                { "PerpetualVL2021", "PerpetualVL2021" },
                { "PerpetualVL2024", "PerpetualVL2024" }
            };

        private static readonly Dictionary<string, string> ExcludeAppMap =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "Access", "Access" },
                { "Excel", "Excel" },
                { "Groove", "Groove" },
                { "Lync", "Lync" },
                { "OneDrive", "OneDrive" },
                { "OneNote", "OneNote" },
                { "Outlook", "Outlook" },
                { "PowerPoint", "PowerPoint" },
                { "Publisher", "Publisher" },
                { "Teams", "Teams" },
                { "Word", "Word" }
            };

        public static string Build(InstallConfig cfg, out List<string> unsupported)
        {
            unsupported = new List<string>();
            if (cfg == null)
            {
                throw new ArgumentNullException("cfg");
            }

            string edition;
            if (string.Equals(cfg.Arch, "x86", StringComparison.OrdinalIgnoreCase))
            {
                edition = "32";
            }
            else if (string.Equals(cfg.Arch, "arm64", StringComparison.OrdinalIgnoreCase))
            {
                edition = "64";
                unsupported.Add("架构 ARM64：ODT 只接受 32/64，已按 64 位导出（ARM 设备会自动使用 ARM 优化组件）");
            }
            else if (string.Equals(cfg.Arch, "both", StringComparison.OrdinalIgnoreCase))
            {
                edition = string.Equals(cfg.InstallArch, "x86", StringComparison.OrdinalIgnoreCase) ? "32" : "64";
                unsupported.Add("架构 x86+x64：一份 ODT 配置只能指定一种架构，已按本机安装架构 " +
                                cfg.InstallArch + " 导出");
            }
            else
            {
                edition = "64";
            }

            string channel;
            if (!ChannelMap.TryGetValue(cfg.ChannelCanonical ?? cfg.Channel ?? string.Empty, out channel))
            {
                channel = "Current";
                unsupported.Add("通道 " + (cfg.ChannelCanonical ?? cfg.Channel) +
                                "：不在 ODT 标准通道列表中，已按 Current 导出");
            }

            if (string.Equals(cfg.Platform, PlatformCatalog.PlatformWin7, StringComparison.OrdinalIgnoreCase))
            {
                unsupported.Add("目标平台 Windows 7：ODT 配置没有平台字段，已保留固定版本和通道");
            }

            List<string> productIds = cfg.ResolveProductIds();
            if (productIds.Count == 0)
            {
                unsupported.Add("没有解析到可导出的产品 ID");
            }

            bool single = ProductCatalog.IsSingle(cfg.Product);
            List<string> excluded = new List<string>();
            if (!single && cfg.ExcludedApps != null)
            {
                foreach (string app in cfg.ExcludedApps)
                {
                    string mapped;
                    if (!string.IsNullOrWhiteSpace(app) &&
                        ExcludeAppMap.TryGetValue(app.Trim(), out mapped))
                    {
                        excluded.Add(mapped);
                    }
                    else if (!string.IsNullOrWhiteSpace(app))
                    {
                        unsupported.Add("排除组件 " + app + "：无法映射到 ODT ExcludeApp");
                    }
                }
            }

            if (cfg.Languages != null && cfg.Languages.Count > 1)
            {
                unsupported.Add("附加语言（仅文本工具）：ODT 会把它们当作完整语言安装，无法标记为仅校对");
            }

            if (cfg.KmsEnabled &&
                ((!string.IsNullOrEmpty(cfg.KmsHost) && cfg.KmsHost.Trim().Length > 0) ||
                 (cfg.ProductKeys != null && cfg.ProductKeys.Count > 0)))
            {
                unsupported.Add("激活设置（KMS 主机 / 产品密钥 / 自动激活）：ODT 配置不包含这些信息，安装后需另行激活");
            }

            if (!string.Equals(cfg.DownloadMode, "Auto", StringComparison.OrdinalIgnoreCase))
            {
                unsupported.Add("下载模式 " + cfg.DownloadMode + "：ODT 配置不包含下载模式");
            }
            if (cfg.Threads != 8 || cfg.MinSpeedKBps != 256 || cfg.StallSeconds != 30)
            {
                unsupported.Add("下载线程/低速看门狗设置：ODT 不支持");
            }
            if (!string.IsNullOrEmpty(cfg.CachePath) || !cfg.KeepSource ||
                (cfg.ScanPaths != null && cfg.ScanPaths.Count > 0) ||
                !string.Equals(cfg.Prefer, "Auto", StringComparison.OrdinalIgnoreCase))
            {
                unsupported.Add("离线源/缓存路径偏好（CachePath / ScanPath / KeepSource / Prefer）：ODT 配置不含这些字段；" +
                                "如需离线安装请把安装文件放到 setup.exe 同目录或改用 ODT SourcePath");
            }
            if (!cfg.CreateDesktopShortcuts)
            {
                unsupported.Add("不创建桌面快捷方式：ODT 配置不支持该选项");
            }
            if (!VersionPinning.IsBuild(cfg.Version))
            {
                unsupported.Add("未固定版本：ODT 会按所选通道安装最新版本");
            }

            StringBuilder sb = new StringBuilder();
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.Indent = true;
            settings.IndentChars = "  ";
            settings.NewLineChars = "\r\n";
            settings.Encoding = new UTF8Encoding(false);
            using (XmlWriter writer = XmlWriter.Create(sb, settings))
            {
                writer.WriteStartDocument();
                writer.WriteStartElement("Configuration");
                writer.WriteStartElement("Add");
                writer.WriteAttributeString("OfficeClientEdition", edition);
                writer.WriteAttributeString("Channel", channel);
                if (VersionPinning.IsBuild(cfg.Version))
                {
                    writer.WriteAttributeString("Version", cfg.Version);
                }

                for (int i = 0; i < productIds.Count; i++)
                {
                    writer.WriteStartElement("Product");
                    writer.WriteAttributeString("ID", productIds[i]);
                    if (cfg.Languages != null)
                    {
                        foreach (string lang in cfg.Languages)
                        {
                            if (string.IsNullOrWhiteSpace(lang))
                            {
                                continue;
                            }
                            writer.WriteStartElement("Language");
                            writer.WriteAttributeString("ID", lang.Trim());
                            writer.WriteEndElement();
                        }
                    }
                    if (i == 0)
                    {
                        foreach (string app in excluded)
                        {
                            writer.WriteStartElement("ExcludeApp");
                            writer.WriteAttributeString("ID", app);
                            writer.WriteEndElement();
                        }
                    }
                    writer.WriteEndElement();
                }
                writer.WriteEndElement();

                writer.WriteStartElement("Property");
                writer.WriteAttributeString("Name", "FORCEAPPSHUTDOWN");
                writer.WriteAttributeString("Value", cfg.ForceAppShutdown ? "TRUE" : "FALSE");
                writer.WriteEndElement();

                writer.WriteStartElement("Updates");
                writer.WriteAttributeString("Enabled", cfg.UpdatesEnabled ? "TRUE" : "FALSE");
                writer.WriteEndElement();

                writer.WriteStartElement("Display");
                writer.WriteAttributeString("Level", cfg.ShowOfficeUI ? "Full" : "None");
                writer.WriteAttributeString("AcceptEULA", "TRUE");
                writer.WriteEndElement();

                writer.WriteEndElement();
                writer.WriteEndDocument();
            }
            return sb.ToString();
        }
    }
}
