using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;

namespace OfficeInstaller.Core
{
    /// <summary>All installer settings, merged from INI + command line.</summary>
    public sealed class InstallConfig
    {
        public string Product = "O365ProPlusRetail";
        /// <summary>单产品模式下勾选的独立应用（Word/Excel/...）。</summary>
        public List<string> SingleApps = new List<string>();
        public string Channel = "Current";
        public string ChannelCanonical = "Current";
        public string ChannelFfn = "492350f6-3a01-4f97-b9c0-c7c6ddf67d60";
        public string Arch = "x64";
        /// <summary>Whether the INI explicitly set Arch (it then wins over detection).</summary>
        public bool ArchSpecified = false;
        /// <summary>Target Windows generation: Win10Or11 or Win7.</summary>
        public string Platform = PlatformCatalog.DetectedPlatformName();
        public List<string> Languages = new List<string> { "zh-CN" };
        public string Version = string.Empty;
        public List<string> ExcludedApps = new List<string> { "Groove", "Lync", "OneDrive", "Teams" };
        public bool InstallVisio = false;
        public string VisioEdition = "Pro";
        public bool InstallProject = false;
        public string ProjectEdition = "Pro";

        public string SourcePath = string.Empty;
        public List<string> ScanPaths = new List<string>();
        public bool ScanDrives = true;
        public string Prefer = "Auto";          // Auto | Offline | Online
        public bool OfflineOnly = false;
        public string DownloadMode = "Auto";     // Auto | DownloadThenInstall | DownloadOnly
        public string CachePath = string.Empty;
        public bool KeepSource = true;
        public int Threads = 8;
        /// <summary>低于该速度（KB/s）视为链路异常并重连；0 表示关闭看门狗。</summary>
        public int MinSpeedKBps = 256;
        /// <summary>
        /// 连续低速判定时长（秒）。内部按 10 秒窗口统计，
        /// 连续 ceil(该值/10) 个窗口（至少 2 个）偏低才重连。
        /// </summary>
        public int StallSeconds = 30;

        public bool ForceAppShutdown = true;
        public bool UpdatesEnabled = false;
        public bool ShowOfficeUI = true;
        public bool CreateDesktopShortcuts = true;

        public bool KmsEnabled = true;
        public string KmsHost = string.Empty;
        public int KmsPort = 1688;
        public string ActivationProductKey = string.Empty;
        /// <summary>Visio 附加项的产品密钥（仅 InstallVisio 时生效）。</summary>
        public string VisioProductKey = string.Empty;
        /// <summary>Project 附加项的产品密钥（仅 InstallProject 时生效）。</summary>
        public string ProjectProductKey = string.Empty;
        /// <summary>是否把产品密钥加密后写回 INI；默认关闭。</summary>
        public bool SaveProductKey = false;
        public bool FailOnActivationError = false;

        public bool ShowProgress = true;

        public string IniPath = string.Empty;

        public List<string> Warnings = new List<string>();

        public static InstallConfig Load(string iniPath, CommandLine cli)
        {
            InstallConfig cfg = new InstallConfig();
            IniFile ini = null;

            if (!string.IsNullOrEmpty(iniPath))
            {
                ini = IniFile.Load(iniPath);
                cfg.IniPath = iniPath;
            }

            if (ini != null)
            {
                cfg.Product = ini.Get("office", "Product", cfg.Product).Trim();
                cfg.SingleApps = ini.GetList("office", "SingleApps", string.Empty);
                cfg.Channel = ini.Get("office", "Channel", cfg.Channel).Trim();
                cfg.Arch = ini.Get("office", "Arch", cfg.Arch).Trim();
                cfg.ArchSpecified = ini.Get("office", "Arch", null) != null;
                cfg.Platform = PlatformCatalog.NormalizePlatform(
                    ini.Get("office", "Platform", cfg.Platform));
                cfg.Languages = ini.GetList("office", "Languages", "zh-CN");
                cfg.Version = ini.Get("office", "Version", string.Empty).Trim();
                cfg.ExcludedApps = ini.GetList("office", "ExcludedApps", "Groove,Lync,OneDrive,Teams");
                cfg.InstallVisio = ini.GetBool("office", "InstallVisio", false);
                cfg.VisioEdition = ini.Get("office", "VisioEdition", "Pro").Trim();
                cfg.InstallProject = ini.GetBool("office", "InstallProject", false);
                cfg.ProjectEdition = ini.Get("office", "ProjectEdition", "Pro").Trim();

                cfg.SourcePath = ExpandPath(ini.Get("source", "SourcePath", string.Empty));
                cfg.ScanPaths = new List<string>();
                foreach (string p in ini.GetList("source", "ScanPath", string.Empty))
                {
                    cfg.ScanPaths.Add(ExpandPath(p));
                }
                cfg.ScanDrives = ini.GetBool("source", "ScanDrives", true);
                cfg.Threads = ini.GetInt("source", "Threads", 8);
                cfg.MinSpeedKBps = ini.GetInt("source", "MinSpeedKBps", 256);
                cfg.StallSeconds = ini.GetInt("source", "StallSeconds", 30);
                cfg.Prefer = ini.Get("source", "Prefer", "Auto").Trim();
                cfg.OfflineOnly = ini.GetBool("source", "OfflineOnly", false);
                cfg.DownloadMode = ini.Get("source", "DownloadMode", "Auto").Trim();
                if (ini.GetBool("source", "DownloadOnly", false))
                {
                    cfg.DownloadMode = "DownloadOnly";
                }
                else if (ini.GetBool("source", "OnlyDownload", false))
                {
                    cfg.DownloadMode = "DownloadOnly";
                }
                else if (ini.GetBool("source", "DownloadThenInstall", false))
                {
                    cfg.DownloadMode = "DownloadThenInstall";
                }
                cfg.CachePath = ExpandPath(ini.Get("source", "CachePath", string.Empty));
                cfg.KeepSource = ini.GetBool("source", "KeepSource", true);

                cfg.ForceAppShutdown = ini.GetBool("install", "ForceAppShutdown", true);
                cfg.UpdatesEnabled = ini.GetBool("install", "UpdatesEnabled", false);
                cfg.ShowOfficeUI = ini.GetBool("install", "ShowOfficeUI", true);
                cfg.CreateDesktopShortcuts = ini.GetBool("install", "CreateDesktopShortcuts", true);

                cfg.KmsEnabled = ini.GetBool("activate", "KmsEnabled", true);
                cfg.KmsHost = ini.Get("activate", "KmsHost", string.Empty).Trim();
                cfg.KmsPort = ini.GetInt("activate", "KmsPort", 1688);
                string storedKey = ini.Get("activate", "ProductKey", string.Empty).Trim();
                cfg.ActivationProductKey = LoadProtectedKey(ini, "ProductKey", "产品密钥", cfg);
                cfg.VisioProductKey = LoadProtectedKey(ini, "VisioProductKey", "Visio 产品密钥", cfg);
                cfg.ProjectProductKey = LoadProtectedKey(ini, "ProjectProductKey", "Project 产品密钥", cfg);
                cfg.SaveProductKey = ini.GetBool("activate", "SaveProductKey",
                    !string.IsNullOrEmpty(storedKey) ||
                    !string.IsNullOrEmpty(cfg.VisioProductKey) ||
                    !string.IsNullOrEmpty(cfg.ProjectProductKey));
                cfg.FailOnActivationError = ini.GetBool("activate", "FailOnActivationError", false);

                cfg.ShowProgress = ini.GetBool("ui", "Progress", true);
            }

            // Command line overrides.
            if (cli != null)
            {
                if (cli.OfflineOnly)
                {
                    cfg.OfflineOnly = true;
                }
                if (cli.OnlineOnly)
                {
                    cfg.Prefer = "Online";
                    cfg.OfflineOnly = false;
                }
                // Command line has priority over INI for the download mode.
                if (!string.IsNullOrEmpty(cli.DownloadMode))
                {
                    cfg.DownloadMode = cli.DownloadMode;
                }
            }

            // No explicit Arch in the INI: follow the machine we run on.
            if (!cfg.ArchSpecified)
            {
                cfg.Arch = PlatformCatalog.DetectArch();
            }

            cfg.Normalize();
            return cfg;
        }

        public void Normalize()
        {
            Warnings.Clear();

            if (string.IsNullOrWhiteSpace(Product))
            {
                Product = "O365ProPlusRetail";
                Warn("Product 为空，使用默认 O365ProPlusRetail");
            }
            Product = C2RConstants.CanonicalProduct(Product);

            // Migrate legacy individual SKUs (Word2024Retail, ...) to the
            // single-product mode so old INI files keep working.
            if (!ProductCatalog.IsSingle(Product))
            {
                string legacyYear;
                bool legacyVolume;
                string legacyApp;
                if (ProductCatalog.TryParseLegacySingle(Product, out legacyYear, out legacyVolume, out legacyApp))
                {
                    Product = ProductCatalog.SingleId(legacyYear, legacyVolume);
                    SingleApps = new List<string> { legacyApp };
                }
            }

            if (ProductCatalog.IsSingle(Product))
            {
                if (SingleApps == null)
                {
                    SingleApps = new List<string>();
                }
                for (int i = 0; i < SingleApps.Count; i++)
                {
                    SingleApps[i] = C2RConstants.CanonicalApp(SingleApps[i]);
                }
                string[] singleAllowed = ProductCatalog.SingleAppsFor(
                    ProductCatalog.SingleYear(Product), ProductCatalog.IsSingleVolume(Product));
                List<string> kept = new List<string>();
                foreach (string app in SingleApps)
                {
                    if (Array.IndexOf(singleAllowed, app) >= 0 && !kept.Contains(app))
                    {
                        kept.Add(app);
                    }
                }
                SingleApps = kept;
                if (SingleApps.Count == 0)
                {
                    foreach (string app in singleAllowed)
                    {
                        if (app == "Word" || app == "Excel" || app == "PowerPoint")
                        {
                            SingleApps.Add(app);
                        }
                    }
                    Warn("单产品模式未选择应用，默认安装 Word/Excel/PowerPoint");
                }
                ExcludedApps = new List<string>();
            }
            else
            {
                SingleApps = new List<string>();
            }

            string canonical;
            string ffn;
            string channelError = C2RConstants.ResolveChannel(Channel, out canonical, out ffn);
            if (channelError != null)
            {
                Warn(channelError + "，改用 Current");
                Channel = "Current";
                C2RConstants.ResolveChannel(Channel, out canonical, out ffn);
            }
            ChannelCanonical = canonical;
            ChannelFfn = ffn;

            Platform = PlatformCatalog.NormalizePlatform(Platform);

            string arch = (Arch ?? string.Empty).Trim();
            if (string.Equals(arch, "amd64", StringComparison.OrdinalIgnoreCase))
            {
                arch = "x64";
            }
            if (string.Equals(arch, "both", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(arch, "x86+x64", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(arch, "x64+x86", StringComparison.OrdinalIgnoreCase))
            {
                // Download both source sets; install uses the native one.
                Arch = "both";
            }
            else if (string.Equals(arch, "arm64", StringComparison.OrdinalIgnoreCase))
            {
                Arch = "arm64";
            }
            else if (string.Equals(arch, "x86", StringComparison.OrdinalIgnoreCase))
            {
                Arch = "x86";
            }
            else if (string.Equals(arch, "x64", StringComparison.OrdinalIgnoreCase))
            {
                Arch = "x64";
            }
            else
            {
                Warn("Arch 不支持 " + Arch + "，改用 x64");
                Arch = "x64";
            }

            if (Languages == null)
            {
                Languages = new List<string>();
            }
            List<string> validLanguages = new List<string>();
            foreach (string raw in Languages)
            {
                string lang = (raw ?? string.Empty).Trim();
                int lcid;
                if (lang.Length > 0 && C2RConstants.TryGetLcid(lang, out lcid))
                {
                    validLanguages.Add(C2RConstants.CanonicalLanguage(lang));
                }
                else if (lang.Length > 0)
                {
                    Warn("未知语言 " + lang + "，已忽略");
                }
            }
            if (validLanguages.Count == 0)
            {
                validLanguages.Add("zh-CN");
                Warn("语言列表为空，使用 zh-CN");
            }
            Languages = validLanguages;

            if (ExcludedApps == null)
            {
                ExcludedApps = new List<string>();
            }
            for (int i = 0; i < ExcludedApps.Count; i++)
            {
                ExcludedApps[i] = C2RConstants.CanonicalApp(ExcludedApps[i]);
            }

            // Drop components that the selected product doesn't contain; a
            // single-app product can never exclude its own app.
            string[] allowedApps = ProductCatalog.AllowedApps(Product);
            if (allowedApps != null)
            {
                if (allowedApps.Length == 0)
                {
                    ExcludedApps.Clear();
                }
                else
                {
                    List<string> kept = new List<string>();
                    foreach (string app in ExcludedApps)
                    {
                        if (Array.IndexOf(allowedApps, app) >= 0)
                        {
                            kept.Add(app);
                        }
                    }
                    ExcludedApps = kept;

                    ProductEntry entry = ProductCatalog.Find(Product);
                    if (entry != null && entry.LockApps)
                    {
                        ExcludedApps.RemoveAll(delegate(string app)
                        {
                            return string.Equals(app, allowedApps[0], StringComparison.OrdinalIgnoreCase);
                        });
                    }
                }
            }

            if (!string.IsNullOrEmpty(Version) && !Regex.IsMatch(Version, @"^\d+\.\d+\.\d+\.\d+$"))
            {
                Warn("Version 格式无效（" + Version + "），改为自动选择");
                Version = string.Empty;
            }

            Prefer = string.IsNullOrWhiteSpace(Prefer) ? "Auto" : Prefer.Trim();
            if (!string.Equals(Prefer, "Auto", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(Prefer, "Offline", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(Prefer, "Online", StringComparison.OrdinalIgnoreCase))
            {
                Warn("Prefer 不支持 " + Prefer + "，改用 Auto");
                Prefer = "Auto";
            }
            Prefer = char.ToUpperInvariant(Prefer[0]) + Prefer.Substring(1).ToLowerInvariant();

            if (OfflineOnly)
            {
                Prefer = "Offline";
            }

            string mode = string.IsNullOrWhiteSpace(DownloadMode) ? "Auto" : DownloadMode.Trim();
            if (string.Equals(mode, "download", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(mode, "downloadtheninstall", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(mode, "download-then-install", StringComparison.OrdinalIgnoreCase))
            {
                DownloadMode = "DownloadThenInstall";
            }
            else if (string.Equals(mode, "downloadonly", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(mode, "download-only", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(mode, "onlydownload", StringComparison.OrdinalIgnoreCase))
            {
                DownloadMode = "DownloadOnly";
            }
            else if (string.Equals(mode, "auto", StringComparison.OrdinalIgnoreCase) || mode.Length == 0)
            {
                DownloadMode = "Auto";
            }
            else
            {
                Warn("DownloadMode 不支持 " + mode + "，改用 Auto");
                DownloadMode = "Auto";
            }

            if (!string.Equals(DownloadMode, "Auto", StringComparison.OrdinalIgnoreCase) &&
                (OfflineOnly || string.Equals(Prefer, "Offline", StringComparison.OrdinalIgnoreCase)))
            {
                Warn("同时启用了仅离线和下载模式，按仅离线处理");
                DownloadMode = "Auto";
            }

            if (Threads < 1)
            {
                Warn("Threads 小于 1，改为单线程");
                Threads = 1;
            }
            else if (Threads > 8)
            {
                Warn("Threads 上限为 8，已收窄");
                Threads = 8;
            }

            if (MinSpeedKBps < 0)
            {
                Warn("MinSpeedKBps 无效，已改用默认 256");
                MinSpeedKBps = 256;
            }

            if (StallSeconds < 5)
            {
                Warn("StallSeconds 小于 5，已改用 30");
                StallSeconds = 30;
            }

            VisioEdition = NormalizeEditionLenient(VisioEdition, InstallVisio, "VisioEdition");
            ProjectEdition = NormalizeEditionLenient(ProjectEdition, InstallProject, "ProjectEdition");

            if (KmsPort <= 0 || KmsPort > 65535)
            {
                Warn("KmsPort 无效，改用 1688");
                KmsPort = 1688;
            }

            if (!string.IsNullOrWhiteSpace(ActivationProductKey))
            {
                ActivationProductKey = ActivationProductKey.Trim();
                KeyLookupResult keyLookup = QuickSetup.MatchKey(ActivationProductKey);
                if (keyLookup.AccountBound)
                {
                    Warn("该密钥为绑定型（兑换）密钥，需登录 Microsoft 账户激活，不会用于 OSPP 安装");
                    ActivationProductKey = string.Empty;
                }
                if (!ActivationRules.IsLtsc(new[] { Product }))
                {
                    Warn("产品密钥仅适用于批量版（LTSC/MAK），当前产品会跳过密钥激活");
                }
                else if (!ActivationRules.LooksLikeProductKey(ActivationProductKey))
                {
                    Warn("产品密钥格式不像 25 位密钥，请确认是否粘贴完整");
                }
            }

            VisioProductKey = NormalizeAddonKey(VisioProductKey, "Visio 产品密钥");
            ProjectProductKey = NormalizeAddonKey(ProjectProductKey, "Project 产品密钥");

            if (string.IsNullOrEmpty(CachePath))
            {
                // Leave empty: download root is chosen at runtime
                // (current directory when writable, otherwise ProgramData).
                CachePath = string.Empty;
            }
            else
            {
                try
                {
                    CachePath = Path.GetFullPath(CachePath);
                }
                catch
                {
                    Warn("CachePath 无效，改用运行时可写目录");
                    CachePath = string.Empty;
                }
            }
        }

        /// <summary>
        /// Where a full download should go: explicit CachePath, otherwise the
        /// current directory when writable (so the folder itself becomes an
        /// offline source), otherwise ProgramData.
        /// </summary>
        public string ResolveDownloadRoot()
        {
            if (!string.IsNullOrEmpty(CachePath))
            {
                return CachePath;
            }
            string cwd = Paths.CurrentDirectory;
            if (!Paths.IsSystemDirectory(cwd) && Paths.IsWritableDirectory(cwd))
            {
                return Path.GetFullPath(cwd);
            }
            return Paths.DefaultCache;
        }

        private string NormalizeEditionLenient(string value, bool enabled, string name)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return "Pro";
            }
            try
            {
                return ProductIdMapper.NormalizeEdition(value);
            }
            catch (ConfigException)
            {
                if (enabled)
                {
                    Warn(name + " 不支持 " + value + "，改用 Pro");
                }
                return "Pro";
            }
        }

        private void Warn(string message)
        {
            if (!Warnings.Contains(message))
            {
                Warnings.Add(message);
            }
        }

        /// <summary>
        /// Architecture used for installation. "both" downloads two source sets
        /// but installs the native one; arm64 uses the x64 build via emulation.
        /// </summary>
        public string InstallArch
        {
            get
            {
                if (string.Equals(Arch, "both", StringComparison.OrdinalIgnoreCase))
                {
                    return Environment.Is64BitOperatingSystem ? "x64" : "x86";
                }
                if (string.Equals(Arch, "arm64", StringComparison.OrdinalIgnoreCase))
                {
                    return "x64";
                }
                return Arch;
            }
        }

        public string PrimaryLanguage
        {
            get { return Languages[0]; }
        }

        /// <summary>
        /// 主套件一个组件都不装、只装 Visio / Project 时，把其中一个提升为
        /// 主产品，另一个继续作为附带项，避免 productstoadd 里出现主套件。
        /// </summary>
        public void PromoteAddonsToStandalone()
        {
            if (!InstallVisio && !InstallProject)
            {
                return;
            }
            if (InstallVisio)
            {
                Product = ProductIdMapper.Visio(Product, VisioEdition);
                if (!string.IsNullOrWhiteSpace(VisioProductKey))
                {
                    ActivationProductKey = VisioProductKey.Trim();
                }
                VisioProductKey = string.Empty;
                InstallVisio = false;
            }
            else
            {
                Product = ProductIdMapper.Project(Product, ProjectEdition);
                if (!string.IsNullOrWhiteSpace(ProjectProductKey))
                {
                    ActivationProductKey = ProjectProductKey.Trim();
                }
                ProjectProductKey = string.Empty;
                InstallProject = false;
            }
            SingleApps = new List<string>();
            ExcludedApps = new List<string>();
        }

        /// <summary>
        /// 实际要交给 OSPP 的密钥（主产品 + 已勾选的 Visio/Project 附加项）。
        /// </summary>
        public List<string> EffectiveActivationKeys()
        {
            List<string> keys = new List<string>();
            AddKey(keys, ActivationProductKey);
            if (InstallVisio)
            {
                AddKey(keys, VisioProductKey);
            }
            if (InstallProject)
            {
                AddKey(keys, ProjectProductKey);
            }
            return keys;
        }

        private static void AddKey(List<string> keys, string key)
        {
            string value = (key ?? string.Empty).Trim();
            if (value.Length == 0)
            {
                return;
            }
            foreach (string existing in keys)
            {
                if (string.Equals(existing, value, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
            }
            keys.Add(value);
        }

        private static string LoadProtectedKey(IniFile ini, string name, string label, InstallConfig cfg)
        {
            string stored = ini.Get("activate", name, string.Empty).Trim();
            if (stored.Length == 0)
            {
                return string.Empty;
            }
            string plain;
            if (SecretProtector.TryUnprotect(stored, out plain))
            {
                return plain.Trim();
            }
            cfg.Warn("INI 中的" + label + "无法解密，已忽略");
            return string.Empty;
        }

        private string NormalizeAddonKey(string key, string label)
        {
            if (string.IsNullOrWhiteSpace(key))
            {
                return string.Empty;
            }
            string value = key.Trim();
            KeyLookupResult lookup = QuickSetup.MatchKey(value);
            if (lookup.AccountBound)
            {
                Warn(label + "为绑定型（兑换）密钥，需登录 Microsoft 账户激活，不会用于 OSPP 安装");
                return string.Empty;
            }
            if (!ActivationRules.LooksLikeProductKey(value))
            {
                Warn(label + "格式不像 25 位密钥，请确认是否粘贴完整");
            }
            return value;
        }

        public string ProductAdd
        {
            get
            {
                // ODT/C2R productstoadd token: SKU.16_lang1_lang2_x-none
                // Multiple products are separated with '|'.
                string languages = string.Join("_", Languages.ToArray());
                List<string> tokens = new List<string>();
                foreach (string id in ResolveProductIds())
                {
                    tokens.Add(id + ".16_" + languages + "_x-none");
                }
                return string.Join("|", tokens.ToArray());
            }
        }

        public List<string> ResolveProductIds()
        {
            List<string> ids = new List<string>();

            if (ProductCatalog.IsSingle(Product))
            {
                string year = ProductCatalog.SingleYear(Product);
                bool volume = ProductCatalog.IsSingleVolume(Product);
                foreach (string app in SingleApps)
                {
                    string sku = ProductCatalog.SingleSku(app, year, volume);
                    if (!string.IsNullOrEmpty(sku) && !ids.Contains(sku))
                    {
                        ids.Add(sku);
                    }
                }

                string addonBase = "Single" + year + (volume ? "Volume" : "Retail");
                if (InstallVisio)
                {
                    ids.Add(ProductIdMapper.Visio(addonBase, VisioEdition));
                }
                if (InstallProject)
                {
                    ids.Add(ProductIdMapper.Project(addonBase, ProjectEdition));
                }
                return ids;
            }

            ids.Add(Product);
            if (InstallVisio)
            {
                ids.Add(ProductIdMapper.Visio(Product, VisioEdition));
            }
            if (InstallProject)
            {
                ids.Add(ProductIdMapper.Project(Product, ProjectEdition));
            }
            return ids;
        }

        private static string ExpandPath(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return string.Empty;
            }
            return Environment.ExpandEnvironmentVariables(value.Trim());
        }

        public InstallConfig Clone()
        {
            InstallConfig copy = (InstallConfig)MemberwiseClone();
            copy.Languages = new List<string>(Languages);
            copy.ExcludedApps = new List<string>(ExcludedApps);
            copy.SingleApps = new List<string>(SingleApps);
            copy.ScanPaths = new List<string>(ScanPaths);
            copy.Warnings = new List<string>();
            return copy;
        }
    }

    public sealed class ConfigException : Exception
    {
        public ConfigException(string message) : base(message) { }
    }
}
