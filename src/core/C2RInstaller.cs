using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Installs Office by driving OfficeClickToRun.exe directly (no ODT setup.exe).
    /// The ClickToRun bootstrap binaries are extracted from the source's i*.cab files.
    /// </summary>
    public static class C2RInstaller
    {
        private const int InstallTimeoutSeconds = 7200;

        public static void Install(C2RSource source, InstallConfig cfg, Logger log)
        {
            InstallInternal(
                cfg,
                log,
                source.Version,
                delegate(string target) { ExtractBootstrap(source.VersionDataPath, cfg, target, source.Version, log); },
                delegate { return BuildArguments(source, cfg); });
        }

        /// <summary>
        /// Streaming install: only the bootstrap was downloaded; OfficeClickToRun
        /// pulls the rest from the CDN itself.
        /// </summary>
        public static void InstallStreaming(
            InstallConfig cfg, string version, string bootstrapDirectory, Logger log)
        {
            InstallInternal(
                cfg,
                log,
                version,
                delegate(string target) { ExtractBootstrapFromDirectory(bootstrapDirectory, cfg, target, version, log); },
                delegate { return BuildStreamingArguments(cfg, version); });
        }

        private static void InstallInternal(
            InstallConfig cfg,
            Logger log,
            string version,
            Action<string> extractBootstrap,
            Func<string> buildArguments)
        {
            string clickToRun = ClickToRunDirectory();
            log.Info("ClickToRun 目录: " + clickToRun);

            StopOfficeProcesses(log);
            ConfigureUpdateChannel(cfg, log);
            extractBootstrap(clickToRun);

            string exe = Path.Combine(clickToRun, "OfficeClickToRun.exe");
            if (!File.Exists(exe))
            {
                throw new InstallerException("未找到 OfficeClickToRun.exe: " + exe);
            }

            string arguments = buildArguments();
            log.Info("安装参数: " + arguments);

            ProcessStartInfo startInfo = new ProcessStartInfo();
            startInfo.FileName = exe;
            startInfo.Arguments = arguments;
            startInfo.UseShellExecute = false;
            startInfo.CreateNoWindow = true;
            startInfo.WindowStyle = ProcessWindowStyle.Hidden;

            DateTime started = DateTime.UtcNow;
            using (Process process = Process.Start(startInfo))
            {
                if (process == null)
                {
                    throw new InstallerException("无法启动 OfficeClickToRun.exe");
                }

                ProcessTracker.Register(process);
                log.Info("安装已启动，PID=" + process.Id);
                try
                {
                    int waited = 0;
                    while (!process.WaitForExit(1000))
                    {
                        waited++;
                        if (waited % 60 == 0)
                        {
                            log.Info("安装进行中... 已等待 " + waited + " 秒");
                        }
                        if (waited > InstallTimeoutSeconds)
                        {
                            try { process.Kill(); } catch { }
                            throw new InstallerException("安装超时（" + InstallTimeoutSeconds + " 秒）");
                        }
                    }
                }
                finally
                {
                    ProcessTracker.Unregister(process);
                }

                log.Info("安装进程退出，ExitCode=" + process.ExitCode +
                         "，耗时 " + (int)(DateTime.UtcNow - started).TotalSeconds + " 秒");
            }

            if (!IsInstalled(cfg.InstallArch))
            {
                throw new InstallerException("安装完成后未检测到 Office 安装目录");
            }

            log.Info("安装校验通过");
        }

        private static string ClickToRunDirectory()
        {
            // Office Click-to-Run lives in the 64-bit Common Files directory on
            // x64 Windows (same as YAOCTRI). Fall back to the x86 directory only
            // when an existing bootstrap is found there.
            string x64 = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFiles),
                "Microsoft Shared", "ClickToRun");
            string x86 = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFilesX86),
                "Microsoft Shared", "ClickToRun");

            if (File.Exists(Path.Combine(x64, "OfficeClickToRun.exe")))
            {
                return x64;
            }
            if (!string.IsNullOrEmpty(x86) && File.Exists(Path.Combine(x86, "OfficeClickToRun.exe")))
            {
                return x86;
            }
            return x64;
        }

        private static void StopOfficeProcesses(Logger log)
        {
            RunHidden("net.exe", "stop ClickToRunSvc /y", 30000, log, true);

            foreach (string name in new[] { "OfficeC2RClient.exe", "OfficeClickToRun.exe" })
            {
                try
                {
                    foreach (Process process in Process.GetProcessesByName(
                        Path.GetFileNameWithoutExtension(name)))
                    {
                        try
                        {
                            process.Kill();
                            process.WaitForExit(5000);
                        }
                        catch
                        {
                            // Process may have exited already.
                        }
                        finally
                        {
                            process.Dispose();
                        }
                    }
                }
                catch
                {
                    // Best-effort cleanup.
                }
            }
        }

        private static void ExtractBootstrap(
            string versionDataPath, InstallConfig cfg, string target, string sourceVersion, Logger log)
        {
            ExtractBootstrapFiles(BootstrapCabsFromSource(versionDataPath, cfg), cfg, target, sourceVersion, log);
        }

        private static void ExtractBootstrapFromDirectory(
            string directory, InstallConfig cfg, string target, string sourceVersion, Logger log)
        {
            string bit = C2RConstants.BootstrapBitness();
            List<string> cabs = new List<string>();
            cabs.Add(Path.Combine(directory, "i" + bit + "0.cab"));
            foreach (string language in cfg.Languages)
            {
                int lcid;
                if (C2RConstants.TryGetLcid(language, out lcid))
                {
                    cabs.Add(Path.Combine(directory, "i" + bit + lcid + ".cab"));
                }
            }
            ExtractBootstrapFiles(cabs, cfg, target, sourceVersion, log);
        }

        private static List<string> BootstrapCabsFromSource(string versionDataPath, InstallConfig cfg)
        {
            string bit = C2RConstants.BootstrapBitness();
            List<string> cabs = new List<string>();
            cabs.Add(Path.Combine(versionDataPath, "i" + bit + "0.cab"));
            foreach (string language in cfg.Languages)
            {
                int lcid;
                if (C2RConstants.TryGetLcid(language, out lcid))
                {
                    cabs.Add(Path.Combine(versionDataPath, "i" + bit + lcid + ".cab"));
                }
            }
            return cabs;
        }

        private static void ExtractBootstrapFiles(
            List<string> cabs, InstallConfig cfg, string target, string sourceVersion, Logger log)
        {
            string existingExe = Path.Combine(target, "OfficeClickToRun.exe");
            if (File.Exists(existingExe))
            {
                string existingVersion = null;
                try
                {
                    existingVersion = FileVersionInfo.GetVersionInfo(existingExe).FileVersion;
                }
                catch
                {
                    // Ignore unreadable version info.
                }

                if (!string.IsNullOrEmpty(existingVersion) &&
                    SourceScanner.CompareVersions(existingVersion, sourceVersion) >= 0)
                {
                    log.Info("现有 ClickToRun 版本 " + existingVersion +
                             " >= 源版本 " + sourceVersion + "，跳过解压");
                    return;
                }
            }

            // On 64-bit Windows the ClickToRun service is 64-bit even when the
            // Office applications are 32-bit. YAOCTRI always extracts i64*.cab
            // for this reason.
            string bit = C2RConstants.BootstrapBitness();
            log.Info("引导组件位数: " + bit +
                     (string.Equals(bit, C2RConstants.Bitness(cfg.InstallArch), StringComparison.Ordinal)
                         ? string.Empty
                         : "（Office 为 " + cfg.Arch + "，属正常）"));

            // Replace an older bootstrap tree the same way YAOCTRI does.
            if (Directory.Exists(target))
            {
                try
                {
                    Directory.Delete(target, true);
                }
                catch (Exception ex)
                {
                    log.Warn("清理旧 ClickToRun 目录失败，改为覆盖解压: " + ex.Message);
                }
            }
            Directory.CreateDirectory(target);

            foreach (string cab in cabs)
            {
                if (!File.Exists(cab))
                {
                    throw new InstallerException("缺少引导文件: " + cab);
                }
                log.Info("解压 " + Path.GetFileName(cab));
                string args = "-f:* \"" + cab + "\" \"" + target + "\"";
                int exitCode = RunHidden("expand.exe", args, 300000, log, false);
                if (exitCode != 0)
                {
                    throw new InstallerException("expand.exe 解压失败 (" + exitCode + "): " + cab);
                }
            }
        }

        internal static string BuildArguments(C2RSource source, InstallConfig cfg)
        {
            StringBuilder sb = new StringBuilder();
            string cdn = C2RConstants.CdnBase + "/" + cfg.ChannelFfn;
            string sourceType = DetectSourceType(source.RootPath);
            // YAOCTRI strips the trailing separator; otherwise baseurl.16="E:\"
            // would let the backslash escape the closing quote.
            string baseUrl = (source.RootPath ?? string.Empty).TrimEnd('\\', '/');

            sb.Append("deliverymechanism=").Append(cfg.ChannelFfn);
            sb.Append(" platform=").Append(C2RConstants.ArchToken(cfg.InstallArch));
            sb.Append(" culture=").Append(cfg.PrimaryLanguage);
            sb.Append(" b=");
            sb.Append(" displaylevel=").Append(cfg.ShowOfficeUI ? "True" : "False");
            sb.Append(" forceappshutdown=").Append(cfg.ForceAppShutdown ? "True" : "False");
            sb.Append(" piniconstotaskbar=False");
            sb.Append(" acceptalleulas.16=True");
            sb.Append(" updatesenabled.16=").Append(cfg.UpdatesEnabled ? "True" : "False");
            sb.Append(" updatepromptuser=True");
            sb.Append(" updatebaseurl.16=").Append(cdn);
            sb.Append(" cdnbaseurl.16=").Append(cdn);
            sb.Append(" mediatype.16=").Append(sourceType);
            sb.Append(" sourcetype.16=").Append(sourceType);
            sb.Append(" version.16=").Append(source.Version);
            sb.Append(" baseurl.16=\"").Append(baseUrl).Append("\"");
            sb.Append(" productstoadd=\"").Append(cfg.ProductAdd).Append("\"");

            if (!ProductCatalog.IsSingle(cfg.Product) &&
                cfg.ExcludedApps != null && cfg.ExcludedApps.Count > 0)
            {
                sb.Append(" ").Append(cfg.Product).Append(".excludedapps.16=");
                sb.Append(ExcludedAppsArgument(cfg));
            }

            sb.Append(" flt.useexptransportinplacepl=disabled");
            sb.Append(" flt.useofficehelperaddon=disabled");
            sb.Append(" flt.useoutlookshareaddon=disabled");
            sb.Append(" flt.useteamsaddon=disabled");
            sb.Append(" flt.usebingaddononinstall=disabled");
            sb.Append(" flt.usebingaddononupdate=disabled");

            return sb.ToString();
        }

        internal static string BuildStreamingArguments(InstallConfig cfg, string version)
        {
            StringBuilder sb = new StringBuilder();
            string cdn = C2RConstants.CdnBase + "/" + cfg.ChannelFfn;

            sb.Append("deliverymechanism=").Append(cfg.ChannelFfn);
            sb.Append(" platform=").Append(C2RConstants.ArchToken(cfg.InstallArch));
            sb.Append(" culture=").Append(cfg.PrimaryLanguage);
            sb.Append(" b=");
            sb.Append(" displaylevel=").Append(cfg.ShowOfficeUI ? "True" : "False");
            sb.Append(" forceappshutdown=").Append(cfg.ForceAppShutdown ? "True" : "False");
            sb.Append(" piniconstotaskbar=False");
            sb.Append(" acceptalleulas.16=True");
            sb.Append(" updatesenabled.16=").Append(cfg.UpdatesEnabled ? "True" : "False");
            sb.Append(" updatepromptuser=True");
            sb.Append(" updatebaseurl.16=").Append(cdn);
            sb.Append(" cdnbaseurl.16=").Append(cdn);
            sb.Append(" mediatype.16=CDN sourcetype.16=CDN");
            sb.Append(" version.16=").Append(version);
            // CDN mirror of the install source root. C2R requires both
            // cdnbaseurl.16 and baseurl.16 to locate streamed files.
            sb.Append(" baseurl.16=\"").Append(cdn).Append("\"");
            sb.Append(" productstoadd=\"").Append(cfg.ProductAdd).Append("\"");

            if (!ProductCatalog.IsSingle(cfg.Product) &&
                cfg.ExcludedApps != null && cfg.ExcludedApps.Count > 0)
            {
                sb.Append(" ").Append(cfg.Product).Append(".excludedapps.16=");
                sb.Append(ExcludedAppsArgument(cfg));
            }

            sb.Append(" flt.useexptransportinplacepl=disabled");
            sb.Append(" flt.useofficehelperaddon=disabled");
            sb.Append(" flt.useoutlookshareaddon=disabled");
            sb.Append(" flt.useteamsaddon=disabled");
            sb.Append(" flt.usebingaddononinstall=disabled");
            sb.Append(" flt.usebingaddononupdate=disabled");

            return sb.ToString();
        }

        /// <summary>
        /// OfficeClickToRun matches excluded app names case-sensitively and
        /// expects lowercase values; "OneNote" is silently ignored.
        /// </summary>
        private static string ExcludedAppsArgument(InstallConfig cfg)
        {
            List<string> values = new List<string>();
            foreach (string app in cfg.ExcludedApps)
            {
                values.Add((app ?? string.Empty).Trim().ToLowerInvariant());
            }
            return string.Join(",", values.ToArray());
        }

        /// <summary>
        /// Mirrors YAOCTRI: probe whether the source directory is writable.
        /// Writable = Local, read-only = DVD, UNC path = UNC.
        /// </summary>
        public static string DetectSourceType(string rootPath)
        {
            if (string.IsNullOrEmpty(rootPath))
            {
                return "Local";
            }
            if (rootPath.StartsWith("\\\\", StringComparison.Ordinal))
            {
                return "UNC";
            }

            try
            {
                string officeDir = Path.Combine(rootPath, "Office");
                if (!Directory.Exists(officeDir))
                {
                    return "DVD";
                }
                string probe = Path.Combine(officeDir, "#.rw");
                using (FileStream stream = new FileStream(
                    probe, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    // Probe only.
                }
                File.Delete(probe);
                return "Local";
            }
            catch
            {
                return "DVD";
            }
        }

        private static void ConfigureUpdateChannel(InstallConfig cfg, Logger log)
        {
            string url = C2RConstants.CdnBase + "/" + cfg.ChannelFfn;
            string configKey = @"HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration";
            string updatesKey = @"HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Updates";

            foreach (string view in new[] { "64", "32" })
            {
                string regView = " /reg:" + view;
                RunHidden("reg.exe", "delete \"" + configKey + "\" /f /v UpdateUrl" + regView, 30000, log, true);
                RunHidden("reg.exe", "delete \"" + configKey + "\" /f /v UpdateToVersion" + regView, 30000, log, true);
                RunHidden("reg.exe", "delete \"" + updatesKey + "\" /f /v UpdateToVersion" + regView, 30000, log, true);
                RunHidden("reg.exe", "add \"" + configKey + "\" /f /v UpdateChannel /t REG_SZ /d \"" + url + "\"" + regView, 30000, log, true);
                RunHidden("reg.exe", "add \"" + configKey + "\" /f /v UpdateChannelChanged /t REG_SZ /d \"True\"" + regView, 30000, log, true);
            }
        }

        public static bool IsInstalled(string arch)        {
            string programFiles;
            if (string.Equals(arch, "x86", StringComparison.OrdinalIgnoreCase) &&
                Environment.Is64BitOperatingSystem)
            {
                programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            }
            else
            {
                programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            }

            string root = Path.Combine(programFiles, "Microsoft Office", "root", "Office16");
            try
            {
                return Directory.Exists(root) && Directory.GetFiles(root, "*.dll").Length > 0;
            }
            catch
            {
                return false;
            }
        }

        private static int RunHidden(
            string fileName, string arguments, int timeoutMs, Logger log, bool ignoreFailure)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo();
                info.FileName = fileName;
                info.Arguments = arguments;
                info.UseShellExecute = false;
                info.CreateNoWindow = true;
                info.WindowStyle = ProcessWindowStyle.Hidden;

                using (Process process = Process.Start(info))
                {
                    if (process == null)
                    {
                        return -1;
                    }
                    if (!process.WaitForExit(timeoutMs))
                    {
                        try { process.Kill(); } catch { }
                        if (!ignoreFailure)
                        {
                            throw new InstallerException(fileName + " 执行超时");
                        }
                        return -1;
                    }
                    return process.ExitCode;
                }
            }
            catch (InstallerException)
            {
                throw;
            }
            catch (Exception ex)
            {
                if (ignoreFailure)
                {
                    log.Debug(fileName + " 失败（忽略）: " + ex.Message);
                    return -1;
                }
                throw new InstallerException(fileName + " 执行失败: " + ex.Message);
            }
        }
    }
}
