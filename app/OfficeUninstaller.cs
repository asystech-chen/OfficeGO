using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Management;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>
    /// Uninstall / thorough scrub for Click-to-Run Office. The cleanup list is
    /// modelled after abodi's OfficeScrubber (OffScrubC2R.vbs): ARP uninstall via
    /// OfficeClickToRun, then remove ClickToRun registry data, ARP entries,
    /// services, scheduled tasks, Office folders and SPP/Office licenses.
    /// </summary>
    internal sealed class UninstallProgressUpdate
    {
        public string Step;
        public string Detail;
        public int Percent;
        /// 1 = running, 2 = done, 3 = failed
        public int State;
    }

    internal static partial class OfficeUninstaller
    {
        internal sealed class Result
        {
            public bool Success;
            public bool RebootRequired;
            public string Message;
        }

        private static readonly string[] OfficeProcesses =
        {
            "WINWORD", "EXCEL", "POWERPNT", "OUTLOOK", "MSACCESS", "MISPUB",
            "ONENOTE", "VISIO", "WINPROJ", "MSOSYNC"
        };

        private static readonly string[] ClickToRunKeys =
        {
            @"SOFTWARE\Microsoft\Office\ClickToRun",
            @"SOFTWARE\Microsoft\Office\16.0\ClickToRun",
            @"SOFTWARE\Microsoft\Office\15.0\ClickToRun"
        };

        private static readonly string[] C2RTasks =
        {
            "FF_INTEGRATEDstreamSchedule",
            "FF_INTEGRATEDUPDATEDETECTION",
            "C2RAppVLoggingStart",
            "Office 15 Subscription Heartbeat",
            "Microsoft Office 15 Sync Maintenance for {d068b555-9700-40b8-992c-f866287b06c1}",
            @"\Microsoft\Office\OfficeInventoryAgentFallBack",
            @"\Microsoft\Office\OfficeTelemetryAgentFallBack",
            @"\Microsoft\Office\OfficeInventoryAgentLogOn",
            @"\Microsoft\Office\OfficeTelemetryAgentLogOn",
            "Office Background Streaming",
            @"\Microsoft\Office\Office Automatic Updates",
            @"\Microsoft\Office\Office ClickToRun Service Monitor",
            "Office Subscription Maintenance"
        };

        internal static string DescribeInstalled()
        {
            string products = ReadC2RValue("ProductReleaseIds");
            string version = ReadC2RValue("VersionToReport");
            string platform = ReadC2RValue("Platform");
            if (string.IsNullOrEmpty(products) && string.IsNullOrEmpty(version))
            {
                return "未检测到 Click-to-Run Office";
            }
            return (string.IsNullOrEmpty(products) ? "未知产品" : products) +
                   (string.IsNullOrEmpty(version) ? string.Empty : "，版本 " + version) +
                   (string.IsNullOrEmpty(platform) ? string.Empty : "，" + platform);
        }

        internal static Result Run(bool clean, Logger log, Action<UninstallProgressUpdate> progress = null)
        {
            log = log ?? Logger.Disabled();
            Result result = new Result();
            List<string> problems = new List<string>();

            Report(progress, "检测已安装的 Office", "正在检测已安装的 Office…", 5, 1);
            EnsureValidWIMetadata(log);
            string arpCommand = FindArpUninstallCommand();
            bool installed = IsC2RPresent() || !string.IsNullOrEmpty(arpCommand);
            log.Info("卸载检测: " + DescribeInstalled() + (installed ? "" : " (未检测到 C2R)"));
            Report(progress, "检测已安装的 Office",
                installed ? "检测到: " + DescribeInstalled() : "未检测到 Click-to-Run Office", 5, 2);

            if (installed)
            {
                int problemsBefore = problems.Count;
                Report(progress, "卸载当前安装的 Office", "正在执行 OfficeClickToRun 卸载…", 10, 1);
                // Stage 1 pre-uninstall cleanup, mirroring OffScrubC2R.vbs.
                ClearShellIntegration(log);
                KillOfficeProcesses(log);
                KillOfficeProcessesByPath(log);
                foreach (string task in C2RTasks)
                {
                    DeleteTask(task, log);
                }
                FixOseService(log);
                if (clean)
                {
                    // Licenses and OSPP keys must be cleared while Office files exist.
                    CleanActivationInfo(log);
                }
                List<KeyValuePair<string, string>> c2rPackages = ReadC2RPackageInfo();
                // Unpin shortcuts while their targets are still valid.
                DeleteShortcuts(log);
                int exitCode = -1;
                if (string.IsNullOrEmpty(arpCommand))
                {
                    problems.Add("未找到 OfficeClickToRun 卸载入口");
                }
                else
                {
                    string executable;
                    string arguments;
                    string command = RewriteUninstallCommand(arpCommand);
                    if (!SplitCommand(command, out executable, out arguments))
                    {
                        problems.Add("无法解析卸载命令: " + arpCommand);
                    }
                    else
                    {
                        log.Info("执行卸载: " + executable + " " + arguments);
                        exitCode = RunProcess(executable, arguments, log, 30 * 60 * 1000);
                        log.Info("卸载进程退出码: " + exitCode);
                        if (exitCode == 3010 || exitCode == 1641)
                        {
                            result.RebootRequired = true;
                        }
                        if (exitCode != 0 && exitCode != 3010 && exitCode != 1641)
                        {
                            problems.Add("卸载进程返回 " + exitCode);
                        }
                    }
                }
                foreach (KeyValuePair<string, string> package in c2rPackages)
                {
                    RemoveC2RIntegration(package.Key, package.Value, log);
                }
                CleanAppVRegistry(log);
                DeleteArpByProductCode(log);
                StopMsiServer(log);
                if (IsC2RPresent())
                {
                    problems.Add("卸载后仍检测到 ClickToRun 注册表，可能未完全卸载或需要重启");
                }
                Report(progress, "卸载当前安装的 Office",
                    problems.Count > problemsBefore ? "卸载存在问题，详见日志" : "卸载完成", 80,
                    problems.Count > problemsBefore ? 3 : 2);
            }
            else if (!clean)
            {
                result.Success = false;
                result.Message = "未检测到已安装的 Click-to-Run Office。";
                return result;
            }

            if (clean)
            {
                int problemsBefore = problems.Count;
                Report(progress, "清理残留", "清理服务、计划任务、许可证、注册表和文件…", 85, 1);
                log.Info("开始彻底清理 Office 残留");
                Cleanup(problems, log, result);
                Report(progress, "清理残留",
                    problems.Count > problemsBefore ? "清理完成（部分失败）" : "清理完成", 100,
                    problems.Count > problemsBefore ? 3 : 2);
            }

            result.Success = problems.Count == 0;
            result.Message = result.Success
                ? (result.RebootRequired
                    ? "Office 已卸载，需要重启系统完成清理。"
                    : (clean ? "Office 已卸载并完成残留清理。" : "Office 已卸载。"))
                : "卸载/清理完成，但有以下问题：\r\n- " + string.Join("\r\n- ", problems.ToArray());
            log.Info(result.Message.Replace("\r\n", " "));
            return result;
        }

        private static void Report(Action<UninstallProgressUpdate> progress,
            string step, string detail, int percent, int state)
        {
            if (progress == null)
            {
                return;
            }
            try
            {
                UninstallProgressUpdate update = new UninstallProgressUpdate();
                update.Step = step;
                update.Detail = detail;
                update.Percent = percent;
                update.State = state;
                progress(update);
            }
            catch
            {
                // Progress UI must never break the uninstall.
            }
        }

        internal static Result RunAllScrub(Logger log, Action<UninstallProgressUpdate> progress = null)
        {
            log = log ?? Logger.Disabled();
            Result result = new Result();
            List<string> problems = new List<string>();

            log.Info("开始清理所有版本的 Office（C2R / MSI / UWP，AIO 全量流程）");

            Result c2r = Run(false, log, progress);
            if (!c2r.Success && IsC2RPresent())
            {
                problems.Add("C2R 卸载存在问题: " + c2r.Message.Replace("\r\n", " "));
            }
            if (c2r.RebootRequired)
            {
                result.RebootRequired = true;
            }

            int problemsBefore = problems.Count;
            Report(progress, "卸载 MSI 版 Office", "正在枚举 MSI 版 Office…", 45, 1);
            UninstallMsiOffice(problems, log, result, progress);
            Report(progress, "卸载 MSI 版 Office",
                problems.Count > problemsBefore ? "部分 MSI 卸载失败，详见日志" : "MSI 版 Office 处理完成", 60,
                problems.Count > problemsBefore ? 3 : 2);

            Report(progress, "清理 UWP Office", "正在清理 Microsoft Store 版 Office…", 65, 1);
            RemoveUwpOffice(log);
            Report(progress, "清理 UWP Office", "UWP Office 清理完成", 70, 2);

            problemsBefore = problems.Count;
            Report(progress, "清理许可证与系统残留", "清理许可证、服务、计划任务、注册表和文件…", 75, 1);
            Cleanup(problems, log, result);
            Report(progress, "清理许可证与系统残留",
                problems.Count > problemsBefore ? "清理完成（部分失败）" : "清理完成", 88,
                problems.Count > problemsBefore ? 3 : 2);

            problemsBefore = problems.Count;
            Report(progress, "清理旧版 Office 残留", "清理旧版注册表、目录和 MSOCache…", 92, 1);
            CleanLegacyOffice(problems, log);
            Report(progress, "清理旧版 Office 残留",
                problems.Count > problemsBefore ? "清理完成（部分失败）" : "清理完成", 100,
                problems.Count > problemsBefore ? 3 : 2);

            if (IsC2RPresent())
            {
                result.RebootRequired = true;
                problems.Add("清理后仍检测到 ClickToRun 注册表，可能需要重启或手动检查");
            }

            result.Success = problems.Count == 0;
            result.Message = result.Success
                ? (result.RebootRequired
                    ? "全部 Office 已卸载并清理，需要重启系统完成残留删除。"
                    : "全部 Office 已通过 AIO 流程卸载并清理残留。")
                : "AIO 全部卸载完成，但有以下问题：\r\n- " + string.Join("\r\n- ", problems.ToArray());
            log.Info(result.Message.Replace("\r\n", " "));
            return result;
        }

        /// <summary>通过 Windows Installer COM 枚举 MSI 版 Office 并静默卸载。</summary>
        private static void UninstallMsiOffice(List<string> problems, Logger log, Result result, Action<UninstallProgressUpdate> progress)
        {
            List<KeyValuePair<string, string>> products = FindMsiOfficeProducts(log);
            if (products.Count == 0)
            {
                log.Info("未检测到 MSI 版 Office");
                return;
            }
            string logDir = Path.Combine(Path.GetTempPath(), "OfficeGO");
            try { Directory.CreateDirectory(logDir); } catch { }
            int index = 0;
            foreach (KeyValuePair<string, string> product in products)
            {
                index++;
                Report(progress, "卸载 MSI 版 Office",
                    "正在卸载 " + product.Value + " (" + index + "/" + products.Count + ")",
                    45 + (14 * (index - 1) / Math.Max(1, products.Count)), 1);
                string code = product.Key;
                if (!code.StartsWith("{", StringComparison.Ordinal))
                {
                    code = "{" + code + "}";
                }
                string msiLog = Path.Combine(logDir,
                    "msi-uninstall-" + code.Replace("{", "").Replace("}", "").Replace("-", "") + ".log");
                string args = "/x " + code + " /qn REBOOT=ReallySuppress NOREMOVESPAWN=True /l*v \"" + msiLog + "\"";
                log.Info("卸载 MSI Office: " + product.Value + " (" + code + ")");
                int exitCode = RunProcess("msiexec.exe", args, log, 30 * 60 * 1000);
                log.Info("msiexec 退出码: " + exitCode + "，日志: " + msiLog);
                if (exitCode == 0 || exitCode == 1605)
                {
                    continue;
                }
                if (exitCode == 3010 || exitCode == 1641)
                {
                    result.RebootRequired = true;
                    continue;
                }
                problems.Add("MSI 卸载失败 " + product.Value + " (" + code + "): " + exitCode);
            }
        }

        private static List<KeyValuePair<string, string>> FindMsiOfficeProducts(Logger log)
        {
            List<KeyValuePair<string, string>> result = new List<KeyValuePair<string, string>>();
            try
            {
                Type installerType = Type.GetTypeFromProgID("WindowsInstaller.Installer");
                if (installerType == null)
                {
                    log.Warn("Windows Installer COM 不可用，跳过 MSI Office 检测");
                    return result;
                }
                object installer = Activator.CreateInstance(installerType);
                try
                {
                    object productsObj = installerType.InvokeMember("Products",
                        BindingFlags.GetProperty, null, installer, null);
                    Array products = productsObj as Array;
                    if (products == null)
                    {
                        return result;
                    }
                    HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (object item in products)
                    {
                        string code = Convert.ToString(item);
                        if (string.IsNullOrWhiteSpace(code) || !seen.Add(code))
                        {
                            continue;
                        }
                        string name = GetMsiProductInfo(installerType, installer, code, "ProductName");
                        string version = GetMsiProductInfo(installerType, installer, code, "VersionString");
                        if (IsMsiOfficeProduct(name, version))
                        {
                            result.Add(new KeyValuePair<string, string>(code, name));
                            log.Info("检测到 MSI Office: " + name + " " + version + " (" + code + ")");
                        }
                    }
                }
                finally
                {
                    try { Marshal.FinalReleaseComObject(installer); } catch { }
                }
            }
            catch (Exception ex)
            {
                log.Warn("枚举 MSI 产品失败: " + ex.Message);
            }
            return result;
        }

        private static string GetMsiProductInfo(Type installerType, object installer, string productCode, string property)
        {
            try
            {
                object value = installerType.InvokeMember("ProductInfo",
                    BindingFlags.GetProperty, null, installer, new object[] { productCode, property });
                return Convert.ToString(value);
            }
            catch
            {
                try
                {
                    object value = installerType.InvokeMember("ProductInfo",
                        BindingFlags.InvokeMethod, null, installer, new object[] { productCode, property });
                    return Convert.ToString(value);
                }
                catch
                {
                    return string.Empty;
                }
            }
        }

        private static bool IsMsiOfficeProduct(string name, string version)
        {
            if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(version))
            {
                return false;
            }
            // Do not limit by major version: clean every MSI Office version
            // (2000/XP/2003/2007/2010/2013/2016) that can be enumerated.
            string n = name.Trim().ToLowerInvariant();
            return n.Contains("microsoft office") ||
                   n.StartsWith("microsoft visio") ||
                   n.StartsWith("microsoft project") ||
                   n.StartsWith("microsoft word") ||
                   n.StartsWith("microsoft excel") ||
                   n.StartsWith("microsoft powerpoint") ||
                   n.StartsWith("microsoft outlook") ||
                   n.StartsWith("microsoft access") ||
                   n.StartsWith("microsoft publisher") ||
                   n.StartsWith("microsoft onenote") ||
                   n.StartsWith("microsoft lync") ||
                   n.StartsWith("microsoft skype for business");
        }

        private static void RemoveUwpOffice(Logger log)
        {
            const string script = "Get-AppxPackage -Name 'Microsoft.Office*' -ErrorAction SilentlyContinue | " +
                "Remove-AppxPackage -ErrorAction SilentlyContinue; " +
                "Get-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue | " +
                "Where-Object { $_.DisplayName -like 'Microsoft.Office*' } | " +
                "Remove-AppxProvisionedPackage -Online -ErrorAction SilentlyContinue";
            log.Info("清理 UWP Office 应用");
            RunProcess("powershell.exe",
                "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command \"" + script + "\"",
                log, 5 * 60 * 1000);
        }

        private static void CleanLegacyOffice(List<string> problems, Logger log)
        {
            string[] versions = { "9.0", "10.0", "11.0", "12.0", "14.0", "15.0", "16.0" };
            foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    foreach (string version in versions)
                    {
                        try
                        {
                            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
                            {
                                baseKey.DeleteSubKeyTree(@"SOFTWARE\Microsoft\Office\" + version, false);
                            }
                        }
                        catch { }
                    }
                }
            }

            List<string> dirs = new List<string>();
            string pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            string pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            string common = Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFiles);
            string common86 = Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFilesX86);
            foreach (string baseDir in new[] { pf, pf86 })
            {
                if (string.IsNullOrEmpty(baseDir)) continue;
                foreach (string ver in new[] { "Office9", "Office10", "Office11", "Office12", "Office14", "Office15", "Office16" })
                {
                    dirs.Add(Path.Combine(baseDir, "Microsoft Office", ver));
                }
            }
            foreach (string baseDir in new[] { common, common86 })
            {
                if (string.IsNullOrEmpty(baseDir)) continue;
                foreach (string ver in new[] { "OFFICE9", "OFFICE10", "OFFICE11", "OFFICE12", "OFFICE14", "OFFICE15", "OFFICE16" })
                {
                    dirs.Add(Path.Combine(baseDir, "Microsoft Shared", ver));
                }
            }
            try
            {
                string systemRoot = Path.GetPathRoot(Environment.SystemDirectory);
                if (!string.IsNullOrEmpty(systemRoot))
                {
                    dirs.Add(Path.Combine(systemRoot, "MSOCache"));
                }
            }
            catch { }
            foreach (string dir in dirs)
            {
                try
                {
                    if (Directory.Exists(dir))
                    {
                        Directory.Delete(dir, true);
                        log.Info("删除旧版 Office 目录: " + dir);
                    }
                }
                catch (Exception ex)
                {
                    log.Warn("删除旧版 Office 目录失败: " + dir + " | " + ex.Message);
                    problems.Add("无法删除目录 " + dir + "（可能被占用）");
                }
            }
            log.Info("旧版 Office 注册表/目录清理结束");
        }

        private static string RewriteUninstallCommand(string command)
        {
            const string marker = " productstoremove=";
            int index = command.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            string rewritten = command;
            if (index >= 0)
            {
                string left = command.Substring(0, index);
                string rest = command.Substring(index + marker.Length).TrimStart();
                string trailing = string.Empty;
                if (rest.StartsWith("\""))
                {
                    int close = rest.IndexOf('"', 1);
                    if (close > 0)
                    {
                        trailing = rest.Substring(close + 1);
                    }
                }
                else
                {
                    int space = rest.IndexOf(' ');
                    if (space >= 0)
                    {
                        trailing = rest.Substring(space);
                    }
                }
                rewritten = left + " productstoremove=\"AllProducts\"" + trailing;
            }
            if (rewritten.IndexOf("displaylevel=", StringComparison.OrdinalIgnoreCase) < 0)
            {
                rewritten += " displaylevel=\"false\"";
            }
            return rewritten;
        }

        private static bool SplitCommand(string command, out string executable, out string arguments)
        {
            executable = null;
            arguments = string.Empty;
            if (string.IsNullOrWhiteSpace(command))
            {
                return false;
            }
            string value = command.Trim();
            if (value.StartsWith("\""))
            {
                int close = value.IndexOf('"', 1);
                if (close < 0)
                {
                    return false;
                }
                executable = value.Substring(1, close - 1);
                arguments = value.Substring(close + 1).Trim();
                return true;
            }
            int exeIndex = value.IndexOf(".exe", StringComparison.OrdinalIgnoreCase);
            if (exeIndex < 0)
            {
                return false;
            }
            executable = value.Substring(0, exeIndex + 4);
            arguments = value.Substring(exeIndex + 4).Trim();
            return true;
        }

        private static void Cleanup(List<string> problems, Logger log, Result result)
        {
            KillOfficeProcesses(log);
            KillOfficeProcessesByPath(log);
            StopService("ClickToRunSvc", log);
            StopService("OfficeSvc", log);
            foreach (string task in C2RTasks)
            {
                DeleteTask(task, log);
            }

            CleanActivationInfo(log);
            CleanSspRegistry(log);
            ClearOfficeUserSettings(log);

            DeleteClickToRunRegistry(log);
            DeleteArpEntries(log);
            ClearShellIntegration(log);
            RegWipe(log);
            DeleteShortcuts(log);
            DeleteFiles(log, problems);
            RefreshDesktop(log);

            log.Info("彻底清理结束");
        }

        private static readonly string[] HelperProcesses =
        {
            "appvshnotify", "integratedoffice", "integrator", "firstrun", "communicator",
            "OneNoteM", "mavinject32", "perfboost", "roamingoffice", "officeclicktorun",
            "officeondemand", "OfficeC2RClient"
        };

        private static void KillOfficeProcesses(Logger log)
        {
            foreach (string name in HelperProcesses)
            {
                KillProcessByName(name, log);
            }
            foreach (string name in OfficeProcesses)
            {
                try
                {
                    foreach (Process process in Process.GetProcessesByName(name))
                    {
                        try
                        {
                            process.Kill();
                            log.Info("结束进程: " + name);
                        }
                        catch { }
                        finally { process.Dispose(); }
                    }
                }
                catch { }
            }
        }

        private static void StopService(string name, Logger log)
        {
            try
            {
                RunProcess("sc.exe", "stop " + name, log, 30000);
                RunProcess("sc.exe", "delete " + name, log, 30000);
                log.Info("删除服务: " + name);
            }
            catch { }
        }

        private static void DeleteTask(string name, Logger log)
        {
            try
            {
                RunProcess("schtasks.exe", "/Delete /TN \"" + name + "\" /F", log, 30000);
                log.Info("删除计划任务: " + name);
            }
            catch { }
        }

        private static void CleanLicenses(Logger log)
        {
            CleanLicensesFrom("SoftwareLicensingProduct", log, true);
            // Win7 / legacy OSPP store; harmless to attempt on newer systems.
            CleanLicensesFrom("OfficeSoftwareProtectionProduct", log, false);
        }

        private static void CleanLicensesFrom(string table, Logger log, bool warn)
        {
            try
            {
                string query = "SELECT ID, ProductKeyID FROM " + table + " " +
                               "WHERE ApplicationId = '0ff1ce15-a989-479d-af46-f275c6370663' " +
                               "AND PartialProductKey IS NOT NULL";
                ManagementObjectSearcher searcher = new ManagementObjectSearcher(query);
                foreach (ManagementObject item in searcher.Get())
                {
                    try
                    {
                        object keyId = item["ProductKeyID"];
                        if (keyId != null)
                        {
                            item.InvokeMethod("UninstallProductKey", new object[] { keyId });
                            log.Info("移除 Office 许可证: " + Convert.ToString(item["ID"]));
                        }
                    }
                    catch (Exception ex)
                    {
                        log.Warn("移除 Office 许可证失败: " + ex.Message);
                    }
                    finally { item.Dispose(); }
                }
                searcher.Dispose();
            }
            catch (Exception ex)
            {
                if (warn)
                {
                    log.Warn("清理 SPP Office 许可证失败: " + ex.Message);
                }
                else
                {
                    log.Debug("清理 OSPP Office 许可证跳过: " + ex.Message);
                }
            }
        }

        private static void DeleteClickToRunRegistry(Logger log)
        {
            foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    foreach (string subKey in ClickToRunKeys)
                    {
                        try
                        {
                            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
                            {
                                baseKey.DeleteSubKeyTree(subKey, false);
                            }
                        }
                        catch { }
                    }
                }
            }
            log.Info("已清理 ClickToRun 注册表");
        }

        private static void DeleteArpEntries(Logger log)
        {
            string[] roots =
            {
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
                @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"
            };
            foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                foreach (string root in roots)
                {
                    try
                    {
                        using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, RegistryView.Default))
                        using (RegistryKey key = baseKey.OpenSubKey(root))
                        {
                            if (key == null)
                            {
                                continue;
                            }
                            foreach (string name in key.GetSubKeyNames())
                            {
                                try
                                {
                                    using (RegistryKey item = key.OpenSubKey(name))
                                    {
                                        if (item == null)
                                        {
                                            continue;
                                        }
                                        string uninstall = Convert.ToString(item.GetValue("UninstallString") ?? string.Empty);
                                        if (uninstall.IndexOf("OfficeClickToRun.exe", StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            key.DeleteSubKeyTree(name, false);
                                            log.Info("删除 ARP 项: " + name);
                                        }
                                    }
                                }
                                catch { }
                            }
                        }
                    }
                    catch { }
                }
            }
        }

        private static void DeleteFiles(Logger log, List<string> problems)
        {
            List<string> directories = new List<string>();
            List<string> files = new List<string>();
            bool c2rFolders = false;
            foreach (string programFiles in new[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
            })
            {
                if (string.IsNullOrEmpty(programFiles))
                {
                    continue;
                }
                string office = Path.Combine(programFiles, "Microsoft Office");
                directories.Add(Path.Combine(office, "root"));
                directories.Add(Path.Combine(office, "Office16"));
                directories.Add(Path.Combine(office, "Office15"));
                directories.Add(Path.Combine(office, "PackageManifests"));
                directories.Add(Path.Combine(office, "PackageSunrisePolicies"));
                directories.Add(Path.Combine(programFiles, "Microsoft Office 15"));
                directories.Add(Path.Combine(programFiles, "Microsoft Office 16"));
                files.Add(Path.Combine(office, "AppXManifest.xml"));
                files.Add(Path.Combine(office, "FileSystemMetadata.xml"));
                if (Directory.Exists(Path.Combine(programFiles, "Microsoft Office 15")) ||
                    Directory.Exists(Path.Combine(programFiles, "Microsoft Office 16")) ||
                    Directory.Exists(Path.Combine(office, "PackageManifests")))
                {
                    c2rFolders = true;
                }
            }
            string common = Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFiles);
            string commonX86 = Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFilesX86);
            if (!string.IsNullOrEmpty(common))
            {
                directories.Add(Path.Combine(common, "microsoft shared", "ClickToRun"));
            }
            if (!string.IsNullOrEmpty(commonX86))
            {
                directories.Add(Path.Combine(commonX86, "microsoft shared", "ClickToRun"));
                directories.Add(Path.Combine(commonX86, "Microsoft Office 15"));
                directories.Add(Path.Combine(commonX86, "Microsoft Office 16"));
            }
            string programData = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            directories.Add(Path.Combine(programData, "Microsoft", "ClickToRun"));
            directories.Add(Path.Combine(programData, "Microsoft", "Office", "FFPackageLocker"));
            directories.Add(Path.Combine(programData, "Microsoft", "Office", "ClickToRunPackageLocker"));
            directories.Add(Path.Combine(programData, "Microsoft", "Office", "Heartbeat"));
            directories.Add(Path.Combine(localAppData, "Microsoft", "Office", "Licenses"));
            files.Add(Path.Combine(programData, "Microsoft", "Office", "FFPackageLocker"));
            files.Add(Path.Combine(programData, "Microsoft", "Office", "FFStatePBLocker"));
            string userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            if (!string.IsNullOrEmpty(userProfile))
            {
                directories.Add(Path.Combine(userProfile, "Microsoft Office"));
                directories.Add(Path.Combine(userProfile, "Microsoft Office 15"));
                directories.Add(Path.Combine(userProfile, "Microsoft Office 16"));
            }

            if (c2rFolders)
            {
                // Mirror FileWipe: Explorer can hold C2R files open, so close
                // it and the MSI helper processes before deleting.
                KillProcessByName("explorer", log);
                KillProcessByName("msiexec", log);
                KillProcessByName("ose", log);
            }

            List<string> emptyCandidates = new List<string>();
            foreach (string dir in directories)
            {
                try
                {
                    if (Directory.Exists(dir))
                    {
                        Directory.Delete(dir, true);
                        log.Info("删除目录: " + dir);
                    }
                }
                catch (Exception ex)
                {
                    log.Warn("删除目录失败: " + dir + " | " + ex.Message);
                    problems.Add("无法删除目录 " + dir + "（可能被占用，请重启后重试）");
                    ScheduleDeleteForReboot(dir, log);
                }
            }
            foreach (string file in files)
            {
                try
                {
                    if (File.Exists(file))
                    {
                        File.Delete(file);
                        log.Info("删除文件: " + file);
                        string parent = Path.GetDirectoryName(file);
                        if (!string.IsNullOrEmpty(parent))
                        {
                            emptyCandidates.Add(parent);
                        }
                    }
                }
                catch (Exception ex)
                {
                    log.Warn("删除文件失败: " + file + " | " + ex.Message);
                    ScheduleDeleteForReboot(file, log);
                }
            }

            if (c2rFolders)
            {
                RestoreExplorer(log);
            }

            DeleteEmptyFolders(directories, emptyCandidates, log);
        }

        // IsC2R markers from OfficeScrubber's OffScrubC2R.vbs.
        private static readonly string[] OfficeC2RMarkers =
        {
            @"\root\office1",
            @"microsoft office\root\",
            @"microsoft office 15",
            @"microsoft office 16",
            @"\microsoft shared\clicktorun",
            @"\microsoft office\packagemanifests",
            @"\microsoft office\packagesunrisepolicies"
        };

        private static readonly string[] OfficeMsiSkuTokens =
        {
            "007E", "008F", "008C", "24E1", "237A", "00DD"
        };

        private static readonly string[] UnpinVerbs =
        {
            "unpin from taskbar", "unpin from start menu",
            "von taskleiste lösen", "vom startmenü lösen",
            "détacher du barre des tâches", "détacher de la barre des tâches",
            "désépingler du menu démarrer", "supprimer du menu démarrer",
            "détacher du menu démarrer", "détacher de la menu démarrer",
            "desanclar de la barra de tareas",
            "ta bort från aktivitetsfältet",
            "frigør fra proceslinje", "frigør fra proceslinjen",
            "odepnout z hlavního panelu", "odepnout z nabídky start",
            "van de taakbalk losmaken", "van het menu start losmaken",
            "losmaken van menu start",
            "poista kiinnitys tehtäväpalkista", "poista kiinnitys käynnistä-valikosta",
            "rimuovi dalla barra delle applicazioni",
            "irrota aloitusvalikosta",
            "从「开始」菜单解锁", "從 [開始] 功能表取消釘選",
            "タスク バーに表示しない(K)", "작업 표시줄에서 제거(K)",
            "Открепить от панели задач", "Ξεκαρφίτσωμα από το μενού Έναρξη",
            "בטל הצמדה לתפריט התחלה",
            "从任务栏取消固定", "从开始菜单取消固定"
        };

        /// <summary>
        /// Port of OfficeScrubber's CleanShortcuts: recursively scan the
        /// all-users folder (ProgramData) and every user profile for .lnk
        /// files, decide by the shortcut target whether it belongs to Office
        /// (C2R install paths or an Office MSI product code), unpin it from the
        /// taskbar/Start Menu and delete it, then remove empty folders.
        /// </summary>
        private static void DeleteShortcuts(Logger log)
        {
            List<string> roots = new List<string>();
            string allUsers = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
            if (!string.IsNullOrEmpty(allUsers) && Directory.Exists(allUsers))
            {
                roots.Add(allUsers);
            }
            string profiles = ProfilesDirectory();
            if (!string.IsNullOrEmpty(profiles) && Directory.Exists(profiles))
            {
                roots.Add(profiles);
            }

            HashSet<string> visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string root in roots)
            {
                ScanShortcuts(root, log, visited);
            }
            RefreshDesktop(log);
        }

        private static string ProfilesDirectory()
        {
            try
            {
                using (RegistryKey key = Registry.LocalMachine.OpenSubKey(
                    @"SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList"))
                {
                    if (key != null)
                    {
                        string value = key.GetValue("ProfilesDirectory") as string;
                        if (!string.IsNullOrEmpty(value))
                        {
                            return Environment.ExpandEnvironmentVariables(value);
                        }
                    }
                }
            }
            catch
            {
                // Fall through to the default location.
            }
            string userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            return string.IsNullOrEmpty(userProfile) ? null : Path.GetDirectoryName(userProfile);
        }

        private static void ScanShortcuts(string folder, Logger log, HashSet<string> visited)
        {
            if (string.IsNullOrEmpty(folder) || !visited.Add(folder))
            {
                return;
            }
            DirectoryInfo info;
            try
            {
                info = new DirectoryInfo(folder);
                if (!info.Exists)
                {
                    return;
                }
                // Skip reparse points (junctions such as "Application Data") so
                // the walk cannot loop.
                if ((info.Attributes & FileAttributes.ReparsePoint) != 0)
                {
                    return;
                }
            }
            catch
            {
                return;
            }

            try
            {
                foreach (FileInfo file in info.EnumerateFiles("*.lnk"))
                {
                    if (file.FullName.IndexOf("recentplaces", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        continue;
                    }
                    HandleShortcut(file, log);
                }
            }
            catch
            {
                // Access errors: keep scanning the rest.
            }

            try
            {
                foreach (DirectoryInfo child in info.EnumerateDirectories())
                {
                    ScanShortcuts(child.FullName, log, visited);
                }
            }
            catch
            {
                // Access errors: skip the remaining children.
            }
        }

        private static void HandleShortcut(FileInfo file, Logger log)
        {
            string target = ReadShortcutTarget(file.FullName);
            if (string.IsNullOrEmpty(target) || !IsOfficeShortcutTarget(target))
            {
                return;
            }

            // The unpin verb only exists while the target is valid; after the
            // uninstall, retarget to notepad so the link can still be unpinned.
            if (!File.Exists(target))
            {
                string windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
                if (string.IsNullOrEmpty(windows))
                {
                    windows = @"C:\Windows";
                }
                RetargetShortcut(file.FullName, Path.Combine(windows, "notepad.exe"));
            }

            UnpinShortcut(file.FullName, log);

            try
            {
                File.Delete(file.FullName);
                log.Info("删除快捷方式: " + file.FullName);
                DeleteEmptyShortcutFolder(file.Directory, log);
            }
            catch (Exception ex)
            {
                log.Warn("删除快捷方式失败: " + file.FullName + " | " + ex.Message);
            }
        }

        private static bool IsOfficeShortcutTarget(string target)
        {
            if (string.IsNullOrEmpty(target))
            {
                return false;
            }
            int brace = target.IndexOf('{');
            if (brace >= 0)
            {
                // Windows Installer shortcut: target embeds the product code.
                if (target.Length - brace < 38)
                {
                    return false;
                }
                return IsOfficeMsiProductCode(target.Substring(brace, 38));
            }
            foreach (string marker in OfficeC2RMarkers)
            {
                if (target.IndexOf(marker, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        private static bool IsOfficeMsiProductCode(string code)
        {
            if (string.IsNullOrEmpty(code) || code.Length != 38)
            {
                return false;
            }
            string upper = code.ToUpperInvariant();
            if (!upper.EndsWith("0000000FF1CE}", StringComparison.Ordinal))
            {
                return false;
            }
            int major;
            if (!int.TryParse(upper.Substring(3, 2), NumberStyles.None, CultureInfo.InvariantCulture, out major) ||
                major <= 14)
            {
                return false;
            }
            string sku = upper.Substring(10, 4);
            foreach (string token in OfficeMsiSkuTokens)
            {
                if (sku == token)
                {
                    return true;
                }
            }
            return false;
        }

        private static string ReadShortcutTarget(string linkPath)
        {
            object shell = null;
            object shortcut = null;
            try
            {
                Type shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null)
                {
                    return null;
                }
                shell = Activator.CreateInstance(shellType);
                shortcut = shellType.InvokeMember(
                    "CreateShortcut", BindingFlags.InvokeMethod, null, shell,
                    new object[] { linkPath });
                object target = shortcut.GetType().InvokeMember(
                    "TargetPath", BindingFlags.GetProperty, null, shortcut, null);
                return target as string;
            }
            catch (Exception)
            {
                return null;
            }
            finally
            {
                ReleaseCom(shortcut);
                ReleaseCom(shell);
            }
        }

        private static void RetargetShortcut(string linkPath, string newTarget)
        {
            object shell = null;
            object shortcut = null;
            try
            {
                Type shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null)
                {
                    return;
                }
                shell = Activator.CreateInstance(shellType);
                shortcut = shellType.InvokeMember(
                    "CreateShortcut", BindingFlags.InvokeMethod, null, shell,
                    new object[] { linkPath });
                shortcut.GetType().InvokeMember(
                    "TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { newTarget });
                shortcut.GetType().InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
            }
            catch (Exception)
            {
                // Best effort; unpin will simply not find a verb.
            }
            finally
            {
                ReleaseCom(shortcut);
                ReleaseCom(shell);
            }
        }

        /// <summary>Invokes the "unpin from taskbar/Start Menu" shell verb, if present.</summary>
        private static void UnpinShortcut(string linkPath, Logger log)
        {
            object shellApp = null;
            object folder = null;
            object item = null;
            object verbs = null;
            try
            {
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null)
                {
                    return;
                }
                shellApp = Activator.CreateInstance(shellType);
                string dir = Path.GetDirectoryName(linkPath);
                if (string.IsNullOrEmpty(dir))
                {
                    return;
                }
                folder = shellType.InvokeMember(
                    "NameSpace", BindingFlags.InvokeMethod, null, shellApp, new object[] { dir });
                if (folder == null)
                {
                    return;
                }
                item = folder.GetType().InvokeMember(
                    "ParseName", BindingFlags.InvokeMethod, null, folder,
                    new object[] { Path.GetFileName(linkPath) });
                if (item == null)
                {
                    return;
                }
                verbs = item.GetType().InvokeMember("Verbs", BindingFlags.InvokeMethod, null, item, null);
                if (verbs == null)
                {
                    return;
                }
                int count = Convert.ToInt32(verbs.GetType().InvokeMember(
                    "Count", BindingFlags.GetProperty, null, verbs, null));
                for (int i = 0; i < count; i++)
                {
                    object verb = null;
                    try
                    {
                        verb = verbs.GetType().InvokeMember(
                            "Item", BindingFlags.InvokeMethod, null, verbs, new object[] { i });
                        if (verb == null)
                        {
                            continue;
                        }
                        object raw = verb.GetType().InvokeMember(
                            "Name", BindingFlags.GetProperty, null, verb, null);
                        string text = (raw as string ?? string.Empty).Replace("&", string.Empty).Trim();
                        if (IsUnpinVerb(text))
                        {
                            verb.GetType().InvokeMember("DoIt", BindingFlags.InvokeMethod, null, verb, null);
                            log.Info("取消固定快捷方式: " + linkPath);
                        }
                    }
                    finally
                    {
                        ReleaseCom(verb);
                    }
                }
            }
            catch (Exception ex)
            {
                log.Debug("取消固定失败: " + linkPath + " | " + ex.Message);
            }
            finally
            {
                ReleaseCom(verbs);
                ReleaseCom(item);
                ReleaseCom(folder);
                ReleaseCom(shellApp);
            }
        }

        private static bool IsUnpinVerb(string text)
        {
            string lower = (text ?? string.Empty).ToLowerInvariant();
            foreach (string verb in UnpinVerbs)
            {
                if (lower == verb)
                {
                    return true;
                }
            }
            return lower.Contains("unpin") || lower.Contains("取消固定") ||
                   lower.Contains("取消釘選");
        }

        private static void DeleteEmptyShortcutFolder(DirectoryInfo dir, Logger log)
        {
            try
            {
                while (dir != null && dir.Exists)
                {
                    string name = dir.Name;
                    if (name.Equals("Desktop", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("Programs", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("Start Menu", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("TaskBar", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("Users", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("ProgramData", StringComparison.OrdinalIgnoreCase))
                    {
                        return;
                    }
                    bool empty = true;
                    foreach (FileSystemInfo unused in dir.EnumerateFileSystemInfos())
                    {
                        empty = false;
                        break;
                    }
                    if (!empty)
                    {
                        return;
                    }
                    DirectoryInfo parent = dir.Parent;
                    string fullPath = dir.FullName;
                    dir.Delete(false);
                    log.Info("删除空快捷方式目录: " + fullPath);
                    dir = parent;
                }
            }
            catch
            {
                // Best effort.
            }
        }

        private static void ReleaseCom(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                try
                {
                    Marshal.ReleaseComObject(obj);
                }
                catch
                {
                    // Ignore release failures.
                }
            }
        }

        private static bool IsC2RPresent()
        {
            return !string.IsNullOrEmpty(ReadC2RValue("ProductReleaseIds")) ||
                   !string.IsNullOrEmpty(ReadC2RValue("VersionToReport"));
        }

        private static string ReadC2RValue(string name)
        {
            string[] keys =
            {
                @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                @"SOFTWARE\Microsoft\Office\16.0\ClickToRun\Configuration",
                @"SOFTWARE\Microsoft\Office\15.0\ClickToRun\Configuration"
            };
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                foreach (string subKey in keys)
                {
                    try
                    {
                        using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                        using (RegistryKey key = baseKey.OpenSubKey(subKey))
                        {
                            if (key != null)
                            {
                                string value = Convert.ToString(key.GetValue(name) ?? string.Empty);
                                if (!string.IsNullOrWhiteSpace(value))
                                {
                                    return value.Trim();
                                }
                            }
                        }
                    }
                    catch { }
                }
            }
            return null;
        }

        private static string FindArpUninstallCommand()
        {
            string[] roots =
            {
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
                @"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"
            };
            foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                foreach (string root in roots)
                {
                    try
                    {
                        using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, RegistryView.Default))
                        using (RegistryKey key = baseKey.OpenSubKey(root))
                        {
                            if (key == null)
                            {
                                continue;
                            }
                            foreach (string name in key.GetSubKeyNames())
                            {
                                try
                                {
                                    using (RegistryKey item = key.OpenSubKey(name))
                                    {
                                        if (item == null)
                                        {
                                            continue;
                                        }
                                        string cmd = Convert.ToString(item.GetValue("UninstallString") ?? string.Empty);
                                        if (cmd.IndexOf("OfficeClickToRun.exe", StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            return cmd;
                                        }
                                    }
                                }
                                catch { }
                            }
                        }
                    }
                    catch { }
                }
            }
            return null;
        }

        private static int RunProcess(string fileName, string arguments, Logger log, int timeoutMs)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo();
                info.FileName = fileName;
                info.Arguments = arguments;
                info.UseShellExecute = false;
                info.CreateNoWindow = true;
                using (Process process = Process.Start(info))
                {
                    if (process == null)
                    {
                        return -1;
                    }
                    ProcessTracker.Register(process);
                    try
                    {
                        if (!process.WaitForExit(timeoutMs))
                        {
                            try { process.Kill(); } catch { }
                            log.Warn("进程超时: " + fileName);
                            return -1;
                        }
                        return process.ExitCode;
                    }
                    finally
                    {
                        ProcessTracker.Unregister(process);
                    }
                }
            }
            catch (Exception ex)
            {
                log.Warn("启动进程失败: " + fileName + " | " + ex.Message);
                return -1;
            }
        }
    }
}
