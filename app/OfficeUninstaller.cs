using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Management;
using System.Reflection;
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
    internal static class OfficeUninstaller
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
            @"\Microsoft\Office\OfficeTelemetryAgentLogOn"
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

        internal static Result Run(bool clean, Logger log)
        {
            log = log ?? Logger.Disabled();
            Result result = new Result();
            List<string> problems = new List<string>();

            string arpCommand = FindArpUninstallCommand();
            bool installed = IsC2RPresent() || !string.IsNullOrEmpty(arpCommand);
            log.Info("卸载检测: " + DescribeInstalled() + (installed ? "" : " (未检测到 C2R)"));

            if (installed)
            {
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
                if (IsC2RPresent())
                {
                    problems.Add("卸载后仍检测到 ClickToRun 注册表，可能未完全卸载或需要重启");
                }
            }
            else if (!clean)
            {
                result.Success = false;
                result.Message = "未检测到已安装的 Click-to-Run Office。";
                return result;
            }

            if (clean)
            {
                log.Info("开始彻底清理 Office 残留");
                Cleanup(problems, log, result);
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

        internal static Result RunAllScrub(Logger log)
        {
            log = log ?? Logger.Disabled();
            Result result = new Result();
            string root = Path.Combine(Path.GetTempPath(), "OfficeGO", "OfficeScrubber");
            try
            {
                ExtractScrubber(root);
            }
            catch (Exception ex)
            {
                log.Error("释放 OfficeScrubber 脚本失败", ex);
                result.Message = "无法准备 OfficeScrubber 脚本：" + ex.Message;
                return result;
            }

            string cmdPath = Path.Combine(root, "OfficeScrubber.cmd");
            string logFile = Path.Combine(root, "scrubber.log");
            string arguments = "/c \"\"" + cmdPath + "\" /A -qedit > \"" + logFile + "\" 2>&1\"";
            log.Info("执行 OfficeScrubber Scrub ALL: " + cmdPath + " /A -qedit");
            int exitCode = RunProcess("cmd.exe", arguments, log, 2 * 60 * 60 * 1000);
            log.Info("OfficeScrubber 退出码: " + exitCode + "，日志: " + logFile);

            bool stillPresent = IsC2RPresent();
            result.RebootRequired = stillPresent;
            result.Success = exitCode == 0;
            if (exitCode != 0)
            {
                result.Message = "OfficeScrubber ALL 流程返回 " + exitCode + "。\r\n日志：" + logFile;
            }
            else if (stillPresent)
            {
                result.Message = "OfficeScrubber ALL 流程已执行，但仍检测到 ClickToRun 注册表，可能需要重启或检查日志。\r\n日志：" + logFile;
            }
            else
            {
                result.Message = "已通过 OfficeScrubber Scrub ALL 流程卸载并清理全部 Office。\r\n日志：" + logFile;
            }
            log.Info(result.Message.Replace("\r\n", " "));
            return result;
        }

        private static readonly string[] ScrubberScripts =
        {
            "OffScrubC2R.vbs", "OffScrub_O16msi.vbs", "OffScrub_O15msi.vbs",
            "OffScrub10.vbs", "OffScrub07.vbs", "OffScrub03.vbs", "CleanOffice.txt"
        };

        private static void ExtractScrubber(string root)
        {
            Directory.CreateDirectory(root);
            string bin = Path.Combine(root, "bin");
            Directory.CreateDirectory(bin);
            WriteResource("OfficeInstaller.Scrubber.OfficeScrubber.cmd",
                Path.Combine(root, "OfficeScrubber.cmd"));
            foreach (string name in ScrubberScripts)
            {
                WriteResource("OfficeInstaller.Scrubber.bin." + name,
                    Path.Combine(bin, name));
            }
        }

        private static void WriteResource(string resourceName, string path)
        {
            using (Stream input = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
            {
                if (input == null)
                {
                    throw new IOException("缺少内嵌资源: " + resourceName);
                }
                if (File.Exists(path) && new FileInfo(path).Length == input.Length)
                {
                    return;
                }
                using (FileStream output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    input.CopyTo(output);
                }
            }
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
            StopService("ClickToRunSvc", log);
            StopService("OfficeSvc", log);
            foreach (string task in C2RTasks)
            {
                DeleteTask(task, log);
            }

            CleanLicenses(log);

            DeleteClickToRunRegistry(log);
            DeleteArpEntries(log);
            DeleteFiles(log, problems);

            log.Info("彻底清理结束");
        }

        private static void KillOfficeProcesses(Logger log)
        {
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
            try
            {
                string query = "SELECT ID, ProductKeyID FROM SoftwareLicensingProduct " +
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
                log.Warn("清理 SPP Office 许可证失败: " + ex.Message);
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
                files.Add(Path.Combine(office, "AppXManifest.xml"));
                files.Add(Path.Combine(office, "FileSystemMetadata.xml"));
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
            }
            string programData = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            directories.Add(Path.Combine(programData, "Microsoft", "ClickToRun"));
            directories.Add(Path.Combine(programData, "Microsoft", "Office", "FFPackageLocker"));
            directories.Add(Path.Combine(programData, "Microsoft", "Office", "ClickToRunPackageLocker"));
            directories.Add(Path.Combine(programData, "Microsoft", "Office", "Heartbeat"));
            directories.Add(Path.Combine(localAppData, "Microsoft", "Office", "Licenses"));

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
                    }
                }
                catch (Exception ex)
                {
                    log.Warn("删除文件失败: " + file + " | " + ex.Message);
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
