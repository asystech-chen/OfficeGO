using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Management;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>
    /// Port of the remaining OfficeScrubber (OffScrubC2R.vbs / OfficeScrubber.cmd)
    /// stages: WI metadata guard, shell integration, C2R package integration,
    /// AppV keys, registry wipe, Windows Installer metadata, TypeLib
    /// registrations, reboot-pending deletion.
    /// </summary>
    internal static partial class OfficeUninstaller
    {
        private const string OfficeAppId = "0ff1ce15-a989-479d-af46-f275c6370663";
        private const string Office2010AppId = "59a52881-a989-479d-af46-f275c6370663";
        private const string SppKey = @"SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform";
        private const string OsppKey = @"SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform";
        private const string PendingRenameKey = @"SYSTEM\CurrentControlSet\Control\Session Manager";
        private const string PendingRenameValue = "PendingFileRenameOperations";

        private static readonly string[] ShellIntegrationKeys =
        {
            @"SOFTWARE\Classes\Protocols\Handler\osf",
            @"SOFTWARE\Classes\CLSID\{573FFD05-2805-47C2-BCE0-5F19512BEB8D}",
            @"SOFTWARE\Classes\CLSID\{8BA85C75-763B-4103-94EB-9470F12FE0F7}",
            @"SOFTWARE\Classes\CLSID\{CD55129A-B1A1-438E-A425-CEBC7DC684EE}",
            @"SOFTWARE\Classes\CLSID\{D0498E0A-45B7-42AE-A9AA-ABA463DBD3BF}",
            @"SOFTWARE\Classes\CLSID\{E768CD3B-BDDC-436D-9C13-E1B39CA257B1}",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers\Microsoft SPFS Icon Overlay 1 (ErrorConflict)",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers\Microsoft SPFS Icon Overlay 2 (SyncInProgress)",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers\Microsoft SPFS Icon Overlay 3 (InSync)",
            @"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers\Microsoft SPFS Icon Overlay 1 (ErrorConflict)",
            @"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers\Microsoft SPFS Icon Overlay 2 (SyncInProgress)",
            @"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Explorer\ShellIconOverlayIdentifiers\Microsoft SPFS Icon Overlay 3 (InSync)",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Browser Helper Objects\{31D09BA0-12F5-4CCE-BE8A-2923E76605DA}",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Browser Helper Objects\{B4F3A835-0E21-4959-BA22-42B3008E02FF}",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Browser Helper Objects\{D0498E0A-45B7-42AE-A9AA-ABA463DBD3BF}",
            @"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Explorer\Browser Helper Objects\{31D09BA0-12F5-4CCE-BE8A-2923E76605DA}",
            @"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Explorer\Browser Helper Objects\{B4F3A835-0E21-4959-BA22-42B3008E02FF}",
            @"SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Explorer\Browser Helper Objects\{D0498E0A-45B7-42AE-A9AA-ABA463DBD3BF}",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Desktop\NameSpace\{0875DCB6-C686-4243-9432-ADCCF0B9F2D7}",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Desktop\Namespace\{B28AA736-876B-46DA-B3A8-84C5E30BA492}",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\NetworkNeighborhood\Namespace\{46137B78-0EC3-426D-8B89-FF7C3A458B5E}",
            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\VolumeCaches\Microsoft Office Temp Files"
        };

        private static readonly string[] ShellIntegrationApprovedValues =
        {
            "{B28AA736-876B-46DA-B3A8-84C5E30BA492}", "{8B02D659-EBBB-43D7-9BBA-52CF22C5B025}",
            "{0875DCB6-C686-4243-9432-ADCCF0B9F2D7}", "{42042206-2D85-11D3-8CFF-005004838597}",
            "{993BE281-6695-4BA5-8A2A-7AACBFAAB69E}", "{C41662BB-1FA0-4CE0-8DC5-9B7F8279FF97}",
            "{506F4668-F13E-4AA1-BB04-B43203AB3CC0}", "{D66DC78C-4F61-447F-942B-3FB6980118CF}",
            "{46137B78-0EC3-426D-8B89-FF7C3A458B5E}", "{8BA85C75-763B-4103-94EB-9470F12FE0F7}",
            "{CD55129A-B1A1-438E-A425-CEBC7DC684EE}", "{D0498E0A-45B7-42AE-A9AA-ABA463DBD3BF}",
            "{E768CD3B-BDDC-436D-9C13-E1B39CA257B1}"
        };

        // ---- registry helpers ----

        private static void DeleteRegKey(RegistryHive hive, RegistryView view, string subKey, Logger log)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                {
                    root.DeleteSubKeyTree(subKey, false);
                }
            }
            catch (Exception ex)
            {
                log.Debug("删除注册表失败: " + subKey + " | " + ex.Message);
            }
        }

        private static void DeleteRegValue(RegistryHive hive, RegistryView view, string subKey, string name)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey(subKey, true))
                {
                    if (key != null)
                    {
                        key.DeleteValue(name, false);
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        private static string ReadRegString(RegistryHive hive, RegistryView view, string subKey, string name)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey(subKey, false))
                {
                    if (key == null)
                    {
                        return null;
                    }
                    return key.GetValue(name) as string;
                }
            }
            catch
            {
                return null;
            }
        }

        private static bool IsC2RValue(string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return false;
            }
            foreach (string marker in OfficeC2RMarkers)
            {
                if (value.IndexOf(marker, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        // ---- stage 0: Windows Installer metadata guard ----

        private static void EnsureValidWIMetadata(Logger log)
        {
            foreach (RegistryHive hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    string classes = hive == RegistryHive.CurrentUser
                        ? @"Software\Classes\Installer"
                        : @"SOFTWARE\Classes\Installer";
                    PruneInvalidInstallerKeys(hive, view, classes + @"\Products", log);
                    PruneInvalidInstallerKeys(hive, view, classes + @"\Components", log);
                    if (hive == RegistryHive.LocalMachine)
                    {
                        PruneInvalidInstallerKeys(hive, view,
                            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products", log);
                        PruneInvalidInstallerKeys(hive, view,
                            @"SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Components", log);
                    }
                }
            }
        }

        /// <summary>Removes subkeys whose name is not a 32-char compressed GUID.</summary>
        private static void PruneInvalidInstallerKeys(RegistryHive hive, RegistryView view, string path, Logger log)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey(path, true))
                {
                    if (key == null)
                    {
                        return;
                    }
                    foreach (string name in key.GetSubKeyNames())
                    {
                        if (name.Length == 32)
                        {
                            continue;
                        }
                        try
                        {
                            key.DeleteSubKeyTree(name, false);
                            log.Debug("清理无效 Installer 元数据: " + path + "\\" + name);
                        }
                        catch
                        {
                            // Best effort.
                        }
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        // ---- stage 1 helpers ----

        /// <summary>Port of ClearShellIntegrationReg.</summary>
        private static void ClearShellIntegration(Logger log)
        {
            foreach (string key in ShellIntegrationKeys)
            {
                DeleteRegKey(RegistryHive.LocalMachine, RegistryView.Registry64, key, log);
            }
            foreach (string value in ShellIntegrationApprovedValues)
            {
                DeleteRegValue(RegistryHive.LocalMachine, RegistryView.Registry64,
                    @"SOFTWARE\Microsoft\Windows\CurrentVersion\Shell Extensions\Approved", value);
            }
            log.Info("已清理 Office shell 集成注册表");
        }

        /// <summary>Port of the OSE service check in Uninstall (start mode/account).</summary>
        private static void FixOseService(Logger log)
        {
            try
            {
                using (ManagementObjectSearcher searcher = new ManagementObjectSearcher(
                    "SELECT * FROM Win32_Service WHERE Name LIKE 'ose%'"))
                {
                    foreach (ManagementObject item in searcher.Get())
                    {
                        try
                        {
                            string name = Convert.ToString(item["Name"]);
                            string startMode = Convert.ToString(item["StartMode"]);
                            if (string.Equals(startMode, "Disabled", StringComparison.OrdinalIgnoreCase))
                            {
                                item.InvokeMethod("ChangeStartMode", new object[] { "Manual" });
                                log.Info("OSE 服务改为手动启动: " + name);
                            }
                            string startName = Convert.ToString(item["StartName"]);
                            if (!string.IsNullOrEmpty(startName) &&
                                !string.Equals(startName, "LocalSystem", StringComparison.OrdinalIgnoreCase))
                            {
                                item.InvokeMethod("Change", new object[]
                                {
                                    null, null, null, null, null, null, "LocalSystem", ""
                                });
                                log.Info("OSE 服务启动账户改为 LocalSystem: " + name);
                            }
                        }
                        catch (Exception ex)
                        {
                            log.Warn("调整 OSE 服务失败: " + ex.Message);
                        }
                        finally
                        {
                            item.Dispose();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                log.Debug("检查 OSE 服务失败: " + ex.Message);
            }
        }

        private static List<KeyValuePair<string, string>> ReadC2RPackageInfo()
        {
            List<KeyValuePair<string, string>> result = new List<KeyValuePair<string, string>>();
            foreach (string subKey in new[]
            {
                @"SOFTWARE\Microsoft\Office\ClickToRun",
                @"SOFTWARE\Microsoft\Office\16.0\ClickToRun",
                @"SOFTWARE\Microsoft\Office\15.0\ClickToRun"
            })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    string folder = ReadRegString(RegistryHive.LocalMachine, view, subKey, "PackageFolder");
                    string guid = ReadRegString(RegistryHive.LocalMachine, view, subKey, "PackageGUID");
                    if (string.IsNullOrEmpty(folder) && string.IsNullOrEmpty(guid))
                    {
                        continue;
                    }
                    bool exists = false;
                    foreach (KeyValuePair<string, string> item in result)
                    {
                        if (string.Equals(item.Key, folder ?? string.Empty, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(item.Value, guid ?? string.Empty, StringComparison.OrdinalIgnoreCase))
                        {
                            exists = true;
                            break;
                        }
                    }
                    if (!exists)
                    {
                        result.Add(new KeyValuePair<string, string>(folder ?? string.Empty, guid ?? string.Empty));
                    }
                }
            }
            return result;
        }

        /// <summary>Port of the integrator /U + C2RManifest cleanup after uninstall.</summary>
        private static void RemoveC2RIntegration(string packageFolder, string packageGuid, Logger log)
        {
            List<KeyValuePair<string, string>> packages = new List<KeyValuePair<string, string>>();
            if (!string.IsNullOrEmpty(packageFolder) || !string.IsNullOrEmpty(packageGuid))
            {
                packages.Add(new KeyValuePair<string, string>(packageFolder ?? string.Empty, packageGuid ?? string.Empty));
            }
            foreach (KeyValuePair<string, string> item in ReadC2RPackageInfo())
            {
                bool exists = false;
                foreach (KeyValuePair<string, string> known in packages)
                {
                    if (string.Equals(known.Key, item.Key, StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(known.Value, item.Value, StringComparison.OrdinalIgnoreCase))
                    {
                        exists = true;
                        break;
                    }
                }
                if (!exists)
                {
                    packages.Add(item);
                }
            }

            foreach (KeyValuePair<string, string> package in packages)
            {
                string folder = package.Key;
                string guid = package.Value;
                if (string.IsNullOrEmpty(folder))
                {
                    continue;
                }
                try
                {
                    string integration = Path.Combine(folder, "root", "Integration");
                    if (!Directory.Exists(integration))
                    {
                        continue;
                    }
                    foreach (string manifest in Directory.GetFiles(integration, "C2RManifest*.xml"))
                    {
                        try
                        {
                            File.Delete(manifest);
                            log.Info("删除 C2R 清单: " + manifest);
                        }
                        catch
                        {
                            // Best effort.
                        }
                    }
                    string root = Path.Combine(folder, "root");
                    string integrator = Path.Combine(integration, "integrator.exe");
                    if (File.Exists(integrator))
                    {
                        RunProcess(integrator,
                            "/U  /Extension PackageRoot=\"" + root + "\" PackageGUID=" + guid, log, 120000);
                        RunProcess(integrator, "/U", log, 120000);
                    }
                }
                catch (Exception ex)
                {
                    log.Warn("反注册 C2R 包集成失败: " + ex.Message);
                }

                if (!string.IsNullOrEmpty(guid))
                {
                    try
                    {
                        string programData = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
                        string pd = Path.Combine(programData, "Microsoft", "ClickToRun", "{" + guid + "}", "integrator.exe");
                        if (File.Exists(pd))
                        {
                            string root = Path.Combine(folder, "root");
                            RunProcess(pd, "/U  /Extension PackageRoot=\"" + root + "\" PackageGUID=" + guid,
                                log, 120000);
                        }
                    }
                    catch
                    {
                        // Best effort.
                    }
                }
            }
        }

        /// <summary>Port of the AppV / AppVISV registry value cleanup.</summary>
        private static void CleanAppVRegistry(Logger log)
        {
            foreach (RegistryHive hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    foreach (string path in new[] { @"SOFTWARE\Microsoft\AppV\ISV", @"SOFTWARE\Microsoft\AppVISV" })
                    {
                        try
                        {
                            using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                            using (RegistryKey key = root.OpenSubKey(path, true))
                            {
                                if (key == null)
                                {
                                    continue;
                                }
                                List<string> names = new List<string>(key.GetValueNames());
                                foreach (string name in names)
                                {
                                    if (!IsC2RValue(name))
                                    {
                                        continue;
                                    }
                                    key.DeleteValue(name, false);
                                    log.Info("删除 AppV 注册表值: " + path + "\\" + name);
                                }
                            }
                        }
                        catch
                        {
                            // Best effort.
                        }
                    }
                }
            }
        }

        /// <summary>Deletes ARP entries whose key name carries an Office product code.</summary>
        private static void DeleteArpByProductCode(Logger log)
        {
            foreach (RegistryHive hive in new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser })
            {
                foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                {
                    const string path = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall";
                    try
                    {
                        using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                        using (RegistryKey key = root.OpenSubKey(path, true))
                        {
                            if (key == null)
                            {
                                continue;
                            }
                            foreach (string name in key.GetSubKeyNames())
                            {
                                if (name.Length < 38)
                                {
                                    continue;
                                }
                                string guid = name.Substring(0, 38).ToUpperInvariant();
                                if (!IsOfficeMsiProductCode(guid))
                                {
                                    continue;
                                }
                                try
                                {
                                    key.DeleteSubKeyTree(name, false);
                                    log.Info("删除 ARP 项（产品码）: " + name);
                                }
                                catch
                                {
                                    // Best effort.
                                }
                            }
                        }
                    }
                    catch
                    {
                        // Best effort.
                    }
                }
            }
        }

        private static void StopMsiServer(Logger log)
        {
            try
            {
                RunProcess("net.exe", "stop msiserver", log, 60000);
            }
            catch
            {
                // Non-critical.
            }
        }

        /// <summary>Port of OfficeScrubber.cmd :cKMS (SPP license store registry).</summary>
        private static void CleanSspRegistry(Logger log)
        {
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                DeleteRegKey(RegistryHive.LocalMachine, view, SppKey + "\\" + OfficeAppId, log);
                DeleteRegKey(RegistryHive.LocalMachine, view, OsppKey + "\\" + OfficeAppId, log);
                DeleteRegKey(RegistryHive.LocalMachine, view, OsppKey + "\\" + Office2010AppId, log);
            }
            // HKU\S-1-5-20 (NetworkService): current hive view only.
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                foreach (string sub in new[]
                {
                    @"S-1-5-20\" + SppKey + "\\" + OfficeAppId,
                    @"S-1-5-20\" + SppKey + @"\Policies\" + OfficeAppId,
                    @"S-1-5-20\" + OsppKey + "\\" + OfficeAppId
                })
                {
                    DeleteRegKey(RegistryHive.Users, view, sub, log);
                }
            }
            log.Info("已清理 SPP/OSPP 注册表项");
        }

        // ---- stage 2: RegWipe ----

        private static void RegWipe(Logger log)
        {
            log.Info("清理 Office 注册表残留（RegWipe）");
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                foreach (string path in new[]
                {
                    @"Software\Microsoft\Office\15.0\Registration",
                    @"Software\Microsoft\Office\16.0\Registration",
                    @"Software\Microsoft\Office\Registration"
                })
                {
                    DeleteRegKey(RegistryHive.CurrentUser, view, path, log);
                }
                foreach (string path in new[]
                {
                    @"SOFTWARE\Microsoft\Office\15.0\Common\InstallRoot\Virtual",
                    @"SOFTWARE\Microsoft\Office\16.0\Common\InstallRoot\Virtual",
                    @"SOFTWARE\Microsoft\Office\Common\InstallRoot\Virtual",
                    @"SOFTWARE\Classes\CLSID\{2027FC3B-CF9D-4ec7-A823-38BA308625CC}",
                    @"SOFTWARE\Microsoft\Office\15.0\ClickToRunStore",
                    @"SOFTWARE\Microsoft\Office\16.0\ClickToRunStore",
                    @"SOFTWARE\Microsoft\Office\ClickToRunStore",
                    @"SOFTWARE\Microsoft\Office\15.0",
                    @"SOFTWARE\Microsoft\Office\16.0"
                })
                {
                    DeleteRegKey(RegistryHive.LocalMachine, view, path, log);
                }
            }

            ClearOfficeKey(RegistryHive.LocalMachine, RegistryView.Registry64, @"SOFTWARE\Microsoft\Office", log);
            ClearOfficeKey(RegistryHive.LocalMachine, RegistryView.Registry32, @"SOFTWARE\Microsoft\Office", log);

            CleanRunKey(RegistryView.Registry64, log);
            CleanRunKey(RegistryView.Registry32, log);

            DeleteArpByProductCode(log);
            WipeInstallerMetadata(log);
            RegWipeTypeLib(log);
        }

        /// <summary>Port of ClearOfficeHKLM: recursive C2R value cleanup and empty key removal.</summary>
        private static void ClearOfficeKey(RegistryHive hive, RegistryView view, string path, Logger log)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey(path, true))
                {
                    if (key == null)
                    {
                        return;
                    }
                    List<string> children = new List<string>(key.GetSubKeyNames());
                    foreach (string child in children)
                    {
                        ClearOfficeKey(hive, view, path + "\\" + child, log);
                    }
                    List<string> names = new List<string>(key.GetValueNames());
                    foreach (string name in names)
                    {
                        string value = key.GetValue(name) as string;
                        if (value != null && IsC2RValue(value))
                        {
                            key.DeleteValue(name, false);
                            log.Debug("删除注册表值: " + path + "\\" + name);
                        }
                    }
                }

                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey(path, false))
                {
                    if (key == null || key.SubKeyCount != 0 || key.ValueCount != 0)
                    {
                        return;
                    }
                }
                int split = path.LastIndexOf('\\');
                if (split <= 0)
                {
                    return;
                }
                string parent = path.Substring(0, split);
                string leaf = path.Substring(split + 1);
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey parentKey = root.OpenSubKey(parent, true))
                {
                    if (parentKey != null)
                    {
                        parentKey.DeleteSubKey(leaf, false);
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        /// <summary>Port of the HKLM Run key cleanup (C2R values, Lync15/16).</summary>
        private static void CleanRunKey(RegistryView view, Logger log)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (RegistryKey key = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Run", true))
                {
                    if (key == null)
                    {
                        return;
                    }
                    List<string> names = new List<string>(key.GetValueNames());
                    foreach (string name in names)
                    {
                        string value = key.GetValue(name) as string;
                        if (value != null && IsC2RValue(value))
                        {
                            key.DeleteValue(name, false);
                            log.Info("删除 Run 项: " + name);
                        }
                    }
                    key.DeleteValue("Lync15", false);
                    key.DeleteValue("Lync16", false);
                }
            }
            catch
            {
                // Best effort.
            }
        }

        // ---- Windows Installer metadata ----

        private static string ReverseString(string value)
        {
            char[] chars = value.ToCharArray();
            Array.Reverse(chars);
            return new string(chars);
        }

        /// <summary>Port of GetExpandedGuid: 32-char compressed GUID → "{...}".</summary>
        private static string ExpandCompressedGuid(string compressed)
        {
            if (string.IsNullOrEmpty(compressed) || compressed.Length != 32)
            {
                return null;
            }
            StringBuilder sb = new StringBuilder(38);
            sb.Append('{');
            sb.Append(ReverseString(compressed.Substring(0, 8)));
            sb.Append('-');
            sb.Append(ReverseString(compressed.Substring(8, 4)));
            sb.Append('-');
            sb.Append(ReverseString(compressed.Substring(12, 4)));
            sb.Append('-');
            for (int i = 16; i < 20; i += 2)
            {
                sb.Append(compressed[i + 1]);
                sb.Append(compressed[i]);
            }
            sb.Append('-');
            for (int i = 20; i < 32; i += 2)
            {
                sb.Append(compressed[i + 1]);
                sb.Append(compressed[i]);
            }
            sb.Append('}');
            return sb.ToString();
        }

        /// <summary>Port of GetDecodedGuid: 20-char MSI "squished" GUID → "{...}".</summary>
        private static string DecodeSquishedGuid(string encoded)
        {
            if (string.IsNullOrEmpty(encoded) || encoded.Length < 20)
            {
                return null;
            }
            const string table =
                "0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff," +
                "0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff,0xff," +
                "0xff,0x00,0xff,0xff,0x01,0x02,0x03,0x04,0x05,0x06,0x07,0x08,0x09,0x0a,0x0b,0xff," +
                "0x0c,0x0d,0x0e,0x0f,0x10,0x11,0x12,0x13,0x14,0x15,0xff,0xff,0xff,0x16,0xff,0x17," +
                "0x18,0x19,0x1a,0x1b,0x1c,0x1d,0x1e,0x1f,0x20,0x21,0x22,0x23,0x24,0x25,0x26,0x27," +
                "0x28,0x29,0x2a,0x2b,0x2c,0x2d,0x2e,0x2f,0x30,0x31,0x32,0x33,0xff,0x34,0x35,0x36," +
                "0x37,0x38,0x39,0x3a,0x3b,0x3c,0x3d,0x3e,0x3f,0x40,0x41,0x42,0x43,0x44,0x45,0x46," +
                "0x47,0x48,0x49,0x4a,0x4b,0x4c,0x4d,0x4e,0x4f,0x50,0x51,0x52,0xff,0x53,0x54,0xff";
            string[] digits = table.Split(',');
            StringBuilder decoded = new StringBuilder(32);
            long total = 0;
            long pow = 1;
            for (int i = 0; i < 20; i++)
            {
                if (i % 5 == 0)
                {
                    total = 0;
                    pow = 1;
                }
                int ascii = encoded[i];
                if (ascii >= 128 || ascii >= digits.Length)
                {
                    return null;
                }
                string hex = digits[ascii];
                if (hex == "0xff")
                {
                    return null;
                }
                int digit = Convert.ToInt32(hex.Substring(2), 16);
                total += digit * pow;
                if (i % 5 == 4)
                {
                    decoded.Append(total.ToString("X8", CultureInfo.InvariantCulture));
                }
                pow *= 85;
            }
            string s = decoded.ToString();
            if (s.Length != 32)
            {
                return null;
            }
            return "{" + s.Substring(0, 8) + "-" + s.Substring(12, 4) + "-" + s.Substring(8, 4) + "-" +
                   s.Substring(22, 2) + s.Substring(20, 2) + "-" +
                   s.Substring(18, 2) + s.Substring(16, 2) + s.Substring(30, 2) + s.Substring(28, 2) +
                   s.Substring(26, 2) + s.Substring(24, 2) + "}";
        }

        /// <summary>
        /// Port of RegWipe's Windows Installer metadata scan: UpgradeCodes,
        /// S-1-5-18 Products, Features, Products, Components and published
        /// components.
        /// </summary>
        private static void WipeInstallerMetadata(Logger log)
        {
            for (int pass = 0; pass < 5; pass++)
            {
                string path;
                bool valuesOnly;
                switch (pass)
                {
                    case 0: path = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UpgradeCodes"; valuesOnly = true; break;
                    case 1: path = @"SOFTWARE\Classes\Installer\UpgradeCodes"; valuesOnly = true; break;
                    case 2: path = @"SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products"; valuesOnly = false; break;
                    case 3: path = @"SOFTWARE\Classes\Installer\Features"; valuesOnly = false; break;
                    default: path = @"SOFTWARE\Classes\Installer\Products"; valuesOnly = false; break;
                }
                WipeInstallerKey(RegistryHive.LocalMachine, RegistryView.Registry64, path, valuesOnly, log);
            }

            // Global components
            WipeInstallerComponents(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Components", log);
            // Published components (squished GUIDs in REG_MULTI_SZ values)
            WipePublishedComponents(@"SOFTWARE\Classes\Installer\Components", log);
        }

        private static void WipeInstallerKey(RegistryHive hive, RegistryView view, string path,
            bool valuesOnly, Logger log)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = root.OpenSubKey(path, true))
                {
                    if (key == null)
                    {
                        return;
                    }
                    foreach (string name in key.GetSubKeyNames())
                    {
                        if (name.Length != 32)
                        {
                            continue;
                        }
                        string guid = ExpandCompressedGuid(name);
                        if (guid == null || !IsOfficeMsiProductCode(guid))
                        {
                            continue;
                        }
                        try
                        {
                            if (!valuesOnly)
                            {
                                key.DeleteSubKeyTree(name, false);
                                log.Info("删除 Windows Installer 元数据: " + path + "\\" + name);
                                continue;
                            }
                            using (RegistryKey child = key.OpenSubKey(name, true))
                            {
                                if (child == null)
                                {
                                    continue;
                                }
                                foreach (string valueName in child.GetValueNames())
                                {
                                    string valueGuid = valueName.Length == 32
                                        ? ExpandCompressedGuid(valueName)
                                        : null;
                                    if (valueGuid == null || IsOfficeMsiProductCode(valueGuid))
                                    {
                                        child.DeleteValue(valueName, false);
                                    }
                                }
                            }
                            using (RegistryKey after = key.OpenSubKey(name, false))
                            {
                                if (after != null && after.ValueCount == 0 && after.SubKeyCount == 0)
                                {
                                    key.DeleteSubKeyTree(name, false);
                                }
                            }
                        }
                        catch
                        {
                            // Best effort.
                        }
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        private static void WipeInstallerComponents(string path, Logger log)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (RegistryKey key = root.OpenSubKey(path, true))
                {
                    if (key == null)
                    {
                        return;
                    }
                    foreach (string name in key.GetSubKeyNames())
                    {
                        if (name.Length != 32)
                        {
                            continue;
                        }
                        try
                        {
                            using (RegistryKey child = key.OpenSubKey(name, true))
                            {
                                if (child == null)
                                {
                                    continue;
                                }
                                foreach (string valueName in child.GetValueNames())
                                {
                                    if (valueName.Length != 32)
                                    {
                                        continue;
                                    }
                                    string guid = ExpandCompressedGuid(valueName);
                                    if (guid != null && IsOfficeMsiProductCode(guid))
                                    {
                                        child.DeleteValue(valueName, false);
                                    }
                                }
                            }
                            using (RegistryKey after = key.OpenSubKey(name, false))
                            {
                                if (after != null && after.ValueCount == 0 && after.SubKeyCount == 0)
                                {
                                    key.DeleteSubKeyTree(name, false);
                                }
                            }
                        }
                        catch
                        {
                            // Best effort.
                        }
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        private static void WipePublishedComponents(string path, Logger log)
        {
            try
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                using (RegistryKey key = root.OpenSubKey(path, true))
                {
                    if (key == null)
                    {
                        return;
                    }
                    foreach (string name in key.GetSubKeyNames())
                    {
                        if (name.Length != 32)
                        {
                            continue;
                        }
                        try
                        {
                            using (RegistryKey child = key.OpenSubKey(name, true))
                            {
                                if (child == null)
                                {
                                    continue;
                                }
                                foreach (string valueName in child.GetValueNames())
                                {
                                    string[] values = child.GetValue(valueName) as string[];
                                    if (values == null)
                                    {
                                        continue;
                                    }
                                    List<string> kept = new List<string>();
                                    bool removed = false;
                                    foreach (string item in values)
                                    {
                                        if (item != null && item.Length > 19)
                                        {
                                            string guid = DecodeSquishedGuid(item.Substring(0, 20));
                                            if (guid != null && IsOfficeMsiProductCode(guid))
                                            {
                                                removed = true;
                                                continue;
                                            }
                                        }
                                        kept.Add(item);
                                    }
                                    if (!removed)
                                    {
                                        continue;
                                    }
                                    if (kept.Count > 0)
                                    {
                                        child.SetValue(valueName, kept.ToArray(), RegistryValueKind.MultiString);
                                    }
                                    else
                                    {
                                        child.DeleteValue(valueName, false);
                                    }
                                }
                            }
                            using (RegistryKey after = key.OpenSubKey(name, false))
                            {
                                if (after != null && after.ValueCount == 0 && after.SubKeyCount == 0)
                                {
                                    key.DeleteSubKeyTree(name, false);
                                }
                            }
                        }
                        catch
                        {
                            // Best effort.
                        }
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        // ---- TypeLib registrations ----

        private const string OfficeTypeLibGuids =
            "{000204EF-0000-0000-C000-000000000046};{00020802-0000-0000-C000-000000000046};" +
            "{00020813-0000-0000-C000-000000000046};{00020905-0000-0000-C000-000000000046};" +
            "{0002123C-0000-0000-C000-000000000046};{00024517-0000-0000-C000-000000000046};" +
            "{0002E157-0000-0000-C000-000000000046};{00062FFF-0000-0000-C000-000000000046};" +
            "{0006F062-0000-0000-C000-000000000046};{0006F080-0000-0000-C000-000000000046};" +
            "{012F24C1-35B0-11D0-BF2D-0000E8D0D146};{06CA6721-CB57-449E-8097-E65B9F543A1A};" +
            "{07B06096-5687-4D13-9E32-12B4259C9813};{0A2F2FC4-26E1-457B-83EC-671B8FC4C86D};" +
            "{0AF7F3BE-8EA9-4816-889E-3ED22871FE05};{0D452EE1-E08F-101A-852E-02608C4D0BB4};" +
            "{0EA692EE-BB50-4E3C-AEF0-356D91732725};{1F8E79BA-9268-4889-ADF3-6D2AABB3C32C};" +
            "{2374F0B1-3220-4c71-B702-AF799F31ABB4};{238AA1AC-786F-4C17-BAAB-253670B449B9};" +
            "{28DD2950-2D4A-42B5-ABBF-500AA42E7EC1};{2A59CA0A-4F1B-44DF-A216-CB2C831E5870};" +
            "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52};{2F7FC181-292B-11D2-A795-DFAA798E9148};" +
            "{3120BA9F-4FC8-4A4F-AE1E-02114F421D0A};{31411197-A502-11D2-BBCA-00C04F8EC294};" +
            "{3B514091-5A69-4650-87A3-607C4004C8F2};{47730B06-C23C-4FCA-8E86-42A6A1BC74F4};" +
            "{49C40DDF-1B04-4868-B3B5-E49F120E4BFA};{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28};" +
            "{4AFFC9A0-5F99-101B-AF4E-00AA003F0F07};{4D95030A-A3A9-4C38-ACA8-D323A2267698};" +
            "{55A108B0-73BB-43db-8C03-1BEF4E3D2FE4};{56D04F5D-964F-4DBF-8D23-B97989E53418};" +
            "{5B87B6F0-17C8-11D0-AD41-00A0C90DC8D9};{66CDD37F-D313-4E81-8C31-4198F3E42C3C};" +
            "{6911FD67-B842-4E78-80C3-2D48597C2ED0};{698BB59C-38F1-4CEF-92F9-7E3986E708D3};" +
            "{6DDCE504-C0DC-4398-8BDB-11545AAA33EF};{6EFF1177-6974-4ED1-99AB-82905F931B87};" +
            "{73720002-33A0-11E4-9B9A-00155D152105};{759EF423-2E8F-4200-ADF0-5B6177224BEE};" +
            "{76F6F3F5-9937-11D2-93BB-00105A994D2C};{773F1B9A-35B9-4E95-83A0-A210F2DE3B37};" +
            "{7D868ACD-1A5D-4A47-A247-F39741353012};{7E36E7CB-14FB-4F9E-B597-693CE6305ADC};" +
            "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1};{8404DD0E-7A27-4399-B1D9-6492B7DD7F7F};" +
            "{8405D0DF-9FDD-4829-AEAD-8E2B0A18FEA4};{859D8CF5-7ADE-4DAB-8F7D-AF171643B934};" +
            "{8E47F3A2-81A4-468E-A401-E1DEBBAE2D8D};{91493440-5A91-11CF-8700-00AA0060263B};" +
            "{9A8120F2-2782-47DF-9B62-54F672075EA1};{9B7C3E2E-25D5-4898-9D85-71CEA8B2B6DD};" +
            "{9B92EB61-CBC1-11D3-8C2D-00A0CC37B591};{9D58B963-654A-4625-86AC-345062F53232};" +
            "{9DCE1FC0-58D3-471B-B069-653CE02DCE88};{A4D51C5D-F8BF-46CC-92CC-2B34D2D89716};" +
            "{A717753E-C3A6-4650-9F60-472EB56A7061};{AA53E405-C36D-478A-BBFF-F359DF962E6D};" +
            "{AAB9C2AA-6036-4AE1-A41C-A40AB7F39520};{AB54A09E-1604-4438-9AC7-04BE3E6B0320};" +
            "{AC0714F2-3D04-11D1-AE7D-00A0C90F26F4};{AC2DE821-36A2-11CF-8053-00AA006009FA};" +
            "{B30CDC65-4456-4FAA-93E3-F8A79E21891C};{B8812619-BDB3-11D0-B19E-00A0C91E29D8};" +
            "{B9164592-D558-4EE7-8B41-F1C9F66D683A};{B9AA1F11-F480-4054-A84E-B5D9277E40A8};" +
            "{BA35B84E-A623-471B-8B09-6D72DD072F25};{BDEADE33-C265-11D0-BCED-00A0C90AB50F};" +
            "{BDEADEF0-C265-11D0-BCED-00A0C90AB50F};{C04E4E5E-89E6-43C0-92BD-D3F2C7FBA5C4};" +
            "{C3D19104-7A67-4EB0-B459-D5B2E734D430};{C78F486B-F679-4af5-9166-4E4D7EA1CEFC};" +
            "{CA973FCA-E9C3-4B24-B864-7218FC1DA7BA};{CBA4EBC4-0C04-468d-9F69-EF3FEED03236};" +
            "{CBBC4772-C9A4-4FE8-B34B-5EFBD68F8E27};{CD2194AA-11BE-4EFD-97A6-74C39C6508FF};" +
            "{E0B12BAE-FC67-446C-AAE8-4FA1F00153A7};{E985809A-84A6-4F35-86D6-9B52119AB9D7};" +
            "{ECD5307E-4419-43CF-8BDA-C9946AC375CF};{EDCD5812-6A06-43C3-AFAC-46EF5D14E22C};" +
            "{EDDCFF16-3AEE-4883-BD91-0F3978640DFB};{EE9CFA8C-F997-4221-BE2F-85A5F603218F};" +
            "{F2A7EE29-8BF6-4a6d-83F1-098E366C709C};{F3685D71-1FC6-4CBD-B244-E60D8C89990B}";

        /// <summary>Port of RegWipeTypeLib: drop Office TypeLib registrations whose DLL is gone.</summary>
        private static void RegWipeTypeLib(Logger log)
        {
            string basePath = @"Software\Classes\TypeLib";
            foreach (string guid in OfficeTypeLibGuids.Split(';'))
            {
                if (string.IsNullOrEmpty(guid))
                {
                    continue;
                }
                try
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                    using (RegistryKey typeLib = root.OpenSubKey(basePath + "\\" + guid, false))
                    {
                        if (typeLib == null)
                        {
                            continue;
                        }
                        string[] versions = typeLib.GetSubKeyNames();
                        foreach (string version in versions)
                        {
                            string verPath = basePath + "\\" + guid + "\\" + version;
                            try
                            {
                                bool canDelete = false;
                                using (RegistryKey verKey = root.OpenSubKey(verPath, false))
                                {
                                    if (verKey != null)
                                    {
                                        canDelete = verKey.SubKeyCount > 0;
                                    }
                                }
                                foreach (string arch in new[] { "0\\Win32", "9\\Win32", "0\\Win64", "9\\Win64" })
                                {
                                    string file = ReadRegString(RegistryHive.LocalMachine, RegistryView.Registry64,
                                        verPath + "\\" + arch, "");
                                    if (string.IsNullOrEmpty(file))
                                    {
                                        continue;
                                    }
                                    int dot = file.LastIndexOf('.');
                                    string probe = dot >= 0 ? file.Substring(0, Math.Min(file.Length, dot + 3)) : file;
                                    if (File.Exists(probe))
                                    {
                                        canDelete = false;
                                    }
                                }
                                if (canDelete)
                                {
                                    DeleteRegKey(RegistryHive.LocalMachine, RegistryView.Registry64, verPath, log);
                                }
                            }
                            catch
                            {
                                // Best effort.
                            }
                        }
                    }
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                    using (RegistryKey typeLib = root.OpenSubKey(basePath + "\\" + guid, false))
                    {
                        if (typeLib != null && typeLib.SubKeyCount == 0)
                        {
                            DeleteRegKey(RegistryHive.LocalMachine, RegistryView.Registry64,
                                basePath + "\\" + guid, log);
                        }
                    }
                }
                catch
                {
                    // Best effort.
                }
            }
        }

        // ---- reboot-pending deletion ----

        /// <summary>Port of ScheduleDeleteEx: append entries to PendingFileRenameOperations.</summary>
        private static void ScheduleDeleteForReboot(string path, Logger log)
        {
            if (string.IsNullOrEmpty(path))
            {
                return;
            }
            try
            {
                using (RegistryKey key = Registry.LocalMachine.OpenSubKey(PendingRenameKey, true))
                {
                    if (key == null)
                    {
                        return;
                    }
                    List<string> entries = new List<string>();
                    string[] existing = key.GetValue(PendingRenameValue) as string[];
                    if (existing != null)
                    {
                        entries.AddRange(existing);
                    }
                    entries.Add("\\??\\" + path);
                    entries.Add(string.Empty);
                    key.SetValue(PendingRenameValue, entries.ToArray(), RegistryValueKind.MultiString);
                    log.Info("已登记重启后删除: " + path);
                }
            }
            catch (Exception ex)
            {
                log.Warn("登记重启删除失败: " + path + " | " + ex.Message);
            }
        }

        // ---- process helpers for FileWipe ----

        /// <summary>Kills processes whose executable lives under an Office path.</summary>
        private static void KillOfficeProcessesByPath(Logger log)
        {
            try
            {
                using (ManagementObjectSearcher searcher =
                    new ManagementObjectSearcher("SELECT Name, ExecutablePath FROM Win32_Process"))
                {
                    foreach (ManagementObject item in searcher.Get())
                    {
                        try
                        {
                            string exe = Convert.ToString(item["ExecutablePath"]);
                            if (string.IsNullOrEmpty(exe) || !IsC2RValue(exe))
                            {
                                continue;
                            }
                            item.InvokeMethod("Terminate", null);
                            log.Info("结束进程（Office 路径）: " + Convert.ToString(item["Name"]));
                        }
                        catch
                        {
                            // Best effort.
                        }
                        finally
                        {
                            item.Dispose();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                log.Debug("按路径结束 Office 进程失败: " + ex.Message);
            }
        }

        private static void KillProcessByName(string name, Logger log)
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
                    catch
                    {
                        // Best effort.
                    }
                    finally
                    {
                        process.Dispose();
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        // ---- activation info: keys, vNext licenses, HKCU settings ----

        /// <summary>Clean all Office activation info: SPP licenses, OSPP keys, vNext cache, SSP registry.</summary>
        private static void CleanActivationInfo(Logger log)
        {
            CleanLicenses(log);
            UninstallOsppKeys(log);
            DeleteVNextLicenseFolders(log);
        }

        private static string FindOsppVbs()
        {
            foreach (string pf in new[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
            })
            {
                if (string.IsNullOrEmpty(pf))
                {
                    continue;
                }
                foreach (string sub in new[]
                {
                    @"Microsoft Office\root\Office16", @"Microsoft Office\Office16",
                    @"Microsoft Office\root\Office15", @"Microsoft Office\Office15"
                })
                {
                    string path = Path.Combine(pf, sub, "OSPP.VBS");
                    if (File.Exists(path))
                    {
                        return path;
                    }
                }
            }
            return null;
        }

        /// <summary>Removes Office product keys via OSPP.VBS (the same thing OTP's activation cleanup does).</summary>
        private static void UninstallOsppKeys(Logger log)
        {
            string ospp = FindOsppVbs();
            if (string.IsNullOrEmpty(ospp))
            {
                log.Debug("未找到 OSPP.VBS，跳过 ospp 密钥清理");
                return;
            }
            try
            {
                string output = RunProcessCapture("cscript.exe", "//nologo \"" + ospp + "\" /dstatus", log);
                if (string.IsNullOrEmpty(output))
                {
                    return;
                }
                List<string> keys = new List<string>();
                foreach (string rawLine in output.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    string line = rawLine.Trim();
                    int colon = line.LastIndexOf(':');
                    if (colon < 0 || colon + 1 >= line.Length)
                    {
                        continue;
                    }
                    string tail = line.Substring(colon + 1).Trim();
                    if (tail.Length != 5)
                    {
                        continue;
                    }
                    bool alnum = true;
                    foreach (char c in tail)
                    {
                        if (!char.IsLetterOrDigit(c))
                        {
                            alnum = false;
                            break;
                        }
                    }
                    if (!alnum)
                    {
                        continue;
                    }
                    string lower = line.ToLowerInvariant();
                    bool keyLine = lower.Contains("key") || line.Contains("密钥") ||
                                   lower.Contains("schlüssel") || lower.Contains("clave") ||
                                   lower.Contains("chiave") || lower.Contains("clé") ||
                                   lower.Contains("klucz") || lower.Contains("ключ") ||
                                   line.Contains("鍵") || line.Contains("キー");
                    if (!keyLine || keys.Contains(tail))
                    {
                        continue;
                    }
                    keys.Add(tail);
                }
                foreach (string key in keys)
                {
                    RunProcess("cscript.exe", "//nologo \"" + ospp + "\" /unpkey:" + key, log, 60000);
                    log.Info("已卸载 Office 产品密钥: " + key);
                }
            }
            catch (Exception ex)
            {
                log.Warn("ospp 密钥清理失败: " + ex.Message);
            }
        }

        /// <summary>Deletes the vNext license cache for every user profile.</summary>
        private static void DeleteVNextLicenseFolders(Logger log)
        {
            try
            {
                string profiles = ProfilesDirectory();
                if (!string.IsNullOrEmpty(profiles) && Directory.Exists(profiles))
                {
                    foreach (string dir in Directory.GetDirectories(profiles))
                    {
                        string licenses = Path.Combine(dir, "AppData", "Local", "Microsoft", "Office", "Licenses");
                        try
                        {
                            if (Directory.Exists(licenses))
                            {
                                Directory.Delete(licenses, true);
                                log.Info("删除 vNext 许可证缓存: " + licenses);
                            }
                        }
                        catch
                        {
                            // Best effort.
                        }
                    }
                }
            }
            catch
            {
                // Best effort.
            }
        }

        /// <summary>Removes the current user's Office application settings (HKCU\Software\Microsoft\Office\16.0/15.0).</summary>
        private static void ClearOfficeUserSettings(Logger log)
        {
            foreach (string path in new[]
            {
                @"Software\Microsoft\Office\16.0",
                @"Software\Microsoft\Office\15.0",
                @"Software\Microsoft\Office\ClickToRun"
            })
            {
                DeleteRegKey(RegistryHive.CurrentUser, RegistryView.Registry64, path, log);
            }
            log.Info("已清理当前用户的 Office 应用设置");
        }

        // ---- Explorer desktop refresh ----

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, EntryPoint = "SHChangeNotify")]
        private static extern void SHChangeNotifyPath(uint wEventId, uint uFlags, string dwItem1, string dwItem2);

        [DllImport("shell32.dll", EntryPoint = "SHChangeNotify")]
        private static extern void SHChangeNotifyId(uint wEventId, uint uFlags, IntPtr dwItem1, IntPtr dwItem2);

        private const uint ShcneUpdateDir = 0x00001000;
        private const uint ShcneAssocChanged = 0x08000000;
        private const uint ShcnfIdList = 0x0000;
        private const uint ShcnfPathW = 0x0005;
        private const uint ShcnfFlush = 0x1000;

        /// <summary>Tell Explorer the desktop contents changed so removed icons vanish without F5.</summary>
        private static void RefreshDesktop(Logger log)
        {
            try
            {
                foreach (string desktop in new[]
                {
                    Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory),
                    Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                })
                {
                    if (!string.IsNullOrEmpty(desktop) && Directory.Exists(desktop))
                    {
                        SHChangeNotifyPath(ShcneUpdateDir, ShcnfPathW | ShcnfFlush, desktop, null);
                    }
                }
                SHChangeNotifyId(ShcneAssocChanged, ShcnfIdList, IntPtr.Zero, IntPtr.Zero);
                log.Debug("已通知资源管理器刷新桌面");
            }
            catch (Exception ex)
            {
                log.Debug("刷新桌面失败: " + ex.Message);
            }
        }

        private static string RunProcessCapture(string fileName, string arguments, Logger log)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo(fileName, arguments);
                info.UseShellExecute = false;
                info.CreateNoWindow = true;
                info.RedirectStandardOutput = true;
                info.RedirectStandardError = true;
                using (Process process = Process.Start(info))
                {
                    string stdout = process.StandardOutput.ReadToEnd();
                    string stderr = process.StandardError.ReadToEnd();
                    process.WaitForExit(60000);
                    return stdout + stderr;
                }
            }
            catch (Exception ex)
            {
                log.Debug("运行失败: " + fileName + " | " + ex.Message);
                return null;
            }
        }

        private static void DeleteEmptyFolders(List<string> directories, List<string> extra, Logger log)
        {
            try
            {
                string common = Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFiles);
                string pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
                foreach (string dir in new[]
                {
                    Path.Combine(common, "Microsoft Shared", "Office15"),
                    Path.Combine(common, "Microsoft Shared", "Office16"),
                    Path.Combine(pf, "Microsoft Office", "Office15"),
                    Path.Combine(pf, "Microsoft Office", "Office16")
                })
                {
                    TryDeleteEmptyFolder(dir, log);
                }
            }
            catch
            {
                // Best effort.
            }
            if (directories != null)
            {
                foreach (string dir in directories)
                {
                    TryDeleteEmptyFolder(dir, log);
                }
            }
            if (extra != null)
            {
                foreach (string dir in extra)
                {
                    TryDeleteEmptyFolder(dir, log);
                }
            }
        }

        private static void TryDeleteEmptyFolder(string dir, Logger log)
        {
            try
            {
                if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
                {
                    return;
                }
                if (Directory.GetFileSystemEntries(dir).Length != 0)
                {
                    return;
                }
                Directory.Delete(dir, false);
                log.Info("删除空目录: " + dir);
            }
            catch
            {
                // Best effort.
            }
        }

        private static void RestoreExplorer(Logger log)
        {
            try
            {
                bool running = Process.GetProcessesByName("explorer").Length > 0;
                if (running)
                {
                    return;
                }
                Process.Start(new ProcessStartInfo("explorer.exe") { UseShellExecute = true });
                log.Info("已重新启动 Explorer");
            }
            catch
            {
                // Best effort.
            }
        }
    }
}
