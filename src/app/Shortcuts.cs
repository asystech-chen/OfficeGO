using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>Creates desktop shortcuts for the Office apps that were installed.</summary>
    internal static class Shortcuts
    {
        private sealed class AppShortcut
        {
            public string Name;
            public string Exe;
            public AppShortcut(string name, string exe) { Name = name; Exe = exe; }
        }

        private static readonly AppShortcut[] Apps = new[]
        {
            new AppShortcut("Word", "WINWORD.EXE"),
            new AppShortcut("Excel", "EXCEL.EXE"),
            new AppShortcut("PowerPoint", "POWERPNT.EXE"),
            new AppShortcut("Outlook", "OUTLOOK.EXE"),
            new AppShortcut("Access", "MSACCESS.EXE"),
            new AppShortcut("Publisher", "MSPUB.EXE"),
            new AppShortcut("OneNote", "ONENOTE.EXE"),
            new AppShortcut("Visio", "VISIO.EXE"),
            new AppShortcut("Project", "WINPROJ.EXE")
        };

        public static void CreateForInstalledApps(InstallConfig cfg, Logger log)
        {
            if (!cfg.CreateDesktopShortcuts)
            {
                log.Debug("未启用桌面快捷方式");
                return;
            }

            string officeRoot = OfficeRoot(cfg.InstallArch);
            if (!Directory.Exists(officeRoot))
            {
                log.Warn("未找到 Office 安装目录，跳过快捷方式: " + officeRoot);
                return;
            }

            string desktop = DesktopDirectory();
            if (string.IsNullOrEmpty(desktop))
            {
                log.Warn("未找到桌面目录，跳过快捷方式");
                return;
            }

            int created = 0;
            foreach (AppShortcut app in Apps)
            {
                string target = Path.Combine(officeRoot, app.Exe);
                if (!File.Exists(target))
                {
                    continue;
                }

                string link = Path.Combine(desktop, app.Name + ".lnk");
                try
                {
                    CreateLink(link, target, officeRoot);
                    created++;
                    log.Info("创建桌面快捷方式: " + link);
                }
                catch (Exception ex)
                {
                    log.Warn("创建快捷方式失败 (" + app.Name + "): " + ex.Message);
                }
            }

            log.Info("桌面快捷方式完成，共 " + created + " 个");
        }

        private static string OfficeRoot(string arch)
        {
            string programFiles;
            if (string.Equals(arch, "x86", StringComparison.OrdinalIgnoreCase))
            {
                programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            }
            else
            {
                programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            }
            return Path.Combine(programFiles, "Microsoft Office", "root", "Office16");
        }

        private static string DesktopDirectory()
        {
            string common = Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory);
            try
            {
                if (!string.IsNullOrEmpty(common))
                {
                    Directory.CreateDirectory(common);
                    return common;
                }
            }
            catch
            {
                // Fall back to the current user's desktop.
            }

            string user = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            return string.IsNullOrEmpty(user) ? null : user;
        }

        private static void CreateLink(string linkPath, string targetPath, string workingDirectory)
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellType == null)
            {
                throw new InvalidOperationException("WScript.Shell 不可用");
            }

            object shell = null;
            object shortcut = null;
            try
            {
                shell = Activator.CreateInstance(shellType);
                shortcut = shellType.InvokeMember(
                    "CreateShortcut", BindingFlags.InvokeMethod, null, shell,
                    new object[] { linkPath });

                Type shortcutType = shortcut.GetType();
                shortcutType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut,
                    new object[] { targetPath });
                shortcutType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut,
                    new object[] { workingDirectory });
                shortcutType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut,
                    new object[] { targetPath + ",0" });
                shortcutType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
            }
            finally
            {
                if (shortcut != null && Marshal.IsComObject(shortcut))
                {
                    Marshal.ReleaseComObject(shortcut);
                }
                if (shell != null && Marshal.IsComObject(shell))
                {
                    Marshal.ReleaseComObject(shell);
                }
            }
        }
    }
}
