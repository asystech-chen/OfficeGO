using System;
using System.Collections.Generic;

namespace OfficeInstaller.Core
{
    /// <summary>Command line switches.</summary>
    public sealed class CommandLine
    {
        public string IniPath = null;
        public bool LogEnabled = false;
        public string LogPath = null;
        public LogLevel MinLogLevel = LogLevel.Info;
        public bool DryRun = false;
        public bool OfflineOnly = false;
        public bool OnlineOnly = false;
        public string DownloadMode = null;   // null = 未指定
        public bool Configure = false;
        public bool NoConfigUi = false;
        public bool Uninstall = false;
        public bool UninstallClean = false;
        public bool UninstallAll = false;
        public bool Help = false;

        public static CommandLine Parse(string[] args)
        {
            CommandLine cli = new CommandLine();
            if (args == null)
            {
                return cli;
            }

            for (int i = 0; i < args.Length; i++)
            {
                string arg = args[i];
                if (string.IsNullOrWhiteSpace(arg))
                {
                    continue;
                }

                switch (arg.ToLowerInvariant())
                {
                    case "--ini":
                        cli.IniPath = NextValue(args, ref i, "--ini");
                        break;
                    case "--log":
                        cli.LogEnabled = true;
                        if (i + 1 < args.Length && !args[i + 1].StartsWith("--", StringComparison.Ordinal))
                        {
                            cli.LogPath = args[++i];
                        }
                        break;
                    case "--log-level":
                        cli.MinLogLevel = ParseLevel(NextValue(args, ref i, "--log-level"));
                        break;
                    case "--dry-run":
                        cli.DryRun = true;
                        break;
                    case "--config":
                    case "--setup":
                        cli.Configure = true;
                        break;
                    case "--no-config-ui":
                        cli.NoConfigUi = true;
                        break;
                    case "--offline-only":
                        cli.OfflineOnly = true;
                        break;
                    case "--online-only":
                        cli.OnlineOnly = true;
                        break;
                    case "--download":
                        if (cli.DownloadMode != null && cli.DownloadMode != "DownloadThenInstall")
                        {
                            throw new ConfigException("--download 与 --download-only 不能同时使用");
                        }
                        cli.DownloadMode = "DownloadThenInstall";
                        break;
                    case "--download-only":
                        if (cli.DownloadMode != null && cli.DownloadMode != "DownloadOnly")
                        {
                            throw new ConfigException("--download 与 --download-only 不能同时使用");
                        }
                        cli.DownloadMode = "DownloadOnly";
                        break;
                    case "--uninstall":
                        cli.Uninstall = true;
                        break;
                    case "--uninstall-clean":
                        cli.Uninstall = true;
                        cli.UninstallClean = true;
                        break;
                    case "--uninstall-all":
                        cli.Uninstall = true;
                        cli.UninstallAll = true;
                        break;
                    case "--help":
                    case "-h":
                    case "/?":
                        cli.Help = true;
                        break;
                    default:
                        throw new ConfigException("未知参数: " + arg);
                }
            }

            if (cli.OfflineOnly && cli.OnlineOnly)
            {
                throw new ConfigException("--offline-only 与 --online-only 不能同时使用");
            }

            return cli;
        }

        private static string NextValue(string[] args, ref int index, string name)
        {
            if (index + 1 >= args.Length)
            {
                throw new ConfigException(name + " 需要一个参数值");
            }
            index++;
            return args[index];
        }

        private static LogLevel ParseLevel(string value)
        {
            switch ((value ?? string.Empty).Trim().ToLowerInvariant())
            {
                case "debug": return LogLevel.Debug;
                case "info": return LogLevel.Info;
                case "warn":
                case "warning": return LogLevel.Warn;
                case "error": return LogLevel.Error;
                default:
                    throw new ConfigException("未知日志级别: " + value);
            }
        }

        public static string Usage
        {
            get
            {
                return
                    "OfficeGO v" + typeof(CommandLine).Assembly.GetName().Version + " - Office Click-to-Run 安装器\r\n" +
                    "\r\n" +
                    "用法: OfficeGO.exe [选项]\r\n" +
                    "\r\n" +
                    "  --ini <路径>        指定 INI（默认: exe 目录 > 当前目录 > ProgramData）\r\n" +
                    "  --log [路径]        启用日志（默认 %ProgramData%\\OfficeGO\\logs）\r\n" +
                    "  --log-level <级别>  Debug | Info | Warn | Error（默认 Info）\r\n" +
                    "  --dry-run           只解析配置并打印决策，不下载、不安装\r\n" +
                    "  --config            强制打开配置窗口\r\n" +
                    "  --no-config-ui      不弹出配置窗口（INI 缺失或有问题时用默认值）\r\n" +
                    "  --uninstall         正常卸载已安装的 Click-to-Run Office\r\n" +
                    "  --uninstall-clean   卸载并彻底清理 Office 残留（注册表、缓存、许可证等）\r\n" +
                    "  --uninstall-all     使用 OfficeScrubber ALL 流程卸载全部 Office（含旧版 MSI/UWP 检测）\r\n" +
                    "  --offline-only      只使用离线包，找不到就退出\r\n" +
                    "  --online-only       强制在线下载并安装\r\n" +
                    "  --download          先下载到缓存，再从缓存安装（忽略已有离线包）\r\n" +
                    "  --download-only     仅下载到缓存，不安装\r\n" +
                    "  --help              显示帮助\r\n" +
                    "\r\n" +
                    "退出码: 0 成功 / 2 配置错误 / 4 版本解析失败\r\n" +
                    "        5 下载失败 / 6 安装失败 / 7 需要管理员权限\r\n" +
                    "\r\n" +
                    "ASYS科技\r\n" +
                    "https://space.bilibili.com/1052798387\r\n";
            }
        }
    }
}
