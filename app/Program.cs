using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Security.Principal;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            DpiHelper.Enable();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.ThreadException += delegate(object sender, ThreadExceptionEventArgs e)
            {
                ReportFatal("程序异常: " + e.Exception.Message);
            };
            AppDomain.CurrentDomain.UnhandledException += delegate(object sender, UnhandledExceptionEventArgs e)
            {
                Exception error = e.ExceptionObject as Exception;
                ReportFatal("程序异常: " + (error == null ? "未知错误" : error.Message));
            };
            ConsoleHelper.Attach();
            Logger log = Logger.Disabled();

            try
            {
                CommandLine cli = CommandLine.Parse(args);
                if (cli.Help)
                {
                    Console.WriteLine(CommandLine.Usage);
                    return 0;
                }

                string logPath = cli.LogPath;
                if (!string.IsNullOrEmpty(logPath) && !Path.IsPathRooted(logPath))
                {
                    // Relative log names go to the fixed writable log directory,
                    // never to the (possibly read-only) program directory.
                    logPath = Path.Combine(Paths.LogDirectory, logPath);
                }
                log = Logger.Create(cli.LogEnabled, logPath, cli.MinLogLevel);
                log.Info("OfficeGO v" + Application.ProductVersion +
                         " 启动，参数: " + string.Join(" ", args));

                if (!cli.DryRun && !IsAdministrator())
                {
                    log.Info("非管理员，触发 UAC 提权重启");
                    return Elevate(args);
                }

                if (cli.Uninstall)
                {
                    OfficeUninstaller.Result result = cli.UninstallAll
                        ? OfficeUninstaller.RunAllScrub(log)
                        : OfficeUninstaller.Run(cli.UninstallClean, log);
                    MessageBox.Show(result.Message, "卸载 Office",
                        MessageBoxButtons.OK,
                        result.Success ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
                    return result.Success ? 0 : 8;
                }

                string iniError;
                string iniPath = Paths.ResolveIni(cli.IniPath, out iniError);
                if (!string.IsNullOrEmpty(iniError))
                {
                    log.Warn(iniError);
                    if (!cli.DryRun)
                    {
                        MessageBox.Show(iniError + "\r\n\r\n将使用默认配置。", "OfficeGO",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
                log.Info("INI: " + (iniPath ?? "(未找到，使用内置默认)"));

                InstallConfig cfg = InstallConfig.Load(iniPath, cli);
                foreach (string warning in cfg.Warnings)
                {
                    log.Warn("配置: " + warning);
                }

                bool iniProblem = !string.IsNullOrEmpty(iniError);
                if (!cli.DryRun && !cli.NoConfigUi &&
                    (cli.Configure || iniPath == null || iniProblem || cfg.Warnings.Count > 0))
                {
                    using (ConfigForm form = new ConfigForm(cfg, iniPath, log))
                    {
                        if (form.ShowDialog() != DialogResult.OK)
                        {
                            log.Info("用户取消配置");
                            return 2;
                        }

                        cfg = form.Result;
                        foreach (string warning in cfg.Warnings)
                        {
                            log.Warn("配置(UI): " + warning);
                        }

                        if (form.SaveOnly)
                        {
                            try
                            {
                                IniWriter.Save(cfg, form.SavePath);
                                log.Info("自动安装配置文件已生成: " + form.SavePath);
                                string iniName = Path.GetFileName(form.SavePath);
                                MessageBox.Show(
                                    "自动安装配置文件已生成：\r\n" + form.SavePath + "\r\n\r\n" +
                                    "分发方法：\r\n" +
                                    "1. 把 OfficeGO.exe 和 " + iniName + " 放在同一个文件夹里，双击 OfficeGO.exe 就会按这份配置自动安装，不再弹出配置窗口。\r\n" +
                                    "2. 需要离线分发时，再把下载目录里的 Office 文件夹一起放进同一目录即可，对方无需联网。\r\n" +
                                    "3. 最终目录中包含：OfficeGO.exe（安装程序）、" + iniName + "（产品/语言/版本/激活等配置），以及可选的 Office 文件夹（离线安装包）。\r\n\r\n" +
                                    "如需修改配置，删除或改名 " + iniName + " 后再运行 OfficeGO.exe，即可重新打开配置窗口。",
                                    "生成自动安装配置文件", MessageBoxButtons.OK, MessageBoxIcon.Information);
                                return 0;
                            }
                            catch (Exception ex)
                            {
                                log.Error("保存 INI 失败", ex);
                                return 2;
                            }
                        }

                    }
                }
                log.Info("产品=" + cfg.Product + " 通道=" + cfg.ChannelCanonical +
                         " 架构=" + cfg.Arch + " 语言=" + string.Join(",", cfg.Languages.ToArray()) +
                         " 版本=" + (string.IsNullOrEmpty(cfg.Version) ? "(自动)" : cfg.Version) +
                         " 策略=" + cfg.Prefer);

                if (cli.DryRun)
                {
                    PrintDryRun(cfg, log);
                    return 0;
                }

                List<C2RSource> sources = SourceScanner.Scan(cfg, log);

                string version;
                try
                {
                    version = ResolveVersion(cfg, sources, log);
                }
                catch (InstallerException ex)
                {
                    log.Error("版本解析失败", ex);
                    ReportError("版本解析失败: " + ex.Message);
                    return 4;
                }
                log.Info("目标版本: " + version);

                if (string.IsNullOrEmpty(version))
                {
                    log.Error("未找到可用的离线包（已禁用在线下载）");
                    ReportError("未找到可用的离线包，且已禁用在线下载。");
                    return 5;
                }

                // A complete local package wins for Auto / DownloadThenInstall.
                // Streaming always uses the CDN bootstrap, and Prefer=Online
                // asks for a fresh network copy. Users who want to refresh an
                // offline package simply delete the Office folder.
                bool forceStreaming = string.Equals(
                    cfg.DownloadMode, "Streaming", StringComparison.OrdinalIgnoreCase);
                C2RSource chosen = null;
                if (!forceStreaming &&
                    !string.Equals(cfg.Prefer, "Online", StringComparison.OrdinalIgnoreCase))
                {
                    chosen = SourceScanner.FindBest(sources, version, cfg.InstallArch, cfg.Languages);
                }

                if (chosen != null)
                {
                    log.Info("使用离线包: " + chosen.RootPath);
                }
                else
                {
                    if (cfg.OfflineOnly ||
                        string.Equals(cfg.Prefer, "Offline", StringComparison.OrdinalIgnoreCase))
                    {
                        log.Error("未找到匹配版本的完整离线包，且已禁用在线下载");
                        return 5;
                    }
                }

                bool streaming = false;
                string bootstrapDirectory = null;

                try
                {
                    if (chosen == null &&
                        (string.Equals(cfg.DownloadMode, "DownloadOnly", StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(cfg.DownloadMode, "DownloadThenInstall", StringComparison.OrdinalIgnoreCase)))
                    {
                        chosen = DownloadFullWithProgress(cfg, version, log);
                        log.Info("下载完成: " + chosen.RootPath);
                    }
                    else if (chosen == null)
                    {
                        // Online install: fetch the bootstrap only, then let
                        // OfficeClickToRun stream the rest from the CDN.
                        bootstrapDirectory = DownloadBootstrapWithProgress(cfg, version, log);
                        streaming = true;
                    }
                }
                catch (OperationCanceledException)
                {
                    log.Info("用户取消下载");
                    return 0;
                }
                catch (Exception ex)
                {
                    log.Error("下载失败", ex);
                    ReportError("下载失败: " + ex.Message);
                    return 5;
                }

                if (string.Equals(cfg.DownloadMode, "DownloadOnly", StringComparison.OrdinalIgnoreCase))
                {
                    log.Info(chosen != null
                        ? "离线包已完整，无需下载"
                        : "仅下载模式：已跳过安装");
                    return 0;
                }

                try
                {
                    if (streaming)
                    {
                        try
                        {
                            C2RInstaller.InstallStreaming(cfg, version, bootstrapDirectory, log);
                        }
                        catch (Exception streamEx)
                        {
                            log.Warn("流式安装失败，回退为完整下载后安装: " + streamEx.Message);
                            chosen = DownloadFullWithProgress(cfg, version, log);
                            streaming = false;
                            C2RInstaller.Install(chosen, cfg, log);
                        }
                    }
                    else
                    {
                        C2RInstaller.Install(chosen, cfg, log);
                    }
                }
                catch (Exception ex)
                {
                    log.Error("安装失败", ex);
                    ReportError("安装失败: " + ex.Message);
                    return 6;
                }

                try
                {
                    Shortcuts.CreateForInstalledApps(cfg, log);
                }
                catch (Exception ex)
                {
                    log.Warn("创建桌面快捷方式失败: " + ex.Message);
                }

                bool activationOk = true;
                try
                {
                    activationOk = Activation.TryActivate(cfg, log);
                }
                catch (Exception ex)
                {
                    activationOk = false;
                    log.Error("激活阶段异常", ex);
                }

                if (!activationOk && cfg.FailOnActivationError)
                {
                    log.Error("激活失败且 FailOnActivationError=True");
                    return 6;
                }

                if (!cfg.KeepSource && !streaming && chosen != null && chosen.IsCache)
                {
                    try
                    {
                        string root = Path.GetFullPath(chosen.RootPath).TrimEnd('\\', '/');
                        string cwd = Path.GetFullPath(Paths.CurrentDirectory).TrimEnd('\\', '/');
                        if (string.Equals(root, cwd, StringComparison.OrdinalIgnoreCase))
                        {
                            log.Info("下载目录就是当前目录，保留不删");
                        }
                        else
                        {
                            Directory.Delete(chosen.RootPath, true);
                            log.Info("已删除下载缓存: " + chosen.RootPath);
                        }
                    }
                    catch (Exception ex)
                    {
                        log.Warn("删除缓存失败: " + ex.Message);
                    }
                }

                log.Info("全部完成");
                return 0;
            }
            catch (ConfigException ex)
            {
                log.Error("配置错误", ex);
                ReportFatal("配置错误: " + ex.Message);
                return 2;
            }
            catch (Exception ex)
            {
                log.Error("未处理的异常", ex);
                ReportFatal("启动失败: " + ex.GetType().Name + "\r\n" + ex.Message);
                return 1;
            }
            finally
            {
                try { ProcessTracker.KillAll(); } catch { }
                try { ConsoleHelper.Detach(); } catch { }
            }
        }

        private static string ResolveVersion(
            InstallConfig cfg, List<C2RSource> sources, Logger log)
        {
            if (!string.IsNullOrEmpty(cfg.Version))
            {
                return cfg.Version;
            }

            if (!string.Equals(cfg.Prefer, "Online", StringComparison.OrdinalIgnoreCase))
            {
                string offline = SourceScanner.HighestVersion(sources, cfg.InstallArch, cfg.Languages);
                if (!string.IsNullOrEmpty(offline))
                {
                    log.Info("离线包最高版本: " + offline);
                    return offline;
                }
            }

            if (cfg.OfflineOnly || string.Equals(cfg.Prefer, "Offline", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            return C2RVersion.GetLatestBuild(cfg.ChannelFfn, log, 30);
        }

        private static C2RSource DownloadFullWithProgress(InstallConfig cfg, string version, Logger log)
        {
            return RunWithProgress(cfg, version,
                delegate(Action<DownloadProgress> progress, CancellationToken token)
            {
                return C2RDownloader.Ensure(cfg, version, log, progress, token);
            });
        }

        private static string DownloadBootstrapWithProgress(InstallConfig cfg, string version, Logger log)
        {
            return RunWithProgress(cfg, version,
                delegate(Action<DownloadProgress> progress, CancellationToken token)
            {
                return C2RDownloader.EnsureBootstrap(cfg, version, log, progress, token);
            });
        }

        private static T RunWithProgress<T>(
            InstallConfig cfg, string version,
            Func<Action<DownloadProgress>, CancellationToken, T> action)
        {
            if (!cfg.ShowProgress)
            {
                return action(null, CancellationToken.None);
            }

            CancellationTokenSource cts = new CancellationTokenSource();
            ProgressForm form = new ProgressForm(version, cts);
            try
            {
                T result = default(T);
                Exception error = null;
                Task task = null;

                form.Shown += delegate
                {
                    task = Task.Run(delegate
                    {
                        try
                        {
                            result = action(
                                delegate(DownloadProgress progress) { form.Report(progress); },
                                cts.Token);
                        }
                        catch (Exception ex)
                        {
                            error = ex;
                        }
                        finally
                        {
                            form.MarkCompleted();
                            try
                            {
                                if (form.IsHandleCreated && !form.IsDisposed)
                                {
                                    form.BeginInvoke(new Action(form.Close));
                                }
                            }
                            catch
                            {
                                // Form already gone.
                            }
                        }
                    });
                };

                form.ShowDialog();

                if (form.Cancelled)
                {
                    throw new OperationCanceledException();
                }
                if (task != null)
                {
                    try { task.Wait(); } catch { }
                }
                if (error != null)
                {
                    throw error;
                }
                return result;
            }
            finally
            {
                // A cancelled run leaves a background thread calling Cancel();
                // disposing the source under it would throw ObjectDisposedException.
                if (!form.Cancelled)
                {
                    cts.Dispose();
                }
                form.Dispose();
            }
        }

        private static void ReportError(string message)
        {
            try
            {
                Directory.CreateDirectory(Paths.LogDirectory);
                File.AppendAllText(
                    Path.Combine(Paths.LogDirectory, "last-error.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + message + Environment.NewLine);
            }
            catch
            {
                // Ignore.
            }

            if (ConsoleHelper.HasConsole)
            {
                try { Console.Error.WriteLine(message); } catch { }
            }

            MessageBox.Show(message, "OfficeGO",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        private static void ReportFatal(string message)
        {
            try
            {
                Directory.CreateDirectory(Paths.LogDirectory);
                File.AppendAllText(
                    Path.Combine(Paths.LogDirectory, "last-error.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + message + Environment.NewLine);
            }
            catch
            {
                // Never fail while reporting a failure.
            }

            if (ConsoleHelper.HasConsole)
            {
                try { Console.Error.WriteLine(message); } catch { }
            }

            MessageBox.Show(message, "OfficeGO",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        private static bool IsAdministrator()
        {
            try
            {
                using (WindowsIdentity identity = WindowsIdentity.GetCurrent())
                {
                    WindowsPrincipal principal = new WindowsPrincipal(identity);
                    return principal.IsInRole(WindowsBuiltInRole.Administrator);
                }
            }
            catch
            {
                return false;
            }
        }

        private static int Elevate(string[] args)
        {
            try
            {
                ProcessStartInfo info = new ProcessStartInfo();
                info.FileName = Application.ExecutablePath;
                info.Arguments = QuoteArguments(args);
                info.WorkingDirectory = Paths.CurrentDirectory;
                info.UseShellExecute = true;
                info.Verb = "runas";
                Process.Start(info);
                return 0;
            }
            catch (Win32Exception)
            {
                // User declined UAC.
                if (!ConsoleHelper.HasConsole)
                {
                    MessageBox.Show("安装需要管理员权限。", "OfficeGO",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return 7;
            }
            catch (Exception ex)
            {
                ReportError("无法以管理员身份启动: " + ex.Message);
                return 7;
            }
        }

        private static string QuoteArguments(string[] args)
        {
            List<string> quoted = new List<string>();
            foreach (string arg in args)
            {
                quoted.Add("\"" + arg.Replace("\"", "\\\"") + "\"");
            }
            return string.Join(" ", quoted.ToArray());
        }

        private static void PrintDryRun(InstallConfig cfg, Logger log)
        {
            if (cfg.Warnings.Count > 0)
            {
                Console.WriteLine("=== 配置警告 ===");
                foreach (string warning in cfg.Warnings)
                {
                    Console.WriteLine("  - " + warning);
                }
                Console.WriteLine();
            }

            Console.WriteLine("=== 配置 ===");
            Console.WriteLine("INI      : " + (string.IsNullOrEmpty(cfg.IniPath) ? "(内置默认)" : cfg.IniPath));
            Console.WriteLine("产品     : " + cfg.Product);
            Console.WriteLine("通道     : " + cfg.ChannelCanonical + " (" + cfg.ChannelFfn + ")");
            Console.WriteLine("架构     : " + cfg.Arch);
            Console.WriteLine("语言     : " + string.Join(", ", cfg.Languages.ToArray()));
            Console.WriteLine("版本     : " + (string.IsNullOrEmpty(cfg.Version) ? "(自动)" : cfg.Version));
            Console.WriteLine("排除组件 : " + string.Join(", ", cfg.ExcludedApps.ToArray()));
            Console.WriteLine("策略     : " + cfg.Prefer + (cfg.OfflineOnly ? " (仅离线)" : ""));
            Console.WriteLine("下载模式 : " + cfg.DownloadMode);
            Console.WriteLine("线程数   : " + cfg.Threads);
            Console.WriteLine("看门狗   : " + cfg.MinSpeedKBps + " KB/s，窗口 " + cfg.StallSeconds + " 秒");
            Console.WriteLine("源目录   : " + (string.IsNullOrEmpty(cfg.SourcePath) ? "(无)" : cfg.SourcePath));
            Console.WriteLine("下载目录 : " + cfg.ResolveDownloadRoot());
            Console.WriteLine();

            List<C2RSource> sources = SourceScanner.Scan(cfg, log);
            Console.WriteLine("=== 离线包 ===");
            if (sources.Count == 0)
            {
                Console.WriteLine("(未找到完整离线包)");
            }
            else
            {
                foreach (C2RSource source in sources)
                {
                    Console.WriteLine("  " + source.Version + "  " + source.Arch + "  " +
                                      string.Join(",", source.Languages.ToArray()) + "  " + source.RootPath);
                }
            }
            Console.WriteLine();

            try
            {
                string version = ResolveVersion(cfg, sources, log);
                Console.WriteLine("=== 决策 ===");
                Console.WriteLine("目标版本 : " + (string.IsNullOrEmpty(version) ? "(无法确定)" : version));
                if (string.IsNullOrEmpty(version))
                {
                    Console.WriteLine("安装方式 : 不可用（缺少匹配离线包，且已禁用在线下载）");
                    return;
                }

                C2RSource best = SourceScanner.FindBest(sources, version, cfg.InstallArch, cfg.Languages);
                if (best != null &&
                    !string.Equals(cfg.Prefer, "Online", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("安装方式 : 离线 (" + best.RootPath + ")");
                }
                else if (cfg.OfflineOnly || string.Equals(cfg.Prefer, "Offline", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("安装方式 : 不可用（缺少匹配离线包，且已禁用在线下载）");
                }
                else
                {
                    bool fullDownload =
                        string.Equals(cfg.DownloadMode, "DownloadOnly", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(cfg.DownloadMode, "DownloadThenInstall", StringComparison.OrdinalIgnoreCase);

                    Console.WriteLine(fullDownload
                        ? "安装方式 : 下载完整包 -> " + cfg.ResolveDownloadRoot()
                        : "安装方式 : 在线安装（仅下载 C2R 引导，其余由 C2R 从 CDN 完成）");

                    if (string.Equals(cfg.DownloadMode, "DownloadOnly", StringComparison.OrdinalIgnoreCase))
                    {
                        Console.WriteLine("后续步骤 : 仅下载，不安装");
                    }

                    List<C2RFile> files = fullDownload
                        ? C2RDownloader.BuildFileList(cfg, version)
                        : C2RDownloader.BuildBootstrapFileList(cfg, version);
                    foreach (C2RFile file in files)
                    {
                        Console.WriteLine("  " + file.Url);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("=== 决策 ===");
                Console.WriteLine("无法确定版本: " + ex.Message);
            }
        }
    }
}
