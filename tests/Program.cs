using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using OfficeInstaller.Core;

namespace OfficeInstaller.Tests
{
    internal static class Program
    {
        private static int _passed;
        private static int _failed;

        private static int Main()
        {
            Run("INI 解析", TestIniParsing);
            Run("默认配置", TestDefaults);
            Run("通道别名与校验", TestChannel);
            Run("LCID 映射", TestLcid);
            Run("下载文件清单", TestFileList);
            Run("安装参数拼装", TestArguments);
            Run("离线包扫描", TestScanner);
            Run("离线包完整性", TestSourceComplete);
            Run("版本比较", TestVersionCompare);
            Run("路径解析：相对日志", TestPaths);
            Run("下载模式与优先级", TestDownloadMode);
            Run("Visio / Project 支持", TestVisioProject);
            Run("单独安装 Visio / Project", TestStandaloneAddons);
            Run("多产品密钥", TestMultiProductKeys);
            Run("ODT 配置导出", TestOdtExport);
            Run("宽松配置回退", TestLenientConfig);
            Run("大小写不敏感", TestCaseInsensitiveIni);
            Run("在线安装参数", TestStreamingArgs);
            Run("下载目录选择", TestDownloadRoot);
            Run("下载进度计数", TestProgressAccounting);
            Run("多线程与分段进度", TestThreadsAndSegments);
            Run("下载看门狗阈值与窗口", TestSpeedWatchdog);
            Run("INI 生成与回读", TestIniWriter);
            Run("ARM64 选项", TestArm64);
            Run("产品目录", TestProductCatalog);
            Run("产品组件映射", TestProductApps);
            Run("双架构与语言", TestBothArchAndLanguages);
            Run("LTSC 判定", TestLtscDetection);
            Run("产品密钥规则", TestProductKey);
            Run("OSPP 状态解析", TestOsppStatus);
            Run("平台识别与产品矩阵", TestPlatformCatalog);
            Run("版本固定规则", TestVersionPinning);
            Run("产品类型与 Visio/Project 适配", TestProductTypes);
            Run("快捷预设与密钥识别", TestQuickSetup);
            Run("单产品模式", TestSingleProducts);
            Run("密钥解码与查表", TestKeyDecoding);

            Console.WriteLine();
            Console.WriteLine("通过 " + _passed + "，失败 " + _failed);
            return _failed == 0 ? 0 : 1;
        }

        private static void Run(string name, Action test)
        {
            try
            {
                test();
                _passed++;
                Console.WriteLine("[PASS] " + name);
            }
            catch (Exception ex)
            {
                _failed++;
                Console.WriteLine("[FAIL] " + name + ": " + ex.Message);
            }
        }

        private static void TestIniParsing()
        {
            string dir = NewTempDir();
            string path = Path.Combine(dir, "test.ini");
            File.WriteAllText(path,
                "; comment\n" +
                "[office]\n" +
                "Product=O365HomePremRetail\n" +
                "Languages=zh-CN, en-US ; inline comment\n" +
                "Quoted=\"C:\\Office Data\"\n" +
                "[source]\n" +
                "ScanDrives=False\n" +
                "Prefer=Offline\n");

            IniFile ini = IniFile.Load(path);
            Equal("O365HomePremRetail", ini.Get("office", "Product", null));
            Equal("zh-CN, en-US", ini.Get("office", "Languages", null));
            Equal("C:\\Office Data", ini.Get("office", "Quoted", null));
            Equal("False", ini.Get("source", "ScanDrives", null));
            List<string> langs = ini.GetList("office", "Languages", null);
            Equal(2, langs.Count);
            Equal("en-US", langs[1]);
        }

        private static void TestDefaults()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            Equal("O365ProPlusRetail", cfg.Product);
            Equal("Current", cfg.ChannelCanonical);
            Equal("492350f6-3a01-4f97-b9c0-c7c6ddf67d60", cfg.ChannelFfn);
            Equal("x64", cfg.Arch);
            Equal(1, cfg.Languages.Count);
            Equal("zh-CN", cfg.Languages[0]);
            Equal("Auto", cfg.Prefer);
            Equal("O365ProPlusRetail.16_zh-CN_x-none", cfg.ProductAdd);
        }

        private static void TestChannel()
        {
            string canonical;
            string ffn;
            Equal(null, C2RConstants.ResolveChannel("Monthly", out canonical, out ffn));
            Equal("Current", canonical);
            Equal("492350f6-3a01-4f97-b9c0-c7c6ddf67d60", ffn);

            Equal(null, C2RConstants.ResolveChannel("PerpetualVL2024", out canonical, out ffn));
            Equal("PerpetualVL2024", canonical);
            Equal("7983bac0-e531-40cf-be00-fd24fe66619c", ffn);

            string error = C2RConstants.ResolveChannel("NoSuchChannel", out canonical, out ffn);
            True(error != null, "未知通道应报错");
        }

        private static void TestLcid()
        {
            int lcid;
            True(C2RConstants.TryGetLcid("zh-CN", out lcid), "zh-CN 应存在");
            Equal(2052, lcid);
            True(C2RConstants.TryGetLcid("en-US", out lcid), "en-US 应存在");
            Equal(1033, lcid);
            True(!C2RConstants.TryGetLcid("xx-XX", out lcid), "未知语言不应通过");
        }

        private static void TestFileList()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            List<C2RFile> files = C2RDownloader.BuildFileList(cfg, "16.0.1.2");
            Equal(8, files.Count);
            True(files[0].Url.EndsWith("/v64_16.0.1.2.cab"), "版本 cab URL");
            True(Contains(files, "i640.cab"), "缺少 i640.cab");
            True(Contains(files, "i642052.cab"), "缺少 zh-CN i cab");
            True(Contains(files, "stream.x64.zh-cn.dat"), "缺少语言 stream");

            InstallConfig x86 = InstallConfig.Load(null, new CommandLine());
            x86.Arch = "x86";
            x86.Normalize();
            List<C2RFile> x86Files = C2RDownloader.BuildFileList(x86, "16.0.1.2");
            True(Contains(x86Files, "i320.cab"), "x86 缺少 i320.cab");
            if (Environment.Is64BitOperatingSystem)
            {
                True(Contains(x86Files, "i640.cab"), "x64 系统上的 x86 安装需要 i640 引导");
                True(Contains(x86Files, "i642052.cab"), "x64 系统上的 x86 安装需要语言引导 cab");
            }
        }

        private static void TestArguments()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            C2RSource source = new C2RSource();
            string root = NewTempDir();
            Directory.CreateDirectory(Path.Combine(root, "Office"));
            source.RootPath = root + Path.DirectorySeparatorChar;
            source.Version = "16.0.1.2";
            source.Arch = "x64";

            string args = C2RInstaller.BuildArguments(source, cfg);
            True(args.Contains("deliverymechanism=492350f6"), "缺少通道");
            True(args.Contains("mediatype.16=Local"), "缺少 mediatype");
            True(args.Contains("sourcetype.16=Local"), "缺少 sourcetype");
            True(args.Contains("version.16=16.0.1.2"), "缺少版本");
            True(args.Contains("baseurl.16=\"" + root + "\""), "baseurl 应去掉尾部斜杠");
            True(args.Contains("productstoadd=\"O365ProPlusRetail.16_zh-CN_x-none\""), "缺少产品");
            True(args.Contains("O365ProPlusRetail.excludedapps.16=groove,lync,onedrive,teams"), "缺少排除组件");
            cfg.ExcludedApps = new List<string> { "OneNote", "OneDrive" };
            args = C2RInstaller.BuildArguments(source, cfg);
            True(args.Contains("O365ProPlusRetail.excludedapps.16=onenote,onedrive"),
                "排除组件应以小写传给 OfficeClickToRun");
            cfg.ExcludedApps = new List<string> { "Groove", "Lync", "OneDrive", "Teams" };
            True(args.Contains("displaylevel=True"), "默认显示 Office 安装界面");
            cfg.ShowOfficeUI = false;
            args = C2RInstaller.BuildArguments(source, cfg);
            True(args.Contains("displaylevel=False"), "可关闭 Office 界面");

            Equal("UNC", C2RInstaller.DetectSourceType(@"\\server\share"));
            Equal("Local", C2RInstaller.DetectSourceType(root));
        }

        private static void TestLenientConfig()
        {
            InstallConfig cfg = InstallConfig.Load(
                WriteIni(
                    "[office]\n" +
                    "Channel=Nope\n" +
                    "Arch=mips\n" +
                    "Languages=xx-XX,zh-CN\n" +
                    "Version=abc\n" +
                    "[source]\n" +
                    "Prefer=Sometimes\n" +
                    "DownloadMode=Whatever\n" +
                    "KmsPort=99999\n"),
                new CommandLine());

            Equal("Current", cfg.ChannelCanonical);
            Equal("x64", cfg.Arch);
            Equal(1, cfg.Languages.Count);
            Equal("zh-CN", cfg.Languages[0]);
            Equal(string.Empty, cfg.Version);
            Equal("Auto", cfg.Prefer);
            Equal("Auto", cfg.DownloadMode);
            Equal(1688, cfg.KmsPort);
            True(cfg.Warnings.Count >= 5, "应产生多条回退警告");
        }

        private static void TestCaseInsensitiveIni()
        {
            InstallConfig cfg = InstallConfig.Load(
                WriteIni(
                    "[OFFICE]\n" +
                    "PRODUCT=o365homepremretail\n" +
                    "CHANNEL=CURRENT\n" +
                    "ARCH=X64\n" +
                    "LANGUAGES=zh-cn\n" +
                    "EXCLUDEDAPPS=word,TEAMS\n" +
                    "[SOURCE]\n" +
                    "DOWNLOADMODE=DOWNLOADONLY\n" +
                    "PREFER=AUTO\n" +
                    "[UI]\n" +
                    "PROGRESS=TRUE\n"),
                new CommandLine());

            Equal("O365HomePremRetail", cfg.Product);
            Equal("Current", cfg.ChannelCanonical);
            Equal("x64", cfg.Arch);
            Equal("zh-CN", cfg.Languages[0]);
            Equal("Word", cfg.ExcludedApps[0]);
            Equal("Teams", cfg.ExcludedApps[1]);
            Equal("DownloadOnly", cfg.DownloadMode);
            True(cfg.ShowProgress, "PROGRESS=TRUE 应生效");
            Equal(0, cfg.Warnings.Count);
        }

        private static void TestStreamingArgs()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            string args = C2RInstaller.BuildStreamingArguments(cfg, "16.0.1.2");
            True(args.Contains("mediatype.16=CDN"), "应为 CDN 流式安装");
            True(args.Contains("sourcetype.16=CDN"), "sourcetype 应为 CDN");
            True(args.Contains("baseurl.16=\"http://officecdn.microsoft.com/db/492350f6-3a01-4f97-b9c0-c7c6ddf67d60\""),
                "流式安装应带 CDN baseurl");
            True(!args.Contains("baseurl.16=\"\""), "baseurl 不能为空");
            True(args.Contains("version.16=16.0.1.2"), "缺少版本");

            List<C2RFile> boot = C2RDownloader.BuildBootstrapFileList(cfg, "16.0.1.2");
            True(boot.Count >= 2, "引导文件数量不足");
            True(Contains(boot, "i640.cab"), "缺少 i640.cab");
            True(Contains(boot, "i642052.cab"), "缺少语言引导 cab");
        }

        private static void TestDownloadRoot()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            True(cfg.ShowProgress, "进度条应默认开启");

            string dir = NewTempDir();
            string old = Environment.CurrentDirectory;
            try
            {
                Environment.CurrentDirectory = dir;
                Equal(Path.GetFullPath(dir), cfg.ResolveDownloadRoot());
            }
            finally
            {
                Environment.CurrentDirectory = old;
            }
        }

        private static void TestProgressAccounting()
        {
            DownloadProgress last = null;
            ProgressState state = new ProgressState(100, true, delegate(DownloadProgress p) { last = p; });

            state.BeginFile(0);
            state.Add(40);
            // Simulate a failed attempt, then a retry that resumes at 40 bytes.
            state.BeginFile(40);
            state.Add(60);
            state.CompleteFile();
            Equal(100L, last.BytesDownloaded);

            // Simulate a retry where the server ignored Range and restarted at 0.
            state.BeginFile(0);
            state.Add(100);
            state.CompleteFile();
            Equal(200L, last.BytesDownloaded);

            // Two v-cab entries are two files and both count.
            ProgressState second = new ProgressState(24, true, delegate(DownloadProgress p) { last = p; });
            second.BeginFile(0); second.Add(12); second.CompleteFile();
            second.BeginFile(0); second.Add(12); second.CompleteFile();
            Equal(24L, last.BytesDownloaded);
            True(last.TotalKnown, "总量应标记为已知");
        }

        private static void TestThreadsAndSegments()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            Equal(8, cfg.Threads);

            cfg = InstallConfig.Load(WriteIni("[source]\nThreads=99\n"), new CommandLine());
            Equal(8, cfg.Threads);
            True(cfg.Warnings.Count > 0, "超限应产生警告");

            DownloadProgress last = null;
            ProgressState state = new ProgressState(100, true, delegate(DownloadProgress p) { last = p; });
            state.BeginSegmentedFile(2);
            state.SetSegment(0, 40);
            state.SetSegment(1, 30);
            state.CompleteFile();
            Equal(70L, last.BytesDownloaded);

            // Fallback to single-stream must discard partial segment accounting.
            state.BeginSegmentedFile(2);
            state.SetSegment(0, 50);
            state.BeginFile(0);
            state.Add(10);
            state.CompleteFile();
            Equal(80L, last.BytesDownloaded);
        }

        private static void TestSpeedWatchdog()
        {
            // 绝对下限：256 KB/s，30 秒 = 连续 3 个 10 秒窗口。
            C2RDownloader.SpeedWatchdog slow =
                new C2RDownloader.SpeedWatchdog(256 * 1024, 30, null, 1);
            double rate;
            True(!Feed(slow, 1024 * 100 * 10, 10, out rate), "第 1 个慢窗口不应重连");
            True(!Feed(slow, 1024 * 100 * 10, 10, out rate), "第 2 个慢窗口不应重连");
            True(Feed(slow, 1024 * 100 * 10, 10, out rate), "第 3 个慢窗口应触发重连");
            True(Math.Abs(rate - 1024 * 100) < 1024, "慢窗口速率计算应接近 100 KB/s");
            Equal(256L * 1024, slow.LastThreshold);

            // 中间恢复一次，慢窗口计数应清零。
            C2RDownloader.SpeedWatchdog recovering =
                new C2RDownloader.SpeedWatchdog(256 * 1024, 30, null, 1);
            Feed(recovering, 1024 * 100 * 10, 10, out rate);
            Feed(recovering, 1024 * 100 * 10, 10, out rate);
            True(!Feed(recovering, 1024 * 1024 * 10, 10, out rate), "速率恢复后不应重连");
            True(!Feed(recovering, 1024 * 100 * 10, 10, out rate), "恢复后重新计数 1");
            True(!Feed(recovering, 1024 * 100 * 10, 10, out rate), "恢复后重新计数 2");
            True(Feed(recovering, 1024 * 100 * 10, 10, out rate), "恢复后再次连续 3 个慢窗口应重连");

            // StallSeconds=60 → 需要 6 个连续慢窗口。
            C2RDownloader.SpeedWatchdog longWindow =
                new C2RDownloader.SpeedWatchdog(256 * 1024, 60, null, 1);
            for (int i = 0; i < 5; i++)
            {
                True(!Feed(longWindow, 1024 * 100 * 10, 10, out rate), "60 秒窗口第 " + (i + 1) + " 个不应重连");
            }
            True(Feed(longWindow, 1024 * 100 * 10, 10, out rate), "60 秒窗口第 6 个应重连");

            // 相对阈值：峰值 40 MB/s、8 线程 → 阈值 40/8/3 ≈ 1.67 MB/s。
            ProgressState state = new ProgressState(0, false, null);
            typeof(ProgressState)
                .GetField("_peakSpeed", BindingFlags.NonPublic | BindingFlags.Instance)
                .SetValue(state, 40.0 * 1024 * 1024);
            C2RDownloader.SpeedWatchdog relative =
                new C2RDownloader.SpeedWatchdog(256 * 1024, 30, state, 8);
            True(!Feed(relative, 1024 * 1024 * 10, 10, out rate), "1 MB/s 低于相对阈值，第 1 个窗口");
            True(!Feed(relative, 1024 * 1024 * 10, 10, out rate), "1 MB/s 低于相对阈值，第 2 个窗口");
            True(Feed(relative, 1024 * 1024 * 10, 10, out rate), "1 MB/s 低于相对阈值，第 3 个窗口应重连");
            Equal(5242880L / 3, relative.LastThreshold);

            // 高于相对阈值时不触发。
            C2RDownloader.SpeedWatchdog fast =
                new C2RDownloader.SpeedWatchdog(256 * 1024, 30, state, 8);
            for (int i = 0; i < 3; i++)
            {
                True(!Feed(fast, 5 * 1024 * 1024 * 10, 10, out rate), "5 MB/s 不应触发重连");
            }

            // 关闭相对阈值后只剩绝对下限：300 KB/s 不应触发重连。
            C2RDownloader.SpeedWatchdog absoluteOnly =
                new C2RDownloader.SpeedWatchdog(256 * 1024, 30, state, 8, false);
            for (int i = 0; i < 3; i++)
            {
                True(!Feed(absoluteOnly, 1024 * 300 * 10, 10, out rate),
                    "关闭相对阈值后 300 KB/s 不应触发重连");
            }
            Equal(256L * 1024, absoluteOnly.LastThreshold);

            // 重置后峰值归零：新的一轮/新文件不用旧的峰值。
            state.ResetSpeedStats();
            Equal(0.0, state.PeakSpeedBytesPerSecond());

            // 重置后相对阈值重新从本轮峰值算。
            typeof(ProgressState)
                .GetField("_peakSpeed", BindingFlags.NonPublic | BindingFlags.Instance)
                .SetValue(state, 8.0 * 1024 * 1024);
            C2RDownloader.SpeedWatchdog oneThread =
                new C2RDownloader.SpeedWatchdog(256 * 1024, 30, state, 1);
            True(!Feed(oneThread, 1024 * 1024 * 10, 10, out rate), "单线程 1 MB/s 达到阈值");
            Equal((long)(8.0 * 1024 * 1024) / 1 / 3, oneThread.LastThreshold);
        }

        private static bool Feed(
            C2RDownloader.SpeedWatchdog watchdog, int bytes, double seconds, out double rate)
        {
            return watchdog.Add(bytes, seconds, out rate);
        }

        private static void TestIniWriter()
        {
            InstallConfig cfg = InstallConfig.Load(
                WriteIni(
                    "[office]\nProduct=ProPlus2024Volume\nChannel=PerpetualVL2024\n" +
                    "InstallVisio=True\nVisioEdition=Std\n[source]\nDownloadMode=DownloadOnly\n" +
                    "Threads=3\nMinSpeedKBps=512\nStallSeconds=15\nSourcePath=D:\\OfficeSource\n" +
                    "[activate]\nKmsEnabled=True\nKmsHost=kms.local\nKmsPort=1688\n"),
                new CommandLine());

            Equal(3, cfg.Threads);
            Equal(512, cfg.MinSpeedKBps);
            Equal(15, cfg.StallSeconds);
            Equal("D:\\OfficeSource", cfg.SourcePath);

            string path = Path.Combine(NewTempDir(), "generated.ini");
            File.WriteAllText(path, IniWriter.Build(cfg));
            InstallConfig round = InstallConfig.Load(path, new CommandLine());

            Equal(cfg.Product, round.Product);
            Equal(cfg.ChannelCanonical, round.ChannelCanonical);
            Equal(cfg.DownloadMode, round.DownloadMode);
            Equal(cfg.KmsHost, round.KmsHost);
            True(round.InstallVisio, "Visio 开关应保留");
            Equal("Std", round.VisioEdition);
            Equal(3, round.Threads);
            Equal(512, round.MinSpeedKBps);
            Equal(15, round.StallSeconds);
            Equal("D:\\OfficeSource", round.SourcePath);
            Equal(0, round.Warnings.Count);
        }

        private static void TestArm64()
        {
            InstallConfig cfg = InstallConfig.Load(
                WriteIni("[office]\nArch=arm64\nProduct=O365ProPlusRetail\n"),
                new CommandLine());

            Equal("arm64", cfg.Arch);
            Equal(0, cfg.Warnings.Count);

            C2RSource source = new C2RSource();
            source.RootPath = "C:\\Office";
            source.Version = "16.0.1.2";
            string args = C2RInstaller.BuildArguments(source, cfg);
            True(args.Contains("platform=x64"), "ARM64 应安装 x64 版");

            List<C2RFile> files = C2RDownloader.BuildFileList(cfg, "16.0.1.2");
            True(Contains(files, "i640.cab"), "ARM64 仍使用 x64 源");
            True(Contains(files, "stream.x64.x-none.dat"), "ARM64 仍使用 x64 stream");
        }

        private static void TestProductCatalog()
        {
            True(ProductCatalog.All.Count >= 80, "产品数量应足够");
            Equal("ProPlus2024Volume", ProductCatalog.Find("proplus2024volume").Id);
            True(ProductCatalog.Find("ProPlus2024Volume").Name.Contains("专业增强版"), "中文名称");
            Equal("Word2024Retail", ProductCatalog.ParseId("Word 2024 (Word2024Retail)"));
            Equal("CustomId", ProductCatalog.ParseId("CustomId"));

            InstallConfig cfg = InstallConfig.Load(
                WriteIni("[office]\nProduct=Professional2024Retail\nInstallVisio=True\nVisioEdition=Pro\n"),
                new CommandLine());
            Equal("VisioPro2024Retail", cfg.ResolveProductIds()[1]);
        }

        private static void TestProductApps()
        {
            ProductEntry m365 = ProductCatalog.Find("O365ProPlusRetail");
            True(m365 != null && m365.Apps != null && m365.Apps.Length == 11, "M365 应有 11 个组件");
            True(Array.IndexOf(m365.Apps, "Teams") >= 0, "M365 应含 Teams");

            ProductEntry word = ProductCatalog.Find("Word2024Retail");
            True(word != null && word.Apps.Length == 1 && word.Apps[0] == "Word", "单应用产品只列自身");
            True(word.LockApps, "单应用产品组件应锁定");

            ProductEntry visio = ProductCatalog.Find("VisioPro2024Retail");
            True(visio != null && visio.Apps.Length == 0, "Visio 不应显示组件");

            ProductEntry ltsc2024 = ProductCatalog.Find("ProPlus2024Volume");
            True(Array.IndexOf(ltsc2024.Apps, "Publisher") < 0, "2024 不应再有 Publisher");
            True(Array.IndexOf(ltsc2024.Apps, "Groove") < 0, "2024 不应再有 Groove");
            True(Array.IndexOf(ltsc2024.Apps, "Lync") >= 0, "LTSC 2024 可选 Skype for Business");

            ProductEntry standard = ProductCatalog.Find("Standard2024Volume");
            True(Array.IndexOf(standard.Apps, "Access") < 0, "标准版不应有 Access");

            ProductEntry home = ProductCatalog.Find("Home2024Retail");
            True(Array.IndexOf(home.Apps, "Outlook") < 0, "家庭版 2024 不含 Outlook");

            True(ProductCatalog.AllowedApps("NoSuchProduct") == null, "未知产品返回 null");

            foreach (ProductEntry entry in ProductCatalog.All)
            {
                True(entry.Apps != null, "产品缺少组件定义: " + entry.Id);
                if (entry.Apps.Length == 0)
                {
                    string id = entry.Id.ToLowerInvariant();
                    True(id.StartsWith("visio") || id.StartsWith("project") || id.StartsWith("skype"),
                        "只有独立产品可以没有组件: " + entry.Id);
                }
            }

            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "Word2024Retail";
            cfg.ExcludedApps = new List<string> { "Word", "Teams" };
            cfg.Normalize();
            Equal(0, cfg.ExcludedApps.Count);

            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "Standard2024Volume";
            cfg.ExcludedApps = new List<string> { "Access", "Publisher", "Word" };
            cfg.Normalize();
            True(!cfg.ExcludedApps.Contains("Access"), "应过滤标准版没有的 Access");
            True(!cfg.ExcludedApps.Contains("Publisher"), "应过滤 2024 没有的 Publisher");
            True(cfg.ExcludedApps.Contains("Word"), "应保留产品包含的组件");

            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "VisioPro2024Retail";
            cfg.ExcludedApps = new List<string> { "Word" };
            cfg.Normalize();
            Equal(0, cfg.ExcludedApps.Count);
        }

        private static void TestBothArchAndLanguages()
        {
            True(LanguageCatalog.All.Count >= 10, "常用语言数量");
            Equal("zh-CN", LanguageCatalog.Find("ZH-CN").Code);

            InstallConfig cfg = InstallConfig.Load(
                WriteIni("[office]\nArch=x86+x64\nLanguages=zh-CN,en-US\n"),
                new CommandLine());

            Equal("both", cfg.Arch);
            Equal("x64", cfg.InstallArch);

            List<C2RFile> files = C2RDownloader.BuildFileList(cfg, "16.0.1.2");
            True(Contains(files, "i640.cab"), "应有 x64 核心");
            True(Contains(files, "i320.cab"), "应有 x86 核心");
            True(Contains(files, "stream.x64.x-none.dat"), "应有 x64 stream");
            True(Contains(files, "stream.x86.x-none.dat"), "应有 x86 stream");

            C2RSource source = new C2RSource();
            source.RootPath = "C:\\Office";
            source.Version = "16.0.1.2";
            string args = C2RInstaller.BuildArguments(source, cfg);
            True(args.Contains("platform=x64"), "组合架构安装 x64");
            True(args.Contains("culture=zh-CN"), "第一语言作为显示语言");
        }

        private static void TestScanner()
        {
            string root = NewTempDir();
            string data = Path.Combine(root, "Office", "Data");
            string versionDir = Path.Combine(data, "16.0.9.9");
            Directory.CreateDirectory(versionDir);

            Touch(Path.Combine(data, "v64_16.0.9.9.cab"));
            Touch(Path.Combine(versionDir, "i640.cab"));
            Touch(Path.Combine(versionDir, "s640.cab"));
            Touch(Path.Combine(versionDir, "i642052.cab"));
            Touch(Path.Combine(versionDir, "s642052.cab"));
            Touch(Path.Combine(versionDir, "stream.x64.x-none.dat"));
            Touch(Path.Combine(versionDir, "stream.x64.zh-cn.dat"));

            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.ScanPaths = new List<string> { root };
            cfg.ScanDrives = false;

            List<C2RSource> sources = SourceScanner.Scan(cfg, Logger.Disabled());
            True(sources.Count >= 1, "应找到一个离线包");
            Equal("16.0.9.9", sources[0].Version);
            Equal(root, sources[0].RootPath);

            // Incomplete package must be rejected.
            File.Delete(Path.Combine(versionDir, "stream.x64.zh-cn.dat"));
            sources = SourceScanner.Scan(cfg, Logger.Disabled());
            Equal(0, sources.Count);
        }

        private static void TestSourceComplete()
        {
            string root = NewTempDir();
            string data = Path.Combine(root, "Office", "Data");
            string versionDir = Path.Combine(data, "16.0.9.9");
            Directory.CreateDirectory(versionDir);

            C2RSource source = new C2RSource();
            source.RootPath = root;
            source.DataPath = data;
            source.Version = "16.0.9.9";
            source.Arch = "x64";
            source.Languages = new List<string> { "zh-CN" };

            List<string> missing = new List<string>();
            True(!SourceScanner.IsComplete(source, missing), "缺文件时不应完整");
            True(missing.Count > 0, "应列出缺失项");

            Touch(Path.Combine(data, "v64_16.0.9.9.cab"));
            Touch(Path.Combine(versionDir, "i640.cab"));
            Touch(Path.Combine(versionDir, "s640.cab"));
            Touch(Path.Combine(versionDir, "i642052.cab"));
            Touch(Path.Combine(versionDir, "s642052.cab"));
            Touch(Path.Combine(versionDir, "stream.x64.x-none.dat"));
            Touch(Path.Combine(versionDir, "stream.x64.zh-cn.dat"));

            missing.Clear();
            True(SourceScanner.IsComplete(source, missing), "文件齐备时应完整");
            Equal(0, missing.Count);
        }

        private static void TestVersionCompare()
        {
            True(SourceScanner.CompareVersions("16.0.2.0", "16.0.1.9") > 0, "16.0.2.0 > 16.0.1.9");
            True(SourceScanner.CompareVersions("16.0.1.9", "16.0.2.0") < 0, "16.0.1.9 < 16.0.2.0");
            Equal(0, SourceScanner.CompareVersions("16.0.1.9", "16.0.1.9"));
        }

        private static void TestPaths()
        {
            True(Paths.DefaultCache.EndsWith("OfficeGO" + Path.DirectorySeparatorChar + "Source"),
                "默认缓存路径");
            True(Paths.NewLogFile().Contains("logs"), "日志在 logs 目录");
        }

        private static void TestDownloadMode()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            Equal("Auto", cfg.DownloadMode);

            cfg = InstallConfig.Load(null, CommandLine.Parse(new[] { "--download-only" }));
            Equal("DownloadOnly", cfg.DownloadMode);

            cfg = InstallConfig.Load(null, CommandLine.Parse(new[] { "--download" }));
            Equal("DownloadThenInstall", cfg.DownloadMode);

            string ini = WriteIni("[source]\nDownloadMode=DownloadOnly\n");
            cfg = InstallConfig.Load(ini, CommandLine.Parse(new[] { "--download" }));
            Equal("DownloadThenInstall", cfg.DownloadMode);

            cfg = InstallConfig.Load(
                WriteIni("[source]\nDownloadMode=Streaming\n"), new CommandLine());
            Equal("Streaming", cfg.DownloadMode);
            cfg = InstallConfig.Load(
                WriteIni("[source]\nDownloadMode=stream\n"), new CommandLine());
            Equal("Streaming", cfg.DownloadMode);

            string iniFlag = WriteIni("[source]\nDownloadOnly=True\n");
            cfg = InstallConfig.Load(iniFlag, new CommandLine());
            Equal("DownloadOnly", cfg.DownloadMode);

            InstallConfig fallback = InstallConfig.Load(
                WriteIni("[source]\nOfflineOnly=True\nDownloadMode=DownloadOnly\n"),
                new CommandLine());
            Equal("Auto", fallback.DownloadMode);
            True(fallback.Warnings.Count > 0, "冲突配置应产生警告");

            CommandLine uninstall = CommandLine.Parse(new[] { "--uninstall" });
            True(uninstall.Uninstall && !uninstall.UninstallClean, "解析 --uninstall");
            uninstall = CommandLine.Parse(new[] { "--uninstall-clean" });
            True(uninstall.Uninstall && uninstall.UninstallClean, "解析 --uninstall-clean");
            uninstall = CommandLine.Parse(new[] { "--uninstall-all" });
            True(uninstall.Uninstall && uninstall.UninstallAll, "解析 --uninstall-all");

            bool bothFlags = false;
            try
            {
                CommandLine.Parse(new[] { "--download", "--download-only" });
            }
            catch (ConfigException)
            {
                bothFlags = true;
            }
            True(bothFlags, "两个下载开关不能同时使用");
        }

        private static string WriteIni(string content)
        {
            string path = Path.Combine(NewTempDir(), "test.ini");
            File.WriteAllText(path, content);
            return path;
        }

        private static void TestVisioProject()
        {
            string ini = WriteIni(
                "[office]\n" +
                "Product=ProPlus2024Volume\n" +
                "Channel=PerpetualVL2024\n" +
                "InstallVisio=True\n" +
                "VisioEdition=Std\n" +
                "InstallProject=True\n" +
                "ProjectEdition=Pro\n");

            InstallConfig cfg = InstallConfig.Load(ini, new CommandLine());
            List<string> ids = cfg.ResolveProductIds();
            Equal(3, ids.Count);
            Equal("ProPlus2024Volume", ids[0]);
            Equal("VisioStd2024Volume", ids[1]);
            Equal("ProjectPro2024Volume", ids[2]);

            string add = cfg.ProductAdd;
            True(add.Contains("ProPlus2024Volume.16_zh-CN_x-none"), "主产品 token");
            True(add.Contains("|VisioStd2024Volume.16_zh-CN_x-none"), "Visio token");
            True(add.Contains("|ProjectPro2024Volume.16_zh-CN_x-none"), "Project token");

            // Retail mapping when the base product is not a Volume SKU.
            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.InstallVisio = true;
            cfg.VisioEdition = "Pro";
            cfg.InstallProject = true;
            cfg.ProjectEdition = "Std";
            cfg.Channel = "Current";
            cfg.Normalize();
            ids = cfg.ResolveProductIds();
            Equal("VisioProRetail", ids[1]);
            Equal("ProjectStdRetail", ids[2]);

            InstallConfig lenient = InstallConfig.Load(
                WriteIni("[office]\nProduct=O365ProPlusRetail\nInstallVisio=True\nVisioEdition=Ultimate\n"),
                new CommandLine());
            Equal("Pro", lenient.VisioEdition);
            True(lenient.Warnings.Count > 0, "错误版本应产生警告");
        }

        private static void TestStandaloneAddons()
        {
            // 只勾 Visio：Visio 成为主产品，不再附带主套件。
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Retail";
            cfg.InstallVisio = true;
            cfg.VisioEdition = "Std";
            cfg.ExcludedApps = new List<string> { "Access" };
            cfg.PromoteAddonsToStandalone();
            cfg.Normalize();
            Equal("VisioStd2024Retail", cfg.Product);
            True(!cfg.InstallVisio, "提升为主产品后不应再算附带项");
            Equal(1, cfg.ResolveProductIds().Count);
            Equal("VisioStd2024Retail", cfg.ResolveProductIds()[0]);
            True(!cfg.ProductAdd.Contains("ProPlus2024Retail"), "不应包含主套件");

            // 只勾 Project（单产品 VL 模式）→ Project 独立安装。
            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = ProductCatalog.SingleId("2024", true);
            cfg.SingleApps = new List<string> { "Word" };
            cfg.InstallProject = true;
            cfg.ProjectEdition = "Pro";
            cfg.PromoteAddonsToStandalone();
            cfg.Normalize();
            Equal("ProjectPro2024Volume", cfg.Product);
            Equal(0, cfg.SingleApps.Count);
            Equal("ProjectPro2024Volume", cfg.ResolveProductIds()[0]);

            // 两个都勾：一个主产品、一个附带项。
            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Volume";
            cfg.InstallVisio = true;
            cfg.VisioEdition = "Pro";
            cfg.InstallProject = true;
            cfg.ProjectEdition = "Std";
            cfg.PromoteAddonsToStandalone();
            cfg.Normalize();
            Equal("VisioPro2024Volume", cfg.Product);
            True(!cfg.InstallVisio && cfg.InstallProject, "Visio 应提升为主产品");
            List<string> ids = cfg.ResolveProductIds();
            Equal(2, ids.Count);
            Equal("VisioPro2024Volume", ids[0]);
            Equal("ProjectStd2024Volume", ids[1]);
        }

        private static void TestMultiProductKeys()
        {
            string suiteKey = "XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB";
            string suiteKey2 = "FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH";
            string visioKey = "GBNHB-B2G3Q-G42YB-3MFC2-7CJCX";
            string projectKey = "XB4W8-HQN7H-K9CPD-JQP9K-YD2WV";
            string excelKey = "PNHDQ-RCXJD-9RBC9-XTBJY-FGHFT";

            // 产品槽位：套件共用一个，Visio/Project/单个应用各自独立。
            Equal("Office 套件", ProductCatalog.KeySlot("ProPlus2024Volume"));
            Equal("Office 套件", ProductCatalog.KeySlot("Home2024Retail"));
            Equal("Visio", ProductCatalog.KeySlot("VisioPro2024Volume"));
            Equal("Project", ProductCatalog.KeySlot("ProjectStd2024Retail"));
            Equal("Word", ProductCatalog.KeySlot("Word2024Retail"));
            Equal("Excel", ProductCatalog.KeySlot("Excel2024Volume"));
            Equal("Office 套件", QuickSetup.SlotForKey(suiteKey));
            Equal("Visio", QuickSetup.SlotForKey(visioKey));
            Equal("Project", QuickSetup.SlotForKey(projectKey));
            Equal("Excel", QuickSetup.SlotForKey(excelKey));

            // 两个 Office 套件密钥：只保留一个并提示。
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Volume";
            cfg.ProductKeys = new List<string> { suiteKey, suiteKey2 };
            cfg.Normalize();
            Equal(1, cfg.ProductKeys.Count);
            Equal(suiteKey, cfg.ProductKeys[0]);
            True(cfg.Warnings.Count > 0, "重复套件密钥应提示");

            // 套件 + Visio + Project + 单个应用：不同产品可同时保留。
            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Volume";
            cfg.ProductKeys = new List<string> { suiteKey, visioKey, projectKey, excelKey };
            cfg.Normalize();
            Equal(4, cfg.EffectiveActivationKeys().Count);
            Equal(0, cfg.Warnings.Count);

            // 零售 + 批量密钥可混搭（不按批量/零售拒绝）。
            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Retail";
            cfg.ProductKeys = new List<string> { suiteKey, visioKey };
            cfg.Normalize();
            Equal(2, cfg.EffectiveActivationKeys().Count);

            // 同一密钥重复填写只交给 OSPP 一次。
            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Volume";
            cfg.ProductKeys = new List<string> { suiteKey, suiteKey };
            Equal(1, cfg.EffectiveActivationKeys().Count);

            // 加密写入多个密钥并可读回。
            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Volume";
            cfg.ProductKeys = new List<string> { suiteKey, visioKey, projectKey };
            cfg.SaveProductKey = true;
            string ini = IniWriter.Build(cfg);
            True(ini.IndexOf(suiteKey, StringComparison.Ordinal) < 0, "套件密钥不应明文写入");
            True(ini.IndexOf(visioKey, StringComparison.Ordinal) < 0, "Visio 密钥不应明文写入");
            True(ini.IndexOf(projectKey, StringComparison.Ordinal) < 0, "Project 密钥不应明文写入");
            string path = Path.Combine(NewTempDir(), "multi-key.ini");
            File.WriteAllText(path, ini);
            InstallConfig loaded = InstallConfig.Load(path, new CommandLine());
            Equal(3, loaded.ProductKeys.Count);
            Equal(suiteKey, loaded.ProductKeys[0]);
            Equal(visioKey, loaded.ProductKeys[1]);
            Equal(projectKey, loaded.ProductKeys[2]);
        }

        private static void TestOdtExport()
        {
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Volume";
            cfg.Channel = "PerpetualVL2024";
            cfg.Arch = "x64";
            cfg.Languages = new List<string> { "zh-CN", "en-US" };
            cfg.InstallVisio = true;
            cfg.VisioEdition = "Std";
            cfg.ExcludedApps = new List<string> { "Access", "OneDrive" };
            cfg.KmsEnabled = true;
            cfg.KmsHost = "kms.local";
            cfg.ProductKeys.Add("XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB");
            cfg.DownloadMode = "Streaming";
            cfg.Version = "16.0.20527.20150";
            cfg.Normalize();

            List<string> unsupported;
            string xml = OdtConfig.Build(cfg, out unsupported);
            System.Xml.XmlDocument doc = new System.Xml.XmlDocument();
            doc.LoadXml(xml);
            True(xml.Contains("OfficeClientEdition=\"64\""), "架构应为 64");
            True(xml.Contains("Channel=\"PerpetualVL2024\""), "通道应映射");
            True(xml.Contains("Version=\"16.0.20527.20150\""), "版本应写入");
            True(xml.Contains("ID=\"ProPlus2024Volume\""), "主产品应写入");
            True(xml.Contains("ID=\"VisioStd2024Volume\""), "Visio 附加项应写入");
            True(xml.Contains("<ExcludeApp ID=\"Access\" />"), "排除 Access");
            True(xml.Contains("<ExcludeApp ID=\"OneDrive\" />"), "排除 OneDrive");
            True(xml.Contains("<Language ID=\"zh-CN\" />"), "语言应写入");
            True(xml.Contains("Level=\"Full\""), "显示级别应映射");
            True(xml.Contains("Enabled=\"FALSE\""), "自动更新默认关闭");
            True(unsupported.Exists(delegate(string s) { return s.Contains("附加语言"); }), "附加语言应提示");
            True(unsupported.Exists(delegate(string s) { return s.Contains("激活设置"); }), "激活设置应提示");
            True(unsupported.Exists(delegate(string s) { return s.Contains("下载模式"); }), "下载模式应提示");

            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = ProductCatalog.SingleId("2024", false);
            cfg.SingleApps = new List<string> { "Word", "Excel" };
            cfg.Version = "16.0.20527.20150";
            cfg.Normalize();
            xml = OdtConfig.Build(cfg, out unsupported);
            True(xml.Contains("ID=\"Word2024Retail\""), "单产品 Word 应展开");
            True(xml.Contains("ID=\"Excel2024Retail\""), "单产品 Excel 应展开");
            True(!xml.Contains("__Single"), "不应导出伪 ID");
        }

        private static void TestLtscDetection()
        {
            True(ActivationRules.IsLtsc(new List<string> { "ProPlus2024Volume" }), "2024 批量应识别");
            True(ActivationRules.IsLtsc(new List<string> { "Standard2021Volume" }), "2021 批量应识别");
            True(!ActivationRules.IsLtsc(new List<string> { "O365ProPlusRetail" }), "M365 不应识别");
            True(!ActivationRules.IsLtsc(new List<string> { "ProPlus2024Retail" }), "零售不应识别");
            True(ActivationRules.IsLtsc(new List<string> { "Word2024Volume" }), "单产品批量应识别");
            True(!ActivationRules.IsLtsc(new List<string> { "Word2024Retail" }), "单产品零售不应识别");
            True(ActivationRules.IsLtscEditionText("Office24, Office24ProPlus2024VL_KMS_Client edition"),
                "OSPP 文本回退识别");

            List<string> ids = ActivationRules.SplitProductIds("ProPlus2024Volume, VisioPro2024Volume");
            Equal(2, ids.Count);
        }

        private static void TestProductKey()
        {
            True(ActivationRules.LooksLikeProductKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH"), "标准密钥格式");
            True(ActivationRules.LooksLikeProductKey("fxytk njj8c gb6dw 3dyqt 6f7th"), "无短横线也可");
            True(!ActivationRules.LooksLikeProductKey("AAAAA-BBBBB-CCCCC-DDDDD-EEEEE"), "含非法字母应拒绝");
            True(!ActivationRules.LooksLikeProductKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7T"), "位数不足应拒绝");
            True(!ActivationRules.LooksLikeProductKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7THH"), "超过 25 位应拒绝");
            True(!ActivationRules.LooksLikeProductKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TN"), "多个 N 应拒绝");
            True(!ActivationRules.LooksLikeProductKey(null), "空密钥应拒绝");

            int caret;
            bool hadInvalid;
            bool hadOverflow;
            string formatted = ProductKeyFormat.Format(
                "fxytknjj8cgb6dw3dyqt6f7th", out caret, out hadInvalid, out hadOverflow);
            Equal("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH", formatted);
            True(!hadInvalid && !hadOverflow, "纯密钥不应报错");

            formatted = ProductKeyFormat.Format(
                "FXYT-KNJ-J8CGB6DW3DYQT6F7TH", out caret, out hadInvalid, out hadOverflow);
            Equal("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH", formatted);

            string masked = ActivationRules.MaskKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH");
            True(masked.EndsWith("6F7TH"), "脱敏保留末组");
            True(masked.IndexOf("FXYTK", StringComparison.Ordinal) < 0, "脱敏不得包含原文");

            string args = ActivationRules.MaskArguments("/inpkey:FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH /act");
            True(args.IndexOf("FXYTK-NJJ8C", StringComparison.Ordinal) < 0, "参数中的密钥应脱敏");
            True(args.IndexOf("/act", StringComparison.Ordinal) >= 0, "其他参数应保留");

            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlus2024Volume";
            cfg.ProductKeys.Add("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH");
            cfg.Normalize();
            string ini = IniWriter.Build(cfg);
            True(ini.IndexOf("FXYTK", StringComparison.Ordinal) < 0, "密钥不得写入 INI");
            True(ini.IndexOf("ProductKey=", StringComparison.Ordinal) >= 0, "INI 仍保留空的 ProductKey 行");

            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "O365ProPlusRetail";
            cfg.ProductKeys.Add("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH");
            cfg.Normalize();
            True(cfg.Warnings.Count > 0, "订阅版填密钥应提示不适用");

            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "ProPlusVolume";
            cfg.Normalize();
            True(ActivationRules.IsLtsc(new[] { cfg.Product }), "Office 2016 批量应识别");
        }

        private static void TestKeyDecoding()
        {
            DecodedProductKey decoded;
            True(KeyDecoder.TryDecode("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH", out decoded), "2021 ProPlus 应可解码");
            Equal(4709, decoded.Group);
            Equal(0L, decoded.Serial);
            True(decoded.ChecksumValid, "校验位应正确");

            True(KeyDecoder.TryDecode("XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB", out decoded), "2024 ProPlus 应可解码");
            Equal(5024, decoded.Group);

            True(KeyDecoder.TryDecode("XQNVK-8JYDB-WJ9W3-YJ8YR-WFG99", out decoded), "2016 ProPlus 应可解码");
            Equal(3391, decoded.Group);

            // A single mistyped character must fail the checksum.
            True(KeyDecoder.TryDecode("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TJ", out decoded), "篡改密钥仍可解码");
            True(!decoded.ChecksumValid, "篡改密钥应被校验位发现");

            KeyLookupResult ltsc = QuickSetup.MatchKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH");
            Equal(KeyLookupStatus.Recognized, ltsc.Status);
            Equal("ProPlus2021Volume", ltsc.ProductId);
            Equal("PerpetualVL2021", ltsc.Channel);
            True(ltsc.IsVolume, "应为批量版");
            Equal("Volume:GVLK", ltsc.KeyType);
            Equal("X22-53672", ltsc.PartNumber);

            KeyLookupResult office2024 = QuickSetup.MatchKey("XJ2XN-FW8RK-P4HMP-DKDBV-GCVGB");
            Equal(KeyLookupStatus.Recognized, office2024.Status);
            Equal("ProPlus2024Volume", office2024.ProductId);

            KeyLookupResult windows = QuickSetup.MatchKey("W269N-WFGWX-YVC9B-4J6C9-T83GX");
            Equal(KeyLookupStatus.WindowsKey, windows.Status);
            True(windows.Message.IndexOf("Windows", StringComparison.Ordinal) >= 0, "应提示是 Windows 密钥");

            KeyLookupResult badCheck = QuickSetup.MatchKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TJ");
            Equal(KeyLookupStatus.InvalidFormat, badCheck.Status);
            True(badCheck.Message.IndexOf("校验位", StringComparison.Ordinal) >= 0, "应提示校验位错误");

            // Office 2024 Home & Business binding keys are not in pkeyconfig.
            KeyLookupResult binding = QuickSetup.MatchKey("9GNC3-92HJP-FG7D7-PR6WR-37DYT");
            Equal(KeyLookupStatus.Recognized, binding.Status);
            Equal("HomeBusiness2024Retail", binding.ProductId);
            True(binding.AccountBound, "应为绑定型密钥");
            True(binding.Message.IndexOf("绑定", StringComparison.Ordinal) >= 0, "应说明是绑定密钥");

            // Office 365 Home PIN keys are redemption keys (ltPIN).
            KeyLookupResult pin = QuickSetup.MatchKey("D4PDM-8FNB3-CV7M6-K97QT-GMTJW");
            Equal(KeyLookupStatus.Recognized, pin.Status);
            Equal("O365HomePremRetail", pin.ProductId);
            True(pin.AccountBound, "PIN 型密钥应标记为绑定");

            // Perpetual retail keys stay installable.
            KeyLookupResult perpetual = QuickSetup.MatchKey("9GNC3-92HJP-FG7D7-PR6WR-37DYT");
            True(perpetual.AccountBound, "Home & Business 绑定密钥");

            InstallConfig bindingConfig = InstallConfig.Load(null, new CommandLine());
            bindingConfig.Product = "HomeBusiness2024Retail";
            bindingConfig.ProductKeys.Add("9GNC3-92HJP-FG7D7-PR6WR-37DYT");
            bindingConfig.Normalize();
            Equal(0, bindingConfig.ProductKeys.Count);
            True(bindingConfig.Warnings.Count > 0, "绑定密钥应产生提示");
        }

        private static void TestPlatformCatalog()
        {
            Equal(WindowsPlatform.Win7, PlatformCatalog.ClassifyVersion(6, 1));
            Equal(WindowsPlatform.Win10Or11, PlatformCatalog.ClassifyVersion(10, 0));
            Equal("Win7", PlatformCatalog.NormalizePlatform("win7"));
            Equal("Win10Or11", PlatformCatalog.NormalizePlatform("Windows 11"));
            Equal("x64", PlatformCatalog.NormalizeArch("AMD64"));
            Equal("x86", PlatformCatalog.NormalizeArch("i386"));
            Equal("arm64", PlatformCatalog.NormalizeArch("aarch64"));
            Equal(string.Empty, PlatformCatalog.NormalizeArch("mips"));

            string[] win7 = PlatformCatalog.AvailableTypes(PlatformCatalog.PlatformWin7);
            True(Array.IndexOf(win7, ProductCatalog.TypeMicrosoft365) >= 0, "Win7 应支持 M365");
            True(Array.IndexOf(win7, ProductCatalog.TypeOffice2016) >= 0, "Win7 应支持 Office 2016");
            True(Array.IndexOf(win7, ProductCatalog.TypeMondo) >= 0, "Win7 应支持 Mondo");
            True(Array.IndexOf(win7, ProductCatalog.TypeOffice2024) < 0, "Win7 不应提供 2024");
            True(PlatformCatalog.SupportsType("Win10Or11", ProductCatalog.TypeOffice2024), "Win10/11 应支持 2024");

            True(!string.IsNullOrEmpty(PlatformCatalog.Win7FrozenBuild), "Win7 应有固定版本");
            True(VersionPinning.IsBuild(PlatformCatalog.Win7FrozenBuild), "Win7 固定版本应为四段版本号");
        }

        private static void TestVersionPinning()
        {
            string warning;

            string value = VersionPinning.Resolve(
                "Win7", "492350f6-3a01-4f97-b9c0-c7c6ddf67d60", false, string.Empty,
                delegate { throw new Exception("offline"); }, out warning);
            Equal(PlatformCatalog.Win7FrozenBuild, value);
            Equal(null, warning);

            value = VersionPinning.Resolve(
                "Win10Or11", "492350f6-3a01-4f97-b9c0-c7c6ddf67d60", false, "16.0.20000.20000",
                delegate { return "16.0.20527.20150"; }, out warning);
            Equal("16.0.20000.20000", value);
            Equal(null, warning);

            value = VersionPinning.Resolve(
                "Win10Or11", "492350f6-3a01-4f97-b9c0-c7c6ddf67d60", false, string.Empty,
                delegate(string ffn) { return "16.0.20527.20150"; }, out warning);
            Equal("16.0.20527.20150", value);
            Equal(null, warning);

            value = VersionPinning.Resolve(
                "Win10Or11", "492350f6-3a01-4f97-b9c0-c7c6ddf67d60", false, string.Empty,
                delegate { throw new Exception("offline"); }, out warning);
            Equal(PlatformCatalog.KnownLatestBuild("492350f6-3a01-4f97-b9c0-c7c6ddf67d60"), value);
            True(warning != null && warning.Contains("快照"), "离线应提示使用快照");

            value = VersionPinning.Resolve(
                "Win10Or11", "492350f6-3a01-4f97-b9c0-c7c6ddf67d60", true, "16.0.20000.20000",
                delegate { return "16.0.20527.20150"; }, out warning);
            Equal(string.Empty, value);
        }

        private static void TestProductTypes()
        {
            Equal(ProductCatalog.TypeMondo, ProductCatalog.TypeOf("MondoVolume"));
            Equal(ProductCatalog.TypeOffice2016, ProductCatalog.TypeOf("ProPlusVolume"));
            Equal(null, ProductCatalog.TypeOf("CustomId"));

            Equal(7, ProductCatalog.ByType(ProductCatalog.TypeMicrosoft365).Count);
            Equal(29, ProductCatalog.ByType(ProductCatalog.TypeOffice2024).Count);
            Equal(33, ProductCatalog.ByType(ProductCatalog.TypeOffice2021).Count);
            Equal(27, ProductCatalog.ByType(ProductCatalog.TypeOffice2019).Count);
            Equal(19, ProductCatalog.ByType(ProductCatalog.TypeOffice2016).Count);
            Equal(1, ProductCatalog.ByType(ProductCatalog.TypeMondo).Count);
            Equal(116, ProductCatalog.All.Count);

            Equal("2021", ProductCatalog.AddonYear("ProPlus2021Volume"));
            Equal("2024", ProductCatalog.AddonYear("ProPlus2024Retail"));
            Equal("2016", ProductCatalog.AddonYear("ProPlusVolume"));
            Equal(null, ProductCatalog.AddonYear("O365ProPlusRetail"));
            Equal(null, ProductCatalog.AddonYear("MondoVolume"));

            Equal("VisioPro2021Volume", ProductIdMapper.Visio("ProPlus2021Volume", "Pro"));
            Equal("ProjectStd2024Retail", ProductIdMapper.Project("ProPlus2024Retail", "Std"));
            Equal("VisioProVolume", ProductIdMapper.Visio("ProPlusVolume", "Pro"));

            // Retail editions stay on Current; only volume/LTSC SKUs use
            // the perpetual channels.
            Equal("Current", ProductCatalog.RecommendedChannel("ProPlus2021Retail"));
            Equal("Current", ProductCatalog.RecommendedChannel("HomeStudent2021Retail"));
            Equal("Current", ProductCatalog.RecommendedChannel("Standard2019Retail"));
            Equal("Current", ProductCatalog.RecommendedChannel("O365ProPlusRetail"));
            Equal("Current", ProductCatalog.RecommendedChannel("ProPlusVolume"));
            Equal("Current", ProductCatalog.RecommendedChannel("MondoVolume"));
            Equal("PerpetualVL2021", ProductCatalog.RecommendedChannel("ProPlus2021Volume"));
            Equal("PerpetualVL2021", ProductCatalog.RecommendedChannel("ProPlusSPLA2021Volume"));
            Equal("PerpetualVL2024", ProductCatalog.RecommendedChannel("Word2024Volume"));
            Equal("PerpetualVL2019", ProductCatalog.RecommendedChannel("VisioStd2019Volume"));

            True(ActivationRules.IsSubscriptionProduct("O365ProPlusRetail"), "O365 属于订阅版");
            True(!ActivationRules.IsSubscriptionProduct("ProPlus2021Retail"), "2021 零售不是订阅版");
        }

        private static void TestQuickSetup()
        {
            QuickPreset win = QuickSetup.ThreeAppSuite("Win10Or11");
            Equal(ProductCatalog.TypeOffice2024, win.Type);
            Equal("Home2024Retail", win.Product);
            Equal("Current", win.Channel);
            True(!win.ExcludedApps.Contains("Word"), "不应排除 Word");
            True(!win.ExcludedApps.Contains("Excel"), "不应排除 Excel");
            True(!win.ExcludedApps.Contains("PowerPoint"), "不应排除 PowerPoint");
            True(win.ExcludedApps.Contains("OneNote"), "应排除 OneNote");
            True(win.ExcludedApps.Contains("OneDrive"), "应排除 OneDrive");

            QuickPreset win7 = QuickSetup.ThreeAppSuite("Win7");
            Equal(ProductCatalog.TypeOffice2016, win7.Type);
            Equal("HomeStudentRetail", win7.Product);
            Equal("Current", win7.Channel);

            KeyLookupResult ltsc = QuickSetup.MatchKey("FXYTK-NJJ8C-GB6DW-3DYQT-6F7TH");
            Equal(KeyLookupStatus.Recognized, ltsc.Status);
            Equal("ProPlus2021Volume", ltsc.ProductId);
            Equal("PerpetualVL2021", ltsc.Channel);
            True(ltsc.IsVolume, "应为批量版");

            KeyLookupResult lower = QuickSetup.MatchKey("fxytk-njj8c-gb6dw-3dyqt-6f7th");
            Equal(KeyLookupStatus.Recognized, lower.Status);

            KeyLookupResult windows = QuickSetup.MatchKey("W269N-WFGWX-YVC9B-4J6C9-T83GX");
            Equal(KeyLookupStatus.WindowsKey, windows.Status);

            KeyLookupResult invalid = QuickSetup.MatchKey("not-a-key");
            Equal(KeyLookupStatus.InvalidFormat, invalid.Status);

            // The three-app preset must reach OfficeClickToRun with lowercase
            // excluded app names, matching YAOCTRI's install script.
            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = win.Product;
            cfg.ExcludedApps = new List<string>(win.ExcludedApps);
            cfg.Normalize();

            C2RSource source = new C2RSource();
            source.RootPath = NewTempDir() + Path.DirectorySeparatorChar;
            source.Version = "16.0.1.2";
            source.Arch = "x64";
            string args = C2RInstaller.BuildArguments(source, cfg);
            True(args.Contains("Home2024Retail.excludedapps.16=onenote,onedrive"),
                "三件套应以小写排除 OneNote / OneDrive");
            Equal("Home2024Retail.16_zh-CN_x-none", cfg.ProductAdd);
        }

        private static void TestSingleProducts()
        {
            string retail = ProductCatalog.SingleId("2024", false);
            string volume = ProductCatalog.SingleId("2024", true);
            True(ProductCatalog.IsSingle(retail), "应识别单产品 Retail");
            True(ProductCatalog.IsSingle(volume), "应识别单产品 VL");
            Equal("2024", ProductCatalog.SingleYear(retail));
            True(!ProductCatalog.IsSingleVolume(retail), "Retail 不应是 VL");
            True(ProductCatalog.IsSingleVolume(volume), "VL 应识别为批量");

            string[] retailApps = ProductCatalog.SingleAppsFor("2024", false);
            True(Array.IndexOf(retailApps, "Word") >= 0, "单产品应含 Word");
            True(Array.IndexOf(retailApps, "Publisher") < 0, "2024 不应有 Publisher");
            True(Array.IndexOf(retailApps, "Lync") < 0, "2024 Retail 没有 Skype SKU");

            string[] volumeApps = ProductCatalog.SingleAppsFor("2024", true);
            True(Array.IndexOf(volumeApps, "Lync") >= 0, "2024 VL 应含 Skype");

            Equal("Word2024Retail", ProductCatalog.SingleSku("Word", "2024", false));
            Equal("SkypeforBusiness2024Volume", ProductCatalog.SingleSku("Lync", "2024", true));

            InstallConfig cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = retail;
            cfg.SingleApps = new List<string> { "Word", "Excel", "PowerPoint" };
            cfg.Normalize();
            Equal(3, cfg.ResolveProductIds().Count);
            True(cfg.ProductAdd.Contains("Word2024Retail.16_zh-CN_x-none|Excel2024Retail.16_zh-CN_x-none|PowerPoint2024Retail.16_zh-CN_x-none"),
                "单产品 productstoadd 应拼多个 SKU");

            C2RSource source = new C2RSource();
            source.RootPath = NewTempDir() + Path.DirectorySeparatorChar;
            source.Version = "16.0.1.2";
            source.Arch = "x64";
            string args = C2RInstaller.BuildArguments(source, cfg);
            True(!args.Contains("excludedapps.16"), "单产品模式不应写 excludedapps");

            cfg = InstallConfig.Load(null, new CommandLine());
            cfg.Product = "Word2024Retail";
            cfg.Normalize();
            True(ProductCatalog.IsSingle(cfg.Product), "旧单 SKU 应迁移为单产品模式");
            Equal(1, cfg.SingleApps.Count);
            Equal("Word", cfg.SingleApps[0]);
        }

        private static void TestOsppStatus()
        {
            True(ActivationRules.IsLicensed("LICENSE STATUS:  ---LICENSED---"), "已授权");
            True(!ActivationRules.IsLicensed("LICENSE STATUS:  ---UNLICENSED---"), "未授权");
            True(!ActivationRules.IsLicensed("LICENSE STATUS:  ---OOB_GRACE---"), "宽限期");
            True(!ActivationRules.IsLicensed(null), "空输出");
            True(!ActivationRules.IsLicensed(
                "---LICENSED---\n---UNLICENSED---"), "混合状态视为未完全授权");
        }

        private static bool Contains(List<C2RFile> files, string token)
        {
            foreach (C2RFile file in files)
            {
                if (file.Url.EndsWith("/" + token, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private static string NewTempDir()
        {
            string dir = Path.Combine(Path.GetTempPath(), "oi-test-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            return dir;
        }

        private static void Touch(string path)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllText(path, "x");
        }

        private static void True(bool condition, string message)
        {
            if (!condition)
            {
                throw new Exception(message);
            }
        }

        private static void Equal(object expected, object actual)
        {
            if (!object.Equals(expected, actual))
            {
                throw new Exception("期望 [" + expected + "]，实际 [" + actual + "]");
            }
        }
    }
}
