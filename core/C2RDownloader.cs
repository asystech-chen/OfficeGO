using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeInstaller.Core
{
    public sealed class C2RFile
    {
        public string Url;
        public string RelativePath;   // relative to source root (Office\Data\...)
        public long ExpectedSize;
    }

    public sealed class DownloadProgress
    {
        public long TotalBytes;
        public long BytesDownloaded;
        public double BytesPerSecond;
        public string CurrentFile;
        public string Mode;
        public string Status;
        public bool TotalKnown;
        public bool Merging;
        public long MergeBytes;
        public long MergeTotal;
    }

    /// <summary>
    /// Downloads C2R sources. Supports full-source downloads (offline packages)
    /// and a small bootstrap-only download used for streaming installs.
    /// </summary>
    public static partial class C2RDownloader
    {
        private const int MaxAttempts = 3;
        private const int MaxStallReconnects = 3;
        private const long SegmentedThresholdBytes = 64L * 1024 * 1024;

        public static List<C2RFile> BuildFileList(InstallConfig cfg, string version)
        {
            if (string.Equals(cfg.Arch, "both", StringComparison.OrdinalIgnoreCase))
            {
                // Universal package: download both source sets.
                List<C2RFile> all = new List<C2RFile>();
                foreach (C2RFile file in BuildFileListFor(cfg, version, "x64"))
                {
                    AddUnique(all, file.Url, file.RelativePath);
                }
                foreach (C2RFile file in BuildFileListFor(cfg, version, "x86"))
                {
                    AddUnique(all, file.Url, file.RelativePath);
                }
                return all;
            }

            string arch = string.Equals(cfg.Arch, "x86", StringComparison.OrdinalIgnoreCase)
                ? "x86"
                : "x64";
            return BuildFileListFor(cfg, version, arch);
        }

        private static List<C2RFile> BuildFileListFor(
            InstallConfig cfg, string version, string arch)
        {
            string bit = string.Equals(arch, "x86", StringComparison.OrdinalIgnoreCase) ? "32" : "64";

            List<C2RFile> files = new List<C2RFile>();

            string baseUrl = C2RConstants.CdnBase + "/" + cfg.ChannelFfn + "/Office/Data";
            files.Add(new C2RFile
            {
                Url = baseUrl + "/v" + bit + "_" + version + ".cab",
                RelativePath = Path.Combine("Office", "Data", "v" + bit + "_" + version + ".cab")
            });
            files.Add(new C2RFile
            {
                Url = baseUrl + "/v" + bit + "_" + version + ".cab",
                RelativePath = Path.Combine("Office", "Data", "v" + bit + ".cab")
            });

            string versionUrl = baseUrl + "/" + version;
            string versionDir = Path.Combine("Office", "Data", version);

            files.Add(new C2RFile
            {
                Url = versionUrl + "/i" + bit + "0.cab",
                RelativePath = Path.Combine(versionDir, "i" + bit + "0.cab")
            });
            files.Add(new C2RFile
            {
                Url = versionUrl + "/s" + bit + "0.cab",
                RelativePath = Path.Combine(versionDir, "s" + bit + "0.cab")
            });
            files.Add(new C2RFile
            {
                Url = versionUrl + "/stream." + arch + ".x-none.dat",
                RelativePath = Path.Combine(versionDir, "stream." + arch + ".x-none.dat")
            });

            foreach (string language in cfg.Languages)
            {
                int lcid;
                if (!C2RConstants.TryGetLcid(language, out lcid))
                {
                    continue;
                }
                string langToken = language.ToLowerInvariant();
                files.Add(new C2RFile
                {
                    Url = versionUrl + "/i" + bit + lcid + ".cab",
                    RelativePath = Path.Combine(versionDir, "i" + bit + lcid + ".cab")
                });
                files.Add(new C2RFile
                {
                    Url = versionUrl + "/s" + bit + lcid + ".cab",
                    RelativePath = Path.Combine(versionDir, "s" + bit + lcid + ".cab")
                });
                files.Add(new C2RFile
                {
                    Url = versionUrl + "/stream." + arch + "." + langToken + ".dat",
                    RelativePath = Path.Combine(versionDir, "stream." + arch + "." + langToken + ".dat")
                });
            }

            string bootstrapBit = C2RConstants.BootstrapBitness();
            if (!string.Equals(bootstrapBit, bit, StringComparison.Ordinal))
            {
                AddUnique(files,
                    versionUrl + "/i" + bootstrapBit + "0.cab",
                    Path.Combine(versionDir, "i" + bootstrapBit + "0.cab"));

                foreach (string language in cfg.Languages)
                {
                    int lcid;
                    if (C2RConstants.TryGetLcid(language, out lcid))
                    {
                        AddUnique(files,
                            versionUrl + "/i" + bootstrapBit + lcid + ".cab",
                            Path.Combine(versionDir, "i" + bootstrapBit + lcid + ".cab"));
                    }
                }
            }

            return files;
        }

        /// <summary>Only the ClickToRun bootstrap cabs (a few dozen MB).</summary>
        public static List<C2RFile> BuildBootstrapFileList(InstallConfig cfg, string version)
        {
            string bit = C2RConstants.BootstrapBitness();
            string versionUrl = C2RConstants.CdnBase + "/" + cfg.ChannelFfn + "/Office/Data/" + version;

            List<C2RFile> files = new List<C2RFile>();
            files.Add(new C2RFile
            {
                Url = versionUrl + "/i" + bit + "0.cab",
                RelativePath = "i" + bit + "0.cab"
            });
            foreach (string language in cfg.Languages)
            {
                int lcid;
                if (C2RConstants.TryGetLcid(language, out lcid))
                {
                    files.Add(new C2RFile
                    {
                        Url = versionUrl + "/i" + bit + lcid + ".cab",
                        RelativePath = "i" + bit + lcid + ".cab"
                    });
                }
            }
            return files;
        }

        public static C2RSource Ensure(
            InstallConfig cfg, string version, Logger log, Action<DownloadProgress> onProgress,
            CancellationToken token = default(CancellationToken))
        {
            string root = cfg.ResolveDownloadRoot();
            Directory.CreateDirectory(root);

            List<C2RFile> files = BuildFileList(cfg, version);
            log.Info("下载目标目录: " + root);
            log.Info("需要下载 " + files.Count + " 个文件");

            DownloadAll(files, root, log, onProgress, cfg.Threads, cfg.MinSpeedKBps, cfg.StallSeconds, token);

            C2RSource source = new C2RSource();
            source.RootPath = root;
            source.DataPath = Path.Combine(root, "Office", "Data");
            source.Version = version;
            source.Arch = C2RConstants.ArchToken(cfg.InstallArch);
            source.Languages = new List<string>(cfg.Languages);
            source.IsCache = true;
            return source;
        }

        /// <summary>Downloads only the bootstrap cabs into %TEMP% and returns that folder.</summary>
        public static string EnsureBootstrap(
            InstallConfig cfg, string version, Logger log, Action<DownloadProgress> onProgress,
            CancellationToken token = default(CancellationToken))
        {
            string root = Path.Combine(Paths.TempDirectory, "bootstrap-" + version);
            Directory.CreateDirectory(root);

            List<C2RFile> files = BuildBootstrapFileList(cfg, version);
            log.Info("在线安装：仅下载 C2R 引导文件到 " + root);

            // Bootstrap cabs are small and few; multithreading adds no value.
            DownloadAll(files, root, log, onProgress, 1, cfg.MinSpeedKBps, cfg.StallSeconds, token);
            return root;
        }

        private static void DownloadAll(
            List<C2RFile> files, string root, Logger log, Action<DownloadProgress> onProgress,
            int threads, int minSpeedKBps, int stallSeconds, CancellationToken token)
        {
            C2RVersion.TryEnableTls12();
            log.Info("HTTP 连接上限: " + System.Net.ServicePointManager.DefaultConnectionLimit);

            long total;
            bool known;
            using (HttpClient headClient = new HttpClient())
            {
                headClient.Timeout = TimeSpan.FromSeconds(60);
                headClient.DefaultRequestHeaders.UserAgent.ParseAdd(C2RConstants.UserAgent);
                total = Preflight(headClient, files, root, log, out known, token);
            }

            ProgressState state = new ProgressState(total, known, onProgress);
            state.Emit(true);

            // Eight concurrent writers thrash mechanical disks and fill the
            // write cache, which makes the whole download slower over time.
            // Network reads stay parallel; disk writes are serialized.
            using (System.Threading.SemaphoreSlim writeGate =
                new System.Threading.SemaphoreSlim(1, 1))
            using (System.Threading.Timer progressTimer = new System.Threading.Timer(
                delegate { log.Info("下载进度: " + state.Describe()); },
                null, 5000, 5000))
            {
                foreach (C2RFile file in files)
                {
                    token.ThrowIfCancellationRequested();
                    string target = Path.Combine(root, file.RelativePath);
                    state.CurrentFile = file.RelativePath;
                    state.Status = null;
                    DownloadOne(file, target, log, state, threads, writeGate, token, minSpeedKBps, stallSeconds);
                }
            }

            state.Emit(true);
            log.Info("下载任务全部结束");
        }

        private static long Preflight(
            HttpClient client, List<C2RFile> files, string cacheRoot, Logger log,
            out bool known, CancellationToken token)
        {
            long total = 0;
            known = true;

            foreach (C2RFile file in files)
            {
                token.ThrowIfCancellationRequested();
                bool fileKnown;
                long size = GetRemoteSize(client, file, log, out fileKnown, token);
                if (fileKnown && size > 0)
                {
                    file.ExpectedSize = size;
                    // Count every entry: v64_<ver>.cab and v64.cab are two
                    // files on disk even though they share a URL.
                    total += size;
                }
                else
                {
                    known = false;
                    log.Warn("无法获取文件大小: " + file.RelativePath);
                }
            }

            log.Info(known
                ? "下载总量约 " + FormatSize(total)
                : "部分文件无法预取大小，进度将只显示已下载量");

            try
            {
                string root = Path.GetPathRoot(Path.GetFullPath(cacheRoot));
                DriveInfo drive = new DriveInfo(root);
                long free = drive.AvailableFreeSpace;
                log.Info("下载盘剩余空间: " + FormatSize(free));
                if (known && free < total + 512L * 1024 * 1024)
                {
                    throw new InstallerException(
                        "磁盘空间不足：需要约 " + FormatSize(total) + "，可用 " + FormatSize(free));
                }
            }
            catch (InstallerException)
            {
                throw;
            }
            catch
            {
                // Space check is best-effort.
            }

            return total;
        }
    }
}
