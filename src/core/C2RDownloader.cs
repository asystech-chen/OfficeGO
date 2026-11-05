using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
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
        public bool TotalKnown;
    }

    /// <summary>
    /// Downloads C2R sources. Supports full-source downloads (offline packages)
    /// and a small bootstrap-only download used for streaming installs.
    /// </summary>
    public static class C2RDownloader
    {
        private const int MaxAttempts = 3;
        private const long SegmentedThresholdBytes = 64L * 1024 * 1024;
        private const long MinSegmentBytes = 16L * 1024 * 1024;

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
            InstallConfig cfg, string version, Logger log, Action<DownloadProgress> onProgress)
        {
            string root = cfg.ResolveDownloadRoot();
            Directory.CreateDirectory(root);

            List<C2RFile> files = BuildFileList(cfg, version);
            log.Info("下载目标目录: " + root);
            log.Info("需要下载 " + files.Count + " 个文件");

            DownloadAll(files, root, log, onProgress, cfg.Threads);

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
            InstallConfig cfg, string version, Logger log, Action<DownloadProgress> onProgress)
        {
            string root = Path.Combine(Paths.TempDirectory, "bootstrap-" + version);
            Directory.CreateDirectory(root);

            List<C2RFile> files = BuildBootstrapFileList(cfg, version);
            log.Info("在线安装：仅下载 C2R 引导文件到 " + root);

            DownloadAll(files, root, log, onProgress, cfg.Threads);
            return root;
        }

        private static void DownloadAll(
            List<C2RFile> files, string root, Logger log, Action<DownloadProgress> onProgress, int threads)
        {
            C2RVersion.TryEnableTls12();
            log.Info("HTTP 连接上限: " + System.Net.ServicePointManager.DefaultConnectionLimit);

            long total;
            bool known;
            using (HttpClient headClient = new HttpClient())
            {
                headClient.Timeout = TimeSpan.FromSeconds(60);
                headClient.DefaultRequestHeaders.UserAgent.ParseAdd("OfficeInstaller/0.2");
                total = Preflight(headClient, files, root, log, out known);
            }

            ProgressState state = new ProgressState(total, known, onProgress);
            state.Emit(true);

            using (HttpClient downloadClient = new HttpClient())
            {
                // Large downloads need a long overall timeout; HEAD used its own client.
                downloadClient.Timeout = TimeSpan.FromHours(6);
                downloadClient.DefaultRequestHeaders.UserAgent.ParseAdd("OfficeInstaller/0.2");

                foreach (C2RFile file in files)
                {
                    string target = Path.Combine(root, file.RelativePath);
                    state.CurrentFile = file.RelativePath;
                    DownloadOne(downloadClient, file, target, log, state, threads);
                }
            }

            state.Emit(true);
        }

        private static long Preflight(
            HttpClient client, List<C2RFile> files, string cacheRoot, Logger log, out bool known)
        {
            long total = 0;
            known = true;

            foreach (C2RFile file in files)
            {
                bool fileKnown;
                long size = GetRemoteSize(client, file, log, out fileKnown);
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

        /// <summary>
        /// HEAD first; if a proxy blocks HEAD, fall back to a one-byte ranged
        /// GET and read Content-Range. Without this the downloader would drop
        /// to single-threaded mode and lose the progress percentage.
        /// </summary>
        private static long GetRemoteSize(HttpClient client, C2RFile file, Logger log, out bool known)
        {
            known = false;

            try
            {
                using (HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Head, file.Url))
                using (HttpResponseMessage response = client.SendAsync(request).GetAwaiter().GetResult())
                {
                    if (response.IsSuccessStatusCode && response.Content.Headers.ContentLength.HasValue)
                    {
                        known = true;
                        return response.Content.Headers.ContentLength.Value;
                    }
                    log.Debug("HEAD 未返回大小 (" + (int)response.StatusCode + "): " + file.RelativePath);
                }
            }
            catch (Exception ex)
            {
                log.Debug("HEAD 失败: " + file.RelativePath + " | " + ex.Message);
            }

            try
            {
                using (HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, file.Url))
                {
                    request.Headers.Range = new RangeHeaderValue(0, 0);
                    using (HttpResponseMessage response = client.SendAsync(
                        request, HttpCompletionOption.ResponseHeadersRead).GetAwaiter().GetResult())
                    {
                        if (response.StatusCode == HttpStatusCode.PartialContent &&
                            response.Content.Headers.ContentRange != null &&
                            response.Content.Headers.ContentRange.Length.HasValue)
                        {
                            known = true;
                            return response.Content.Headers.ContentRange.Length.Value;
                        }

                        if (response.IsSuccessStatusCode && response.Content.Headers.ContentLength.HasValue)
                        {
                            // Server ignored Range and returned the whole body;
                            // dispose without reading it.
                            known = true;
                            return response.Content.Headers.ContentLength.Value;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                log.Debug("Range 探测失败: " + file.RelativePath + " | " + ex.Message);
            }

            return 0;
        }

        private static void DownloadOne(
            HttpClient client, C2RFile file, string target, Logger log, ProgressState state, int threads)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(target));
            DateTime fileStarted = DateTime.UtcNow;

            bool segmented = threads > 1 && file.ExpectedSize >= SegmentedThresholdBytes;
            state.Mode = segmented ? (threads + " 线程") : "单线程";
            log.Info("开始下载 " + file.RelativePath + " (" +
                     (file.ExpectedSize > 0 ? FormatSize(file.ExpectedSize) : "大小未知") +
                     ", " + (segmented ? threads + " 线程" : "单线程") + ")");

            if (segmented)
            {
                if (TryDownloadSegmented(client, file, target, log, state, threads))
                {
                    double seconds = (DateTime.UtcNow - fileStarted).TotalSeconds;
                    log.Info("完成 " + file.RelativePath + " (" + FormatSize(file.ExpectedSize) +
                             ", " + FormatSize((long)(file.ExpectedSize / Math.Max(0.001, seconds))) + "/s)");
                    state.CompleteFile();
                    return;
                }
                log.Warn("分段下载失败，回退单线程: " + file.RelativePath);
            }

            for (int attempt = 1; attempt <= MaxAttempts; attempt++)
            {
                try
                {
                    long existing = 0;
                    if (File.Exists(target))
                    {
                        existing = new FileInfo(target).Length;
                    }

                    // Reset per-file accounting on every attempt, so a failed
                    // attempt does not double-count into the overall progress.
                    state.BeginFile(existing);

                    if (file.ExpectedSize > 0 && existing == file.ExpectedSize)
                    {
                        log.Debug("已存在，跳过: " + file.RelativePath);
                        state.CompleteFile();
                        return;
                    }

                    if (file.ExpectedSize > 0 && existing > file.ExpectedSize)
                    {
                        File.Delete(target);
                        existing = 0;
                    }

                    log.Info("下载 [" + attempt + "/" + MaxAttempts + "] " + file.RelativePath +
                             (existing > 0 ? "（续传 " + FormatSize(existing) + "）" : ""));

                    using (HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, file.Url))
                    {
                        if (existing > 0)
                        {
                            request.Headers.Range = new RangeHeaderValue(existing, null);
                        }

                        using (HttpResponseMessage response = client.SendAsync(
                            request, HttpCompletionOption.ResponseHeadersRead).GetAwaiter().GetResult())
                        {
                            if (response.StatusCode == HttpStatusCode.RequestedRangeNotSatisfiable && existing > 0)
                            {
                                log.Warn("服务器不接受续传，重新下载: " + file.RelativePath);
                                File.Delete(target);
                                throw new IOException("range not satisfiable");
                            }

                            if (!response.IsSuccessStatusCode)
                            {
                                throw new IOException("HTTP " + (int)response.StatusCode + " " + response.ReasonPhrase);
                            }

                            bool append = response.StatusCode == HttpStatusCode.PartialContent && existing > 0;
                            long totalLength = response.Content.Headers.ContentLength.HasValue
                                ? response.Content.Headers.ContentLength.Value + (append ? existing : 0)
                                : 0;

                            using (Stream input = response.Content.ReadAsStreamAsync().GetAwaiter().GetResult())
                            using (FileStream output = new FileStream(
                                target, append ? FileMode.Append : FileMode.Create,
                                FileAccess.Write, FileShare.None, 1024 * 1024, false))
                            {
                                byte[] buffer = new byte[1024 * 1024];
                                long written = append ? existing : 0;
                                DateTime lastLog = DateTime.UtcNow;

                                while (true)
                                {
                                    int read = input.Read(buffer, 0, buffer.Length);
                                    if (read <= 0)
                                    {
                                        break;
                                    }
                                    output.Write(buffer, 0, read);
                                    written += read;
                                    state.Add(read);

                                    if ((DateTime.UtcNow - lastLog).TotalSeconds >= 5)
                                    {
                                        lastLog = DateTime.UtcNow;
                                        if (totalLength > 0)
                                        {
                                            log.Debug("  " + file.RelativePath + " " +
                                                      FormatSize(written) + " / " + FormatSize(totalLength) +
                                                      " (" + (written * 100 / totalLength) + "%)");
                                        }
                                    }
                                }

                                if (totalLength > 0 && written != totalLength)
                                {
                                    throw new IOException(
                                        "传输不完整: " + written + " / " + totalLength + " 字节");
                                }
                            }
                        }
                    }

                    long finalLength = new FileInfo(target).Length;
                    if (file.ExpectedSize > 0 && finalLength != file.ExpectedSize)
                    {
                        throw new IOException("大小不符: " + finalLength + " != " + file.ExpectedSize);
                    }

                    double elapsed = (DateTime.UtcNow - fileStarted).TotalSeconds;
                    log.Info("完成 " + file.RelativePath + " (" + FormatSize(finalLength) +
                             ", " + FormatSize((long)(finalLength / Math.Max(0.001, elapsed))) + "/s)");
                    state.CompleteFile();
                    return;
                }
                catch (Exception ex)
                {
                    log.Warn("下载失败 (" + attempt + "/" + MaxAttempts + ") " + file.RelativePath + ": " + ex.Message);
                    if (attempt == MaxAttempts)
                    {
                        throw new InstallerException("下载失败: " + file.RelativePath + " | " + ex.Message);
                    }
                    System.Threading.Thread.Sleep(attempt * 2000);
                }
            }
        }

        private const long SegmentChunkBytes = 32L * 1024 * 1024;

        private static bool TryDownloadSegmented(
            HttpClient client, C2RFile file, string target, Logger log, ProgressState state, int threads)
        {
            long size = file.ExpectedSize;
            int chunkCount = (int)((size + SegmentChunkBytes - 1) / SegmentChunkBytes);
            int workers = Math.Min(threads, chunkCount);

            if (workers < 2)
            {
                return false;
            }

            string[] parts = new string[chunkCount];
            state.BeginSegmentedFile(chunkCount);

            try
            {
                int next = -1;
                Task[] tasks = new Task[workers];

                for (int w = 0; w < workers; w++)
                {
                    tasks[w] = Task.Run(delegate
                    {
                        while (true)
                        {
                            int index = System.Threading.Interlocked.Increment(ref next);
                            if (index >= chunkCount)
                            {
                                return;
                            }

                            long start = index * SegmentChunkBytes;
                            long end = Math.Min(size - 1, start + SegmentChunkBytes - 1);
                            parts[index] = target + ".part" + index.ToString("D6");
                            DownloadSegment(client, file, start, end, parts[index], index, log, state);
                        }
                    });
                }

                Task.WaitAll(tasks);

                long totalParts = 0;
                foreach (string part in parts)
                {
                    totalParts += new FileInfo(part).Length;
                }
                if (totalParts != size)
                {
                    throw new InstallerException("分段大小不符: " + totalParts + " != " + size);
                }

                state.CurrentFile = "合并分片: " + Path.GetFileName(target);
                state.Emit(true);
                log.Info("合并分片: " + file.RelativePath);

                MergeParts(parts, target, size);
                return true;
            }
            catch (Exception ex)
            {
                log.Warn("分段下载失败 (" + file.RelativePath + "): " + ex.Message);
                foreach (string part in parts)
                {
                    if (string.IsNullOrEmpty(part))
                    {
                        continue;
                    }
                    try { File.Delete(part); } catch { }
                }
                state.BeginFile(0);
                return false;
            }
        }

        private static void DownloadSegment(
            HttpClient client, C2RFile file, long start, long end, string partPath,
            int index, Logger log, ProgressState state)
        {
            long segmentLength = end - start + 1;
            DateTime started = DateTime.UtcNow;

            for (int attempt = 1; attempt <= MaxAttempts; attempt++)
            {
                try
                {
                    long existing = File.Exists(partPath) ? new FileInfo(partPath).Length : 0;
                    if (existing >= segmentLength)
                    {
                        state.SetSegment(index, segmentLength);
                        return;
                    }

                    long from = start + existing;
                    using (HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Get, file.Url))
                    {
                        request.Headers.Range = new RangeHeaderValue(from, end);

                        using (HttpResponseMessage response = client.SendAsync(
                            request, HttpCompletionOption.ResponseHeadersRead).GetAwaiter().GetResult())
                        {
                            if (response.StatusCode != HttpStatusCode.PartialContent)
                            {
                                throw new IOException("分段请求未返回 206: " + (int)response.StatusCode);
                            }

                            using (Stream input = response.Content.ReadAsStreamAsync().GetAwaiter().GetResult())
                            using (FileStream output = new FileStream(
                                partPath, FileMode.Append, FileAccess.Write, FileShare.None, 1024 * 1024, false))
                            {
                                byte[] buffer = new byte[1024 * 1024];
                                long written = existing;
                                state.SetSegment(index, written);

                                while (true)
                                {
                                    int read = input.Read(buffer, 0, buffer.Length);
                                    if (read <= 0)
                                    {
                                        break;
                                    }
                                    output.Write(buffer, 0, read);
                                    written += read;
                                    state.SetSegment(index, written);
                                }

                                if (written != segmentLength)
                                {
                                    throw new IOException(
                                        "分段传输不完整: " + written + " / " + segmentLength);
                                }
                            }
                        }
                    }
                    state.SetSegment(index, segmentLength);
                    double seconds = (DateTime.UtcNow - started).TotalSeconds;
                    log.Debug("  分段 #" + index + " " + FormatSize(segmentLength) + " " +
                             FormatSize((long)(segmentLength / Math.Max(0.001, seconds))) + "/s");
                    return;
                }
                catch (Exception ex)
                {
                    log.Debug("分段重试 " + attempt + ": " + file.RelativePath + "#" + index +
                              " | " + ex.Message);
                    if (attempt == MaxAttempts)
                    {
                        throw;
                    }
                    System.Threading.Thread.Sleep(attempt * 1000);
                }
            }
        }

        private static void MergeParts(string[] parts, string target, long expectedSize)
        {
            using (FileStream output = new FileStream(
                target, FileMode.Create, FileAccess.Write, FileShare.None, 1024 * 1024, false))
            {
                byte[] buffer = new byte[1024 * 1024];
                foreach (string part in parts)
                {
                    using (FileStream input = new FileStream(
                        part, FileMode.Open, FileAccess.Read, FileShare.Read, 1024 * 1024, false))
                    {
                        int read;
                        while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                        {
                            output.Write(buffer, 0, read);
                        }
                    }
                    // Free each part as we go so peak disk usage stays close to
                    // the final file size instead of 2x.
                    try { File.Delete(part); } catch { }
                }
            }

            if (new FileInfo(target).Length != expectedSize)
            {
                throw new InstallerException("合并后文件大小不符: " + target);
            }
        }

        private static void AddUnique(List<C2RFile> files, string url, string relativePath)
        {
            foreach (C2RFile file in files)
            {
                if (string.Equals(file.RelativePath, relativePath, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
            }
            files.Add(new C2RFile { Url = url, RelativePath = relativePath });
        }

        public static string FormatSize(long bytes)
        {
            double value = bytes;
            string[] units = { "B", "KB", "MB", "GB", "TB" };
            int unit = 0;
            while (value >= 1024 && unit < units.Length - 1)
            {
                value /= 1024;
                unit++;
            }
            return value.ToString("0.0", CultureInfo.InvariantCulture) + " " + units[unit];
        }
    }

    internal sealed class ProgressState
    {
        private readonly object _gate = new object();
        private readonly Action<DownloadProgress> _callback;
        private readonly long _total;
        private readonly bool _totalKnown;
        private long _doneFiles;
        private long _current;
        private long[] _segments;
        private long _lastDone;
        private DateTime _lastSpeedAt = DateTime.UtcNow;
        private double _speed;
        private DateTime _lastEmit = DateTime.MinValue;

        public string CurrentFile;
        public string Mode;

        public ProgressState(long total, bool totalKnown, Action<DownloadProgress> callback)
        {
            _total = total;
            _totalKnown = totalKnown;
            _callback = callback;
        }

        private long DoneLocked
        {
            get { return _doneFiles + _current; }
        }

        /// <summary>
        /// Starts (or restarts) the current file at the number of bytes already
        /// on disk. Called on every retry so a failed attempt is not counted twice.
        /// </summary>
        public void BeginFile(long existing)
        {
            lock (_gate)
            {
                _segments = null;
                _current = Math.Max(0, existing);
                _lastDone = DoneLocked;
                _lastSpeedAt = DateTime.UtcNow;
                _speed = 0;
                EmitLocked(true);
            }
        }

        public void BeginSegmentedFile(int segmentCount)
        {
            lock (_gate)
            {
                _segments = new long[Math.Max(1, segmentCount)];
                _current = 0;
                _lastDone = DoneLocked;
                _lastSpeedAt = DateTime.UtcNow;
                _speed = 0;
                EmitLocked(true);
            }
        }

        public void SetSegment(int index, long bytes)
        {
            lock (_gate)
            {
                if (_segments == null || index < 0 || index >= _segments.Length)
                {
                    return;
                }
                long previous = _segments[index];
                _segments[index] = Math.Max(0, bytes);
                _current += _segments[index] - previous;
                UpdateSpeedLocked();
                EmitLocked(false);
            }
        }

        public void Add(long bytes)
        {
            lock (_gate)
            {
                if (_segments == null)
                {
                    _current += bytes;
                }
                UpdateSpeedLocked();
                EmitLocked(false);
            }
        }

        public void CompleteFile()
        {
            lock (_gate)
            {
                _doneFiles += _current;
                _current = 0;
                _segments = null;
                EmitLocked(true);
            }
        }

        public void Emit(bool force)
        {
            lock (_gate)
            {
                EmitLocked(force);
            }
        }

        private void UpdateSpeedLocked()
        {
            DateTime now = DateTime.UtcNow;
            double seconds = (now - _lastSpeedAt).TotalSeconds;
            if (seconds >= 1.0)
            {
                double instant = (DoneLocked - _lastDone) / seconds;
                if (instant < 0)
                {
                    instant = 0;
                }

                // Exponential smoothing keeps the number readable when several
                // segment streams burst at different times.
                _speed = _speed <= 0 ? instant : _speed * 0.7 + instant * 0.3;

                _lastDone = DoneLocked;
                _lastSpeedAt = now;
            }
        }

        private void EmitLocked(bool force)
        {
            if (_callback == null)
            {
                return;
            }

            DateTime now = DateTime.UtcNow;
            if (!force && (now - _lastEmit).TotalMilliseconds < 250)
            {
                return;
            }
            _lastEmit = now;

            DownloadProgress progress = new DownloadProgress();
            progress.TotalBytes = _total;
            progress.TotalKnown = _totalKnown;
            progress.BytesDownloaded = DoneLocked;
            progress.BytesPerSecond = _speed;
            progress.CurrentFile = CurrentFile;
            progress.Mode = Mode;
            _callback(progress);
        }
    }
}
