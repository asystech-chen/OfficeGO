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
    public static partial class C2RDownloader
    {
        // When less than this remains in the file, never abort the round for
        // low aggregate speed: the few last chunks can legitimately be slow.
        private const long TailGuardBytes = 32L * 1024 * 1024;

        private static bool TryDownloadSegmented(
            C2RFile file, string target, Logger log, ProgressState state, int threads,
            System.Threading.SemaphoreSlim writeGate, CancellationToken token,
            int minSpeedKBps, int stallSeconds)
        {
            long size = file.ExpectedSize;
            // Two waves of chunks keep request count low (CDN/proxy starts
            // stalling after roughly 20 separate range requests on the same
            // object) while letting idle workers absorb a slow connection's
            // remaining work instead of one huge straggler.
            int desiredChunks = Math.Min(16, Math.Max(1, threads * 2));
            long chunkSize = (size + desiredChunks - 1) / desiredChunks;
            const long MinChunkBytes = 64L * 1024 * 1024;
            if (chunkSize < MinChunkBytes)
            {
                chunkSize = MinChunkBytes;
            }
            int chunkCount = (int)((size + chunkSize - 1) / chunkSize);
            int workers = Math.Min(threads, chunkCount);

            if (workers < 2)
            {
                return false;
            }

            // Resume after an interrupted merge. Parts are merged in order and
            // deleted as soon as they are in the target, so the target length
            // is always a whole number of chunks.
            long merged = 0;
            if (File.Exists(target))
            {
                long existingTarget = new FileInfo(target).Length;
                if (existingTarget == size)
                {
                    log.Info("已存在完整文件，跳过: " + file.RelativePath);
                    state.BeginFile(size);
                    return true;
                }
                if (existingTarget > 0 && existingTarget < size && existingTarget % chunkSize == 0)
                {
                    merged = existingTarget;
                    log.Info("续传合并: " + file.RelativePath + " 已有前缀 " + FormatSize(merged));
                }
                else
                {
                    // Not aligned to a chunk boundary; cannot resume safely.
                    try { File.Delete(target); } catch { }
                }
            }

            int firstChunk = (int)(merged / chunkSize);
            if (firstChunk >= chunkCount)
            {
                firstChunk = chunkCount - 1;
            }

            string[] parts = new string[chunkCount];
            CleanStaleParts(target, chunkSize);
            for (int i = 0; i < firstChunk; i++)
            {
                parts[i] = PartPath(target, chunkSize, i);
                try { if (File.Exists(parts[i])) { File.Delete(parts[i]); } } catch { }
            }

            state.BeginSegmentedFile(chunkCount, merged);

            try
            {
                // Adaptive rounds: when the aggregate throughput collapses,
                // abandon the current connections and retry the unfinished
                // chunks with fewer workers (fresh connections). Parts already
                // on disk are resumed, so progress is kept.
                for (int round = 0; round < 5; round++)
                {
                    int roundWorkers = workers;
                    // Measure this round against its own peak, not a previous
                    // round's (possibly achieved with more connections).
                    state.ResetSpeedStats();
                    state.Mode = roundWorkers + " 线程";
                    int next = firstChunk - 1;
                    CancellationTokenSource roundCts =
                        CancellationTokenSource.CreateLinkedTokenSource(token);
                    Task[] tasks = new Task[roundWorkers];

                    for (int w = 0; w < roundWorkers; w++)
                    {
                        // LongRunning gives each blocking segment worker its own
                        // thread instead of relying on thread-pool injection.
                        tasks[w] = Task.Factory.StartNew(delegate
                        {
                            while (true)
                            {
                                int index = System.Threading.Interlocked.Increment(ref next);
                                if (index >= chunkCount)
                                {
                                    return;
                                }

                                long start = index * chunkSize;
                                long end = Math.Min(size - 1, start + chunkSize - 1);
                                parts[index] = PartPath(target, chunkSize, index);
                                DownloadSegment(file, start, end, parts[index], index, log, state, writeGate,
                                    roundCts.Token, minSpeedKBps, stallSeconds, roundWorkers, round > 0);
                            }
                        }, TaskCreationOptions.LongRunning);
                    }

                    bool slowAbort = false;
                    long lastBytes = state.BytesDownloaded();
                    DateTime lastAt = DateTime.UtcNow;
                    int lowWindows = 0;
                    double lastRate = 0;
                    try
                    {
                        while (!Task.WaitAll(tasks, 500))
                        {
                            token.ThrowIfCancellationRequested();
                            DateTime now = DateTime.UtcNow;
                            double elapsed = (now - lastAt).TotalSeconds;
                            if (elapsed < 5.0)
                            {
                                continue;
                            }
                            long doneNow = state.BytesDownloaded();
                            double rate = (doneNow - lastBytes) / elapsed;
                            lastRate = rate;
                            lastBytes = doneNow;
                            lastAt = now;

                            double peak = state.PeakSpeedBytesPerSecond();
                            double floor = Math.Max(256.0 * 1024.0, peak * 0.05);
                            long fileRemaining = size - state.CurrentFileBytes();
                            if (roundWorkers > 1 && peak >= 1024.0 * 1024.0 && rate < floor &&
                                fileRemaining > TailGuardBytes)
                            {
                                lowWindows++;
                                if (lowWindows >= 2)
                                {
                                    slowAbort = true;
                                    roundCts.Cancel();
                                    break;
                                }
                            }
                            else
                            {
                                lowWindows = 0;
                            }
                        }
                    }
                    catch (AggregateException)
                    {
                        // A real segment failure: preserve the original path
                        // (clean parts and fall back to single-thread).
                        roundCts.Dispose();
                        throw;
                    }

                    if (slowAbort)
                    {
                        try { Task.WaitAll(tasks); } catch { }
                        roundCts.Dispose();
                        if (token.IsCancellationRequested)
                        {
                            throw new OperationCanceledException(token);
                        }
                        log.Warn("分段总速度持续偏低（" + FormatSize((long)lastRate) + "/s），" +
                                 "放弃当前连接，剩余部分改用单线程下载");
                        workers = 1;
                        continue;
                    }

                    roundCts.Dispose();
                    Task.WaitAll(tasks);
                    break;
                }

                long expectedRemaining = size - merged;
                long totalParts = 0;
                for (int i = firstChunk; i < chunkCount; i++)
                {
                    if (string.IsNullOrEmpty(parts[i]) || !File.Exists(parts[i]))
                    {
                        throw new InstallerException("缺少分片: " + i);
                    }
                    totalParts += new FileInfo(parts[i]).Length;
                }
                if (totalParts != expectedRemaining)
                {
                    throw new InstallerException(
                        "分段大小不符: " + totalParts + " != " + expectedRemaining);
                }
            }
            catch (OperationCanceledException)
            {
                DeleteParts(parts);
                try { File.Delete(target); } catch { }
                throw;
            }
            catch (Exception ex)
            {
                if (token.IsCancellationRequested)
                {
                    DeleteParts(parts);
                    try { File.Delete(target); } catch { }
                    throw new OperationCanceledException();
                }
                log.Warn("分段下载失败 (" + file.RelativePath + "): " + ex.Message);
                DeleteParts(parts);
                state.BeginFile(0);
                return false;
            }

            // Merge phase. A failure here keeps the downloaded parts and the
            // already merged prefix so a retry can resume; only a plain
            // segment-download failure falls back to the single-thread path.
            state.CurrentFile = Path.GetFileName(target);
            state.Mode = "合并分片";
            state.Emit(true);
            log.Info("合并分片: " + file.RelativePath + "（" + FormatSize(merged) +
                     " 已合并，剩余 " + (chunkCount - firstChunk) + " 片）");

            try
            {
                EnsureSpaceForMerge(target, chunkSize, log);
                state.BeginMerge(merged, size);
                MergeParts(parts, target, firstChunk, chunkCount, size, merged, state, log, token);
                state.EndMerge();
                return true;
            }
            catch (OperationCanceledException)
            {
                DeleteParts(parts);
                try { File.Delete(target); } catch { }
                throw;
            }
            catch (Exception ex)
            {
                if (token.IsCancellationRequested)
                {
                    DeleteParts(parts);
                    try { File.Delete(target); } catch { }
                    throw new OperationCanceledException();
                }
                log.Error("合并分片失败: " + file.RelativePath + " | " + ex.Message);
                throw new InstallerException(
                    "合并分片失败：" + file.RelativePath + " — " + ex.Message +
                    "（已下载的分片已保留，可清理磁盘后重试）", ex);
            }
        }

        private static void DownloadSegment(
            C2RFile file, long start, long end, string partPath,
            int index, Logger log, ProgressState state, System.Threading.SemaphoreSlim writeGate,
            CancellationToken token, int minSpeedKBps, int stallSeconds, int workerCount,
            bool freshConnection)
        {
            long segmentLength = end - start + 1;
            DateTime started = DateTime.UtcNow;
            long readTicks = 0;
            long writeTicks = 0;

            int stallReconnects = 0;
            bool useRelativeRule = true;
            bool watchdogEnabled = true;
            for (int attempt = 1; attempt <= MaxAttempts; )
            {
                try
                {
                    long existing = File.Exists(partPath) ? new FileInfo(partPath).Length : 0;
                    if (existing > segmentLength)
                    {
                        // A stale/oversized part from an earlier run: start over.
                        try { File.Delete(partPath); } catch { }
                        existing = 0;
                    }
                    if (existing == segmentLength)
                    {
                        state.SetSegment(index, segmentLength);
                        return;
                    }

                    long from = start + existing;
                    log.Info("分段 #" + index + " 开始: " + FormatSize(segmentLength) +
                             (existing > 0 ? "（续传 " + FormatSize(existing) + "）" : ""));

                    // Use a synchronous HttpWebRequest instead of blocking on
                    // HttpClient.SendAsync from a worker thread: eight workers
                    // waiting on async continuations starve the thread pool and
                    // can make "8 threads" slower than one.
                    HttpWebRequest request = (HttpWebRequest)WebRequest.Create(file.Url);
                    request.Method = "GET";
                    request.AddRange(from, end);
                    request.UserAgent = C2RConstants.UserAgent;
                    request.Timeout = 30000;
                    request.ReadWriteTimeout = 60000;
                    request.ServicePoint.ConnectionLimit = 32;
                    request.KeepAlive = attempt == 1 && stallReconnects == 0;
                    if (attempt > 1 || stallReconnects > 0 || freshConnection)
                    {
                        // Force a brand-new connection instead of reusing a
                        // pooled one the proxy/CDN may already have throttled.
                        request.ConnectionGroupName = Guid.NewGuid().ToString("N");
                    }

                    using (token.Register(delegate { try { request.Abort(); } catch { } }))
                    using (HttpWebResponse response = (HttpWebResponse)request.GetResponse())
                    {
                        if (response.StatusCode != HttpStatusCode.PartialContent)
                        {
                            throw new IOException("分段请求未返回 206: " + (int)response.StatusCode);
                        }

                        using (Stream input = response.GetResponseStream())
                        using (FileStream output = new FileStream(
                            partPath, FileMode.Append, FileAccess.Write, FileShare.None, 1024 * 1024, false))
                        {
                            byte[] buffer = new byte[1024 * 1024];
                            long written = existing;
                            state.SetSegment(index, written);
                            SpeedWatchdog watchdog = watchdogEnabled
                                ? new SpeedWatchdog(minSpeedKBps * 1024L, stallSeconds, state, workerCount,
                                    useRelativeRule)
                                : null;

                            while (true)
                            {
                                token.ThrowIfCancellationRequested();
                                long readStart = Stopwatch.GetTimestamp();
                                int read = input.Read(buffer, 0, buffer.Length);
                                long readEnd = Stopwatch.GetTimestamp();
                                readTicks += readEnd - readStart;
                                if (read <= 0)
                                {
                                    break;
                                }
                                double readElapsed = (double)(readEnd - readStart) / Stopwatch.Frequency;
                                double rate;
                                if (watchdog != null && watchdog.Add(read, readElapsed, out rate))
                                {
                                    throw new StallException(rate, watchdog.LastThreshold);
                                }
                                if (writeGate != null)
                                {
                                    writeGate.Wait();
                                }
                                try
                                {
                                    long writeStart = Stopwatch.GetTimestamp();
                                    output.Write(buffer, 0, read);
                                    writeTicks += Stopwatch.GetTimestamp() - writeStart;
                                }
                                finally
                                {
                                    if (writeGate != null)
                                    {
                                        writeGate.Release();
                                    }
                                }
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
                    state.SetSegment(index, segmentLength);
                    state.Status = null;
                    double seconds = (DateTime.UtcNow - started).TotalSeconds;
                    double readSeconds = Math.Max(0.001, (double)readTicks / Stopwatch.Frequency);
                    double writeSeconds = Math.Max(0.001, (double)writeTicks / Stopwatch.Frequency);
                    log.Info("分段 #" + index + " 完成: " + FormatSize(segmentLength) + " " +
                             FormatSize((long)(segmentLength / Math.Max(0.001, seconds))) + "/s" +
                             "（读 " + FormatSize((long)(segmentLength / readSeconds)) +
                             "/s，写 " + FormatSize((long)(segmentLength / writeSeconds)) + "/s）");
                    return;
                }
                catch (StallException ex)
                {
                    stallReconnects++;
                    if (stallReconnects >= MaxStallReconnects * 2)
                    {
                        // Several fresh connections all crawled: stop reconnecting
                        // and let the transfer finish at the available speed.
                        watchdogEnabled = false;
                    }
                    else if (stallReconnects >= MaxStallReconnects)
                    {
                        // Reconnects did not restore speed; keep watching with the
                        // absolute floor only.
                        useRelativeRule = false;
                    }
                    state.Status = watchdogEnabled
                        ? "速度异常，正在重连（" + Math.Min(stallReconnects, MaxStallReconnects) + "/" + MaxStallReconnects + "）"
                        : "速度异常，已降速继续下载";
                    state.Emit(true);
                    log.Warn("链路低速，重连（" + stallReconnects + "）: " + file.RelativePath +
                              "#" + index + "，" + FormatSize((long)ex.BytesPerSecond) + "/s（阈值 " +
                              FormatSize(ex.Threshold) + "/s）");
                    CancelableSleep(StallBackoffMs(stallReconnects), token);
                    continue;
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    if (token.IsCancellationRequested)
                    {
                        throw new OperationCanceledException(token);
                    }
                    log.Warn("分段重试 " + attempt + ": " + file.RelativePath + "#" + index +
                              " | " + ex.Message);
                    if (attempt == MaxAttempts)
                    {
                        throw;
                    }
                    attempt++;
                    CancelableSleep(attempt * 1000, token);
                }
            }
        }

        private static void MergeParts(
            string[] parts, string target, int firstIndex, int count, long expectedSize,
            long mergedSoFar, ProgressState state, Logger log, CancellationToken token)
        {
            long boundary = mergedSoFar;
            long committed = mergedSoFar;
            FileStream output = null;
            try
            {
                output = new FileStream(
                    target,
                    firstIndex == 0 ? FileMode.Create : FileMode.Append,
                    FileAccess.Write, FileShare.None, 4 * 1024 * 1024, false);

                byte[] buffer = new byte[4 * 1024 * 1024];

                for (int index = firstIndex; index < count; index++)
                {
                    token.ThrowIfCancellationRequested();
                    string part = parts[index];
                    DateTime started = DateTime.UtcNow;
                    long partBytes = 0;
                    log.Info("合并分片 #" + index + " 开始: " + FormatSize(new FileInfo(part).Length));

                    using (FileStream input = new FileStream(
                        part, FileMode.Open, FileAccess.Read, FileShare.Read,
                        4 * 1024 * 1024, FileOptions.SequentialScan))
                    {
                        int read;
                        while ((read = input.Read(buffer, 0, buffer.Length)) > 0)
                        {
                            token.ThrowIfCancellationRequested();
                            output.Write(buffer, 0, read);
                            partBytes += read;
                            committed += read;
                            state.SetMergeProgress(committed);
                        }
                    }

                    boundary = committed;
                    // Free each part as we go so peak disk usage stays close to
                    // the final file size instead of 2x.
                    log.Info("合并分片 #" + index + " 已写入，删除分片文件");
                    try { File.Delete(part); } catch { }
                    log.Info("合并分片 #" + index + " 完成: " + FormatSize(partBytes) +
                             "（" + (DateTime.UtcNow - started).TotalSeconds.ToString("0.0") + " 秒）");
                }

                output.Flush();
                log.Info("合并收尾: 缓冲已刷新，关闭文件");
                long finalLength = output.Length;
                if (finalLength != expectedSize)
                {
                    throw new InstallerException(
                        "合并后文件大小不符: " + finalLength + " != " + expectedSize);
                }
                log.Info("合并完成: " + Path.GetFileName(target) + " " + FormatSize(finalLength));
            }
            catch
            {
                // Roll back to the last fully merged chunk so the next run can
                // resume from a clean boundary instead of starting over.
                try
                {
                    if (output != null)
                    {
                        output.Flush();
                        output.SetLength(boundary);
                    }
                }
                catch
                {
                    // Best effort; the original failure is reported separately.
                }
                throw;
            }
            finally
            {
                if (output != null)
                {
                    try
                    {
                        output.Dispose();
                        log.Info("合并收尾: 目标文件已关闭");
                    }
                    catch (Exception ex)
                    {
                        log.Warn("合并收尾: 关闭目标文件失败 | " + ex.Message);
                    }
                }
            }
        }

        private static string PartPath(string target, long chunkSize, int index)
        {
            return target + ".part" + chunkSize + "_" + index.ToString("D6");
        }

        /// <summary>Removes part files left over from a different chunk layout.</summary>
        private static void CleanStaleParts(string target, long chunkSize)
        {
            try
            {
                string dir = Path.GetDirectoryName(target);
                if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
                {
                    return;
                }
                string name = Path.GetFileName(target);
                string prefix = name + ".part";
                string keep = prefix + chunkSize + "_";
                foreach (string file in Directory.GetFiles(dir, prefix + "*"))
                {
                    string fileName = Path.GetFileName(file);
                    if (fileName.StartsWith(keep, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    try { File.Delete(file); } catch { }
                }
            }
            catch
            {
                // Best effort: stale parts only waste disk space.
            }
        }

        private static void DeleteParts(string[] parts)
        {
            foreach (string part in parts)
            {
                if (string.IsNullOrEmpty(part))
                {
                    continue;
                }
                try { File.Delete(part); } catch { }
            }
        }

        private static void EnsureSpaceForMerge(string target, long chunkSize, Logger log)
        {
            try
            {
                string root = Path.GetPathRoot(Path.GetFullPath(target));
                DriveInfo drive = new DriveInfo(root);
                long free = drive.AvailableFreeSpace;
                long need = chunkSize + 64L * 1024 * 1024;
                log.Info("合并前可用空间: " + FormatSize(free) + "，需要 " + FormatSize(need));
                if (free < need)
                {
                    throw new InstallerException(
                        "磁盘空间不足，无法合并分片：需要约 " + FormatSize(need) +
                        "，当前可用 " + FormatSize(free) + "。分片已保留，清理磁盘后可重试。");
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
        }
    }
}
