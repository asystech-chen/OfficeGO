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
        /// <summary>
        /// HEAD first; if a proxy blocks HEAD, fall back to a one-byte ranged
        /// GET and read Content-Range. Without this the downloader would drop
        /// to single-threaded mode and lose the progress percentage.
        /// </summary>
        private static long GetRemoteSize(HttpClient client, C2RFile file, Logger log, out bool known,
            CancellationToken token)
        {
            known = false;

            try
            {
                using (HttpRequestMessage request = new HttpRequestMessage(HttpMethod.Head, file.Url))
                using (HttpResponseMessage response = client.SendAsync(request, token).GetAwaiter().GetResult())
                {
                    if (response.IsSuccessStatusCode && response.Content.Headers.ContentLength.HasValue)
                    {
                        known = true;
                        return response.Content.Headers.ContentLength.Value;
                    }
                    log.Debug("HEAD 未返回大小 (" + (int)response.StatusCode + "): " + file.RelativePath);
                }
            }
            catch (OperationCanceledException)
            {
                throw;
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
                        request, HttpCompletionOption.ResponseHeadersRead, token).GetAwaiter().GetResult())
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
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                log.Debug("Range 探测失败: " + file.RelativePath + " | " + ex.Message);
            }

            return 0;
        }

        private static void DownloadOne(
            C2RFile file, string target, Logger log, ProgressState state,
            int threads, System.Threading.SemaphoreSlim writeGate, CancellationToken token,
            int minSpeedKBps, int stallSeconds)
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
                if (TryDownloadSegmented(file, target, log, state, threads, writeGate, token,
                        minSpeedKBps, stallSeconds))
                {
                    double seconds = (DateTime.UtcNow - fileStarted).TotalSeconds;
                    log.Info("完成 " + file.RelativePath + " (" + FormatSize(file.ExpectedSize) +
                             ", " + FormatSize((long)(file.ExpectedSize / Math.Max(0.001, seconds))) + "/s)");
                    state.Status = null;
                    state.CompleteFile();
                    return;
                }
                log.Warn("分段下载失败，回退单线程: " + file.RelativePath);
            }

            // A throttled CDN/proxy connection can crawl without ever timing
            // out. Watch the throughput and reconnect when it stays low; the
            // partial file is resumed with a Range request.
            int stallReconnects = 0;
            bool watchdogEnabled = true;
            for (int attempt = 1; attempt <= MaxAttempts; )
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

                    // Match curl's behaviour: one synchronous HttpWebRequest.
                    // HttpClient + async/blocking mixes poorly on .NET Framework
                    // and curl demonstrably downloads the same CDN file flat out.
                    HttpWebRequest request = (HttpWebRequest)WebRequest.Create(file.Url);
                    request.Method = "GET";
                    request.UserAgent = C2RConstants.UserAgent;
                    request.Timeout = 30000;
                    request.ReadWriteTimeout = 120000;
                    request.KeepAlive = attempt == 1 && stallReconnects == 0;
                    if (existing > 0)
                    {
                        request.AddRange(existing);
                    }

                    using (token.Register(delegate { try { request.Abort(); } catch { } }))
                    using (HttpWebResponse response = (HttpWebResponse)request.GetResponse())
                    {
                        if (response.StatusCode == HttpStatusCode.RequestedRangeNotSatisfiable && existing > 0)
                        {
                            log.Warn("服务器不接受续传，重新下载: " + file.RelativePath);
                            File.Delete(target);
                            throw new IOException("range not satisfiable");
                        }

                        if (response.StatusCode != HttpStatusCode.OK &&
                            response.StatusCode != HttpStatusCode.PartialContent)
                        {
                            throw new IOException("HTTP " + (int)response.StatusCode + " " + response.StatusDescription);
                        }

                        bool append = response.StatusCode == HttpStatusCode.PartialContent && existing > 0;
                        long totalLength = response.ContentLength > 0
                            ? response.ContentLength + (append ? existing : 0)
                            : 0;

                        using (Stream input = response.GetResponseStream())
                        using (FileStream output = new FileStream(
                            target, append ? FileMode.Append : FileMode.Create,
                            FileAccess.Write, FileShare.None, 1024 * 1024, false))
                        {
                            byte[] buffer = new byte[1024 * 1024];
                            long written = append ? existing : 0;
                            DateTime lastLog = DateTime.UtcNow;
                            SpeedWatchdog watchdog = watchdogEnabled
                                ? new SpeedWatchdog(minSpeedKBps * 1024L, stallSeconds, state, 1)
                                : null;

                            while (true)
                            {
                                token.ThrowIfCancellationRequested();
                                int read = input.Read(buffer, 0, buffer.Length);
                                if (read <= 0)
                                {
                                    break;
                                }
                                double rate;
                                if (watchdog != null && watchdog.Add(read, out rate))
                                {
                                    throw new StallException(rate, watchdog.LastThreshold);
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

                    long finalLength = new FileInfo(target).Length;
                    if (file.ExpectedSize > 0 && finalLength != file.ExpectedSize)
                    {
                        throw new IOException("大小不符: " + finalLength + " != " + file.ExpectedSize);
                    }

                    double elapsed = (DateTime.UtcNow - fileStarted).TotalSeconds;
                    log.Info("完成 " + file.RelativePath + " (" + FormatSize(finalLength) +
                             ", " + FormatSize((long)(finalLength / Math.Max(0.001, elapsed))) + "/s)");
                    state.Status = null;
                    state.CompleteFile();
                    return;
                }
                catch (StallException ex)
                {
                    stallReconnects++;
                    bool givingUp = stallReconnects >= MaxStallReconnects;
                    if (givingUp)
                    {
                        watchdogEnabled = false;
                    }
                    state.Status = givingUp
                        ? "速度异常，已降速继续下载"
                        : "速度异常，正在重连（" + stallReconnects + "/" + MaxStallReconnects + "）";
                    state.Emit(true);
                    log.Warn("链路低速，重连（" + stallReconnects + "）：" + file.RelativePath +
                             "，" + FormatSize((long)ex.BytesPerSecond) + "/s（阈值 " +
                             FormatSize(ex.Threshold) + "/s）");
                    CancelableSleep(2000, token);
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
                    log.Warn("下载失败 (" + attempt + "/" + MaxAttempts + ") " + file.RelativePath + ": " + ex.Message);
                    if (attempt == MaxAttempts)
                    {
                        throw new InstallerException("下载失败: " + file.RelativePath + " | " + ex.Message);
                    }
                    attempt++;
                    CancelableSleep(attempt * 2000, token);
                }
            }
        }

        private static void CancelableSleep(int milliseconds, CancellationToken token)
        {
            int left = milliseconds;
            while (left > 0)
            {
                if (token.IsCancellationRequested)
                {
                    throw new OperationCanceledException(token);
                }
                int step = Math.Min(100, left);
                System.Threading.Thread.Sleep(step);
                left -= step;
            }
        }

        /// <summary>
        /// Watches throughput over fixed windows. Two consecutive windows below
        /// the threshold mean the connection is throttled or stalled and should
        /// be re-established.
        /// </summary>
        private sealed class SpeedWatchdog
        {
            private readonly long _minBytesPerSecond;
            private readonly int _windowSeconds;
            private readonly ProgressState _state;
            private readonly int _workers;
            private DateTime _windowStart = DateTime.UtcNow;
            private long _windowBytes;
            private int _slowWindows;

            /// <summary>Threshold used by the most recent evaluation.</summary>
            public long LastThreshold { get; private set; }

            public SpeedWatchdog(
                long minBytesPerSecond, int windowSeconds, ProgressState state, int workers)
            {
                _minBytesPerSecond = minBytesPerSecond;
                _windowSeconds = Math.Max(5, windowSeconds);
                _state = state;
                _workers = Math.Max(1, workers);
            }

            public bool Add(int bytes, out double rate)
            {
                rate = 0;
                _windowBytes += bytes;
                DateTime now = DateTime.UtcNow;
                double seconds = (now - _windowStart).TotalSeconds;
                if (seconds < _windowSeconds)
                {
                    return false;
                }
                rate = _windowBytes / seconds;
                _windowStart = now;
                _windowBytes = 0;

                // Relative rule: a thread that falls below one third of its
                // fair share of the best aggregate speed is treated as stalled,
                // even when the absolute floor is disabled.
                long threshold = _minBytesPerSecond;
                if (_state != null)
                {
                    long share = _state.PeakShare(_workers);
                    long relative = share / 3;
                    if (relative > threshold)
                    {
                        threshold = relative;
                    }
                }
                LastThreshold = threshold;

                if (threshold <= 0 || rate >= threshold)
                {
                    _slowWindows = 0;
                    return false;
                }
                _slowWindows++;
                return _slowWindows >= 2;
            }
        }

        private sealed class StallException : IOException
        {
            public readonly double BytesPerSecond;
            public readonly long Threshold;

            public StallException(double bytesPerSecond, long threshold)
                : base("下载速度异常: " + FormatSize((long)bytesPerSecond) + "/s")
            {
                BytesPerSecond = bytesPerSecond;
                Threshold = threshold;
            }
        }
    }
}
