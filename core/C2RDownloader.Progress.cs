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
        private DateTime _lastProgressAt = DateTime.UtcNow;
        private double _speed;
        private double _peakSpeed;
        private DateTime _lastEmit = DateTime.MinValue;
        private bool _merging;
        private long _mergeDone;
        private long _mergeTotal;
        private long _mergeLastDone;
        private DateTime _mergeLastAt = DateTime.UtcNow;
        private double _mergeSpeed;

        public string CurrentFile;
        public string Mode;
        public string Status;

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
                _lastProgressAt = DateTime.UtcNow;
                _speed = 0;
                EmitLocked(true);
            }
        }

        public void BeginSegmentedFile(int segmentCount)
        {
            BeginSegmentedFile(segmentCount, 0);
        }

        public void BeginSegmentedFile(int segmentCount, long initialBytes)
        {
            lock (_gate)
            {
                _segments = new long[Math.Max(1, segmentCount)];
                _current = Math.Max(0, Math.Min(initialBytes, _total > 0 ? _total : initialBytes));
                _lastDone = DoneLocked;
                _lastSpeedAt = DateTime.UtcNow;
                _lastProgressAt = DateTime.UtcNow;
                _speed = 0;
                _peakSpeed = 0;
                _merging = false;
                _mergeDone = 0;
                _mergeTotal = 0;
                EmitLocked(true);
            }
        }

        /// <summary>Switches the UI to merge mode for the current file.</summary>
        public void BeginMerge(long alreadyMerged, long totalBytes)
        {
            lock (_gate)
            {
                _merging = true;
                _mergeDone = Math.Max(0, alreadyMerged);
                _mergeTotal = Math.Max(0, totalBytes);
                _mergeLastDone = _mergeDone;
                _mergeLastAt = DateTime.UtcNow;
                _mergeSpeed = 0;
                _lastProgressAt = DateTime.UtcNow;
                EmitLocked(true);
            }
        }

        public void SetMergeProgress(long mergedBytes)
        {
            lock (_gate)
            {
                if (!_merging)
                {
                    return;
                }
                _mergeDone = Math.Max(0, mergedBytes);
                DateTime now = DateTime.UtcNow;
                double seconds = (now - _mergeLastAt).TotalSeconds;
                if (seconds >= 1.0)
                {
                    double instant = (_mergeDone - _mergeLastDone) / seconds;
                    if (instant < 0)
                    {
                        instant = 0;
                    }
                    _mergeSpeed = _mergeSpeed <= 0 ? instant : _mergeSpeed * 0.7 + instant * 0.3;
                    _mergeLastDone = _mergeDone;
                    _mergeLastAt = now;
                }
                _lastProgressAt = now;
                EmitLocked(false);
            }
        }

        public void EndMerge()
        {
            lock (_gate)
            {
                _merging = false;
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
                _lastProgressAt = DateTime.UtcNow;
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
                _lastProgressAt = DateTime.UtcNow;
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
                _merging = false;
                _mergeDone = 0;
                _mergeTotal = 0;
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

        /// <summary>
        /// Average per-thread share of the best aggregate speed seen so far.
        /// Used by the stall watchdog to reconnect a thread when it falls
        /// below a third of what the link has already proven it can do.
        /// </summary>
        public long BytesDownloaded()
        {
            lock (_gate)
            {
                return DoneLocked;
            }
        }

        public double PeakSpeedBytesPerSecond()
        {
            lock (_gate)
            {
                return _peakSpeed;
            }
        }

        /// <summary>
        /// Clears speed statistics so a new file or a new round measures its own
        /// peak instead of inheriting an earlier, possibly higher rate.
        /// </summary>
        public void ResetSpeedStats()
        {
            lock (_gate)
            {
                _speed = 0;
                _peakSpeed = 0;
                _lastDone = DoneLocked;
                _lastSpeedAt = DateTime.UtcNow;
                _lastProgressAt = DateTime.UtcNow;
            }
        }

        /// <summary>Bytes of the file currently being downloaded (all segments).</summary>
        public long CurrentFileBytes()
        {
            lock (_gate)
            {
                return _current;
            }
        }

        public long PeakShare(int workers)
        {
            lock (_gate)
            {
                return (long)(_peakSpeed / Math.Max(1, workers));
            }
        }

        public string Describe()
        {
            lock (_gate)
            {
                double speed = _speed;
                if ((DateTime.UtcNow - _lastProgressAt).TotalSeconds > 10)
                {
                    speed = 0;
                }
                string total = _totalKnown
                    ? " / " + C2RDownloader.FormatSize(_total)
                    : string.Empty;
                string merge = string.Empty;
                if (_merging && _mergeTotal > 0)
                {
                    merge = "，合并 " + (_mergeDone * 100 / _mergeTotal) + "%";
                }
                return C2RDownloader.FormatSize((long)speed) + "/s，" +
                       C2RDownloader.FormatSize(DoneLocked) + total + merge +
                       (string.IsNullOrEmpty(CurrentFile) ? string.Empty : "，文件: " + CurrentFile) +
                       (string.IsNullOrEmpty(Mode) ? string.Empty : "，" + Mode);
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
                if (_speed > _peakSpeed)
                {
                    _peakSpeed = _speed;
                }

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
            progress.BytesPerSecond = _merging ? _mergeSpeed : _speed;
            progress.CurrentFile = CurrentFile;
            progress.Mode = Mode;
            progress.Status = Status;
            progress.Merging = _merging;
            progress.MergeBytes = _mergeDone;
            progress.MergeTotal = _mergeTotal;
            _callback(progress);
        }
    }
}
