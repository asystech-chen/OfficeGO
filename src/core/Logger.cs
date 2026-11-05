using System;
using System.Globalization;
using System.IO;

namespace OfficeInstaller.Core
{
    public enum LogLevel
    {
        Debug = 0,
        Info = 1,
        Warn = 2,
        Error = 3
    }

    /// <summary>Opt-in logger. Writes nothing at all when disabled.</summary>
    public sealed class Logger
    {
        private readonly object _gate = new object();
        private readonly bool _enabled;
        private readonly string _path;
        private readonly LogLevel _minLevel;

        private Logger(bool enabled, string path, LogLevel minLevel)
        {
            _enabled = enabled;
            _path = path;
            _minLevel = minLevel;
            if (_enabled && !string.IsNullOrEmpty(_path))
            {
                try
                {
                    string dir = System.IO.Path.GetDirectoryName(_path);
                    if (!string.IsNullOrEmpty(dir))
                    {
                        Directory.CreateDirectory(dir);
                    }
                }
                catch
                {
                    // Logging must never break installation.
                }
            }
        }

        public bool Enabled
        {
            get { return _enabled; }
        }

        public string Path
        {
            get { return _path; }
        }

        public static Logger Disabled()
        {
            return new Logger(false, null, LogLevel.Info);
        }

        public static Logger Create(bool enabled, string path, LogLevel minLevel)
        {
            if (!enabled)
            {
                return Disabled();
            }
            if (string.IsNullOrEmpty(path))
            {
                path = Paths.NewLogFile();
            }
            return new Logger(true, path, minLevel);
        }

        public void Debug(string message) { Write(LogLevel.Debug, message); }
        public void Info(string message) { Write(LogLevel.Info, message); }
        public void Warn(string message) { Write(LogLevel.Warn, message); }
        public void Error(string message) { Write(LogLevel.Error, message); }

        public void Error(string message, Exception ex)
        {
            Write(LogLevel.Error, message + " | " + ex.GetType().Name + ": " + ex.Message);
            if (ex.StackTrace != null)
            {
                Write(LogLevel.Debug, ex.StackTrace);
            }
        }

        private void Write(LogLevel level, string message)
        {
            if (!_enabled || level < _minLevel)
            {
                return;
            }

            string line = string.Format(
                CultureInfo.InvariantCulture,
                "{0:yyyy-MM-dd HH:mm:ss.fff} [{1}] {2}",
                DateTime.Now,
                level.ToString().ToUpperInvariant(),
                message);

            lock (_gate)
            {
                try
                {
                    File.AppendAllText(_path, line + Environment.NewLine);
                }
                catch
                {
                    // Never surface logging failures to the install flow.
                }
            }
        }
    }
}
