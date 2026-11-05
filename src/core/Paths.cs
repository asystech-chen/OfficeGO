using System;
using System.Collections.Generic;
using System.IO;

namespace OfficeInstaller.Core
{
    /// <summary>Writable locations. Never writes to the executable directory.</summary>
    public static class Paths
    {
        public static string ExeDirectory
        {
            get
            {
                string exe = System.Reflection.Assembly.GetEntryAssembly().Location;
                return Path.GetDirectoryName(exe);
            }
        }

        public static string CurrentDirectory
        {
            get { return Environment.CurrentDirectory; }
        }

        public static string ProgramDataRoot
        {
            get
            {
                string root = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
                return Path.Combine(root, "OfficeInstaller");
            }
        }

        public static string DefaultCache
        {
            get { return Path.Combine(ProgramDataRoot, "Source"); }
        }

        public static string LogDirectory
        {
            get { return Path.Combine(ProgramDataRoot, "logs"); }
        }

        public static string TempDirectory
        {
            get { return Path.Combine(Path.GetTempPath(), "OfficeInstaller"); }
        }

        public static string NewLogFile()
        {
            return Path.Combine(
                LogDirectory,
                "install-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".log");
        }

        /// <summary>True for Windows/Program Files trees, where downloads should never land.</summary>
        public static bool IsSystemDirectory(string path)
        {
            try
            {
                string full = Path.GetFullPath(path).TrimEnd('\\', '/') + Path.DirectorySeparatorChar;
                string[] roots = new[]
                {
                    Environment.GetFolderPath(Environment.SpecialFolder.Windows),
                    Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                    Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)
                };

                foreach (string root in roots)
                {
                    if (string.IsNullOrEmpty(root))
                    {
                        continue;
                    }
                    string prefix = Path.GetFullPath(root).TrimEnd('\\', '/') + Path.DirectorySeparatorChar;
                    if (full.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
            catch
            {
                return true;
            }
            return false;
        }

        /// <summary>Creates and deletes a probe file to test real write access.</summary>
        public static bool IsWritableDirectory(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return false;
            }
            try
            {
                string full = Path.GetFullPath(path);
                if (!Directory.Exists(full))
                {
                    return false;
                }
                string probe = Path.Combine(full, ".oi-write-" + Guid.NewGuid().ToString("N"));
                using (FileStream stream = new FileStream(
                    probe, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    // Probe only.
                }
                File.Delete(probe);
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// INI search order: explicit path, exe directory, current directory,
        /// then ProgramData. Returns null when no INI exists (built-in defaults).
        /// </summary>
        public static string ResolveIni(string explicitPath, out string error)
        {
            error = null;

            if (!string.IsNullOrWhiteSpace(explicitPath))
            {
                try
                {
                    string full = Path.GetFullPath(explicitPath);
                    if (File.Exists(full))
                    {
                        return full;
                    }
                    error = "指定的 INI 不存在，继续查找默认位置: " + full;
                }
                catch
                {
                    error = "指定的 INI 路径无效，继续查找默认位置: " + explicitPath;
                }
            }

            List<string> candidates = new List<string>();
            if (!string.IsNullOrEmpty(ExeDirectory))
            {
                candidates.Add(Path.Combine(ExeDirectory, "office-installer.ini"));
            }
            if (!string.IsNullOrEmpty(CurrentDirectory))
            {
                candidates.Add(Path.Combine(CurrentDirectory, "office-installer.ini"));
            }
            candidates.Add(Path.Combine(ProgramDataRoot, "office-installer.ini"));

            foreach (string candidate in candidates)
            {
                if (File.Exists(candidate))
                {
                    return Path.GetFullPath(candidate);
                }
            }

            return null;
        }
    }
}
