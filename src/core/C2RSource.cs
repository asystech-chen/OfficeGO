using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;

namespace OfficeInstaller.Core
{
    /// <summary>One usable C2R source tree (root that contains an "Office" folder).</summary>
    public sealed class C2RSource
    {
        public string RootPath;
        public string DataPath;          // <Root>\Office\Data
        public string Version;
        public string Arch;
        public List<string> Languages = new List<string>();
        public bool IsCache;

        public string VersionDataPath
        {
            get { return Path.Combine(DataPath, Version); }
        }

        public override string ToString()
        {
            return Version + " " + Arch + " " + string.Join(",", Languages.ToArray()) + " @ " + RootPath;
        }
    }

    /// <summary>
    /// Finds offline C2R packages: <root>\Office\Data, <root>\*\Office\Data.
    /// A package is only accepted when every required file exists and is non-empty.
    /// </summary>
    public static class SourceScanner
    {
        private static readonly Regex VersionCabPattern =
            new Regex(@"^v(32|64)_(\d+\.\d+\.\d+\.\d+)\.cab$", RegexOptions.IgnoreCase);

        public static List<C2RSource> Scan(InstallConfig cfg, Logger log)
        {
            List<C2RSource> results = new List<C2RSource>();
            HashSet<string> seenDataPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string root in CandidateRoots(cfg))
            {
                log.Debug("扫描根目录: " + root);
                foreach (string dataPath in FindDataDirectories(root))
                {
                    string fullData = SafeFullPath(dataPath);
                    if (fullData == null || !seenDataPaths.Add(fullData))
                    {
                        continue;
                    }
                    log.Debug("发现 Data 目录: " + fullData);
                    foreach (C2RSource source in InspectDataDirectory(fullData, cfg))
                    {
                        log.Info("离线包: " + source);
                        results.Add(source);
                    }
                }
            }

            return results;
        }

        private static IEnumerable<string> CandidateRoots(InstallConfig cfg)
        {
            List<string> roots = new List<string>();
            AddRoot(roots, Paths.ExeDirectory);
            AddRoot(roots, Paths.CurrentDirectory);

            if (!string.IsNullOrEmpty(cfg.SourcePath))
            {
                AddRoot(roots, cfg.SourcePath);
            }
            foreach (string path in cfg.ScanPaths)
            {
                AddRoot(roots, path);
            }

            if (cfg.ScanDrives)
            {
                try
                {
                    foreach (DriveInfo drive in DriveInfo.GetDrives())
                    {
                        try
                        {
                            if (drive.IsReady)
                            {
                                AddRoot(roots, drive.RootDirectory.FullName);
                            }
                        }
                        catch
                        {
                            // Ignore unreadable drives.
                        }
                    }
                }
                catch
                {
                    // Drive enumeration is best-effort.
                }
            }

            return roots;
        }

        private static void AddRoot(List<string> roots, string path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return;
            }

            try
            {
                string full = Path.GetFullPath(path);

                // If pointed at an "Office" folder, use its parent as the root.
                if (string.Equals(Path.GetFileName(full), "Office", StringComparison.OrdinalIgnoreCase))
                {
                    full = Path.GetDirectoryName(full);
                }

                foreach (string existing in roots)
                {
                    if (string.Equals(existing, full, StringComparison.OrdinalIgnoreCase))
                    {
                        return;
                    }
                }
                roots.Add(full);
            }
            catch
            {
                // Ignore invalid paths.
            }
        }

        private static IEnumerable<string> FindDataDirectories(string root)
        {
            List<string> dataDirs = new List<string>();
            AddIfExists(dataDirs, Path.Combine(root, "Office", "Data"));

            try
            {
                foreach (string sub in Directory.GetDirectories(root))
                {
                    string name = Path.GetFileName(sub);
                    if (string.Equals(name, "Office", StringComparison.OrdinalIgnoreCase))
                    {
                        AddIfExists(dataDirs, Path.Combine(sub, "Data"));
                    }
                    else
                    {
                        AddIfExists(dataDirs, Path.Combine(sub, "Office", "Data"));
                    }
                }
            }
            catch
            {
                // Unreadable directory: skip.
            }

            return dataDirs;
        }

        private static void AddIfExists(List<string> list, string path)
        {
            try
            {
                if (Directory.Exists(path))
                {
                    list.Add(path);
                }
            }
            catch
            {
                // Ignore.
            }
        }

        private static List<C2RSource> InspectDataDirectory(string dataPath, InstallConfig cfg)
        {
            List<C2RSource> found = new List<C2RSource>();
            string bit = C2RConstants.Bitness(cfg.InstallArch);
            string arch = C2RConstants.ArchToken(cfg.InstallArch);

            HashSet<string> versions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                foreach (string file in Directory.GetFiles(dataPath, "v*_*.cab"))
                {
                    Match match = VersionCabPattern.Match(Path.GetFileName(file));
                    if (match.Success && match.Groups[1].Value == bit)
                    {
                        versions.Add(match.Groups[2].Value);
                    }
                }
            }
            catch
            {
                // Ignore unreadable source.
            }

            try
            {
                foreach (string dir in Directory.GetDirectories(dataPath))
                {
                    string name = Path.GetFileName(dir);
                    if (!Regex.IsMatch(name, @"^\d+\.\d+\.\d+\.\d+$"))
                    {
                        continue;
                    }
                    if (File.Exists(Path.Combine(dir, "stream." + arch + ".x-none.dat")))
                    {
                        versions.Add(name);
                    }
                }
            }
            catch
            {
                // Ignore.
            }

            foreach (string version in versions)
            {
                List<string> availableLanguages = new List<string>();
                foreach (string language in cfg.Languages)
                {
                    if (HasLanguage(dataPath, version, arch, bit, language))
                    {
                        availableLanguages.Add(language);
                    }
                }

                if (availableLanguages.Count != cfg.Languages.Count)
                {
                    continue;
                }

                if (!HasVersionCab(dataPath, version, bit))
                {
                    continue;
                }

                C2RSource source = new C2RSource();
                source.RootPath = Path.GetDirectoryName(Path.GetDirectoryName(dataPath));
                source.DataPath = dataPath;
                source.Version = version;
                source.Arch = arch;
                source.Languages = availableLanguages;
                found.Add(source);
            }

            return found;
        }

        private static bool HasVersionCab(string dataPath, string version, string bit)
        {
            // YAOCTRI requires the versioned cab (v64_<version>.cab), not the
            // generic v64.cab, to make sure the directory and version match.
            return IsNonEmptyFile(Path.Combine(dataPath, "v" + bit + "_" + version + ".cab"));
        }

        /// <summary>
        /// Checks that a source is complete: the versioned cab and every
        /// language payload exist and are non-empty.
        /// </summary>
        public static bool IsComplete(C2RSource source, List<string> missing)
        {
            if (missing == null)
            {
                missing = new List<string>();
            }
            if (source == null)
            {
                missing.Add("离线包");
                return false;
            }

            string bit = C2RConstants.Bitness(source.Arch);
            bool complete = true;

            if (!HasVersionCab(source.DataPath, source.Version, bit))
            {
                missing.Add("v" + bit + "_" + source.Version + ".cab");
                complete = false;
            }

            foreach (string language in source.Languages)
            {
                if (!HasLanguage(source.DataPath, source.Version, source.Arch, bit, language))
                {
                    missing.Add("语言 " + language);
                    complete = false;
                }
            }

            return complete;
        }

        public static bool HasLanguage(string dataPath, string version, string arch, string bit, string language)
        {
            int lcid;
            if (!C2RConstants.TryGetLcid(language, out lcid))
            {
                return false;
            }

            string dir = Path.Combine(dataPath, version);
            string langToken = language.ToLowerInvariant();

            bool officeFiles = IsNonEmptyFile(Path.Combine(dir, "i" + bit + "0.cab"))
                && IsNonEmptyFile(Path.Combine(dir, "s" + bit + "0.cab"))
                && IsNonEmptyFile(Path.Combine(dir, "i" + bit + lcid + ".cab"))
                && IsNonEmptyFile(Path.Combine(dir, "s" + bit + lcid + ".cab"))
                && IsNonEmptyFile(Path.Combine(dir, "stream." + arch + ".x-none.dat"))
                && IsNonEmptyFile(Path.Combine(dir, "stream." + arch + "." + langToken + ".dat"));

            if (!officeFiles)
            {
                return false;
            }

            // 64-bit Windows needs the 64-bit ClickToRun bootstrap cabs even for
            // a 32-bit Office installation.
            string bootstrapBit = C2RConstants.BootstrapBitness();
            if (!string.Equals(bootstrapBit, bit, StringComparison.Ordinal))
            {
                return IsNonEmptyFile(Path.Combine(dir, "i" + bootstrapBit + "0.cab"))
                    && IsNonEmptyFile(Path.Combine(dir, "i" + bootstrapBit + lcid + ".cab"));
            }

            return true;
        }

        public static bool IsNonEmptyFile(string path)
        {
            try
            {
                FileInfo info = new FileInfo(path);
                return info.Exists && info.Length > 0;
            }
            catch
            {
                return false;
            }
        }

        public static C2RSource FindBest(
            List<C2RSource> sources, string version, string arch, List<string> languages)
        {
            C2RSource best = null;
            foreach (C2RSource source in sources)
            {
                if (!string.Equals(source.Arch, arch, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                if (!string.IsNullOrEmpty(version) &&
                    !string.Equals(source.Version, version, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                bool hasAll = true;
                foreach (string lang in languages)
                {
                    if (!ContainsIgnoreCase(source.Languages, lang))
                    {
                        hasAll = false;
                        break;
                    }
                }
                if (!hasAll)
                {
                    continue;
                }

                if (best == null || CompareVersions(source.Version, best.Version) > 0)
                {
                    best = source;
                }
            }
            return best;
        }

        public static string HighestVersion(List<C2RSource> sources, string arch, List<string> languages)
        {
            C2RSource best = FindBest(sources, null, arch, languages);
            return best == null ? null : best.Version;
        }

        public static int CompareVersions(string left, string right)
        {
            string[] a = (left ?? "0.0.0.0").Split('.');
            string[] b = (right ?? "0.0.0.0").Split('.');
            int count = Math.Max(a.Length, b.Length);
            for (int i = 0; i < count; i++)
            {
                long av = i < a.Length ? ParsePart(a[i]) : 0;
                long bv = i < b.Length ? ParsePart(b[i]) : 0;
                if (av != bv)
                {
                    return av < bv ? -1 : 1;
                }
            }
            return 0;
        }

        private static long ParsePart(string value)
        {
            long parsed;
            return long.TryParse(value, out parsed) ? parsed : 0;
        }

        private static bool ContainsIgnoreCase(List<string> list, string value)
        {
            foreach (string item in list)
            {
                if (string.Equals(item, value, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        private static string SafeFullPath(string path)
        {
            try
            {
                return Path.GetFullPath(path);
            }
            catch
            {
                return null;
            }
        }
    }
}
