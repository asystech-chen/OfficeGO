using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;

namespace OfficeInstaller.Core
{
    public enum KeyFamily
    {
        None,
        Office,
        Windows
    }

    /// <summary>One SKU row from a pkeyconfig table.</summary>
    public sealed class KeyEntryInfo
    {
        public int Group;
        public long Start;
        public long End;
        public string Edition;
        public string KeyType;
        public string Description;
        public string PartNumber;
        public string Eula;
        public KeyFamily Family;
    }

    /// <summary>
    /// Offline lookup table built from Microsoft's `pkeyconfig` files.
    /// The tables are embedded as gzip resources; nothing is read from the
    /// network and no DLL is involved.
    /// </summary>
    public static class KeyDatabase
    {
        private const string OfficeResource = "OfficeInstaller.Core.OfficeKeyIndex.tsv.gz";
        private const string WindowsResource = "OfficeInstaller.Core.WindowsKeyIndex.tsv.gz";

        private static readonly object Sync = new object();
        private static Dictionary<int, List<KeyEntryInfo>> _office;
        private static Dictionary<int, List<KeyEntryInfo>> _windows;

        /// <summary>Directory containing plain .tsv files, used by the test runner.</summary>
        public static string OverrideDirectory { get; set; }

        public static bool TryResolve(DecodedProductKey decoded, out KeyEntryInfo info)
        {
            info = null;
            if (decoded == null)
            {
                return false;
            }
            EnsureLoaded();

            KeyEntryInfo found = Find(_office, decoded.Group, decoded.Serial);
            if (found != null)
            {
                info = found;
                return true;
            }
            found = Find(_windows, decoded.Group, decoded.Serial);
            if (found != null)
            {
                info = found;
                return true;
            }
            return false;
        }

        /// <summary>True when the group id belongs to the Windows table.</summary>
        public static bool IsWindowsGroup(int group)
        {
            EnsureLoaded();
            return _windows.ContainsKey(group);
        }

        private static KeyEntryInfo Find(Dictionary<int, List<KeyEntryInfo>> table, int group, long serial)
        {
            List<KeyEntryInfo> entries;
            if (!table.TryGetValue(group, out entries))
            {
                return null;
            }
            foreach (KeyEntryInfo entry in entries)
            {
                if (serial >= entry.Start && serial <= entry.End)
                {
                    return entry;
                }
            }
            // A group with a single entry is still useful when the serial fell
            // outside the documented range (for example a re-used key block).
            return entries.Count == 1 ? entries[0] : null;
        }

        private static void EnsureLoaded()
        {
            if (_office != null && _windows != null)
            {
                return;
            }
            lock (Sync)
            {
                if (_office == null)
                {
                    _office = Load("OfficeKeyIndex.tsv", OfficeResource, KeyFamily.Office);
                }
                if (_windows == null)
                {
                    _windows = Load("WindowsKeyIndex.tsv", WindowsResource, KeyFamily.Windows);
                }
            }
        }

        private static Dictionary<int, List<KeyEntryInfo>> Load(string fileName, string resource, KeyFamily family)
        {
            Dictionary<int, List<KeyEntryInfo>> table = new Dictionary<int, List<KeyEntryInfo>>();
            using (Stream stream = OpenTable(fileName, resource))
            {
                if (stream == null)
                {
                    return table;
                }
                using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        if (line.Length == 0 || line[0] == '#')
                        {
                            continue;
                        }
                        string[] parts = line.Split('\t');
                        if (parts.Length < 7)
                        {
                            continue;
                        }
                        int group;
                        long start;
                        long end;
                        if (!int.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out group)
                            || !long.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out start)
                            || !long.TryParse(parts[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out end))
                        {
                            continue;
                        }

                        KeyEntryInfo entry = new KeyEntryInfo();
                        entry.Group = group;
                        entry.Start = start;
                        entry.End = end;
                        entry.Edition = parts[3];
                        entry.KeyType = parts[4];
                        entry.Description = parts[5];
                        entry.PartNumber = parts[6];
                        entry.Eula = parts.Length > 7 ? parts[7] : string.Empty;
                        entry.Family = family;

                        List<KeyEntryInfo> list;
                        if (!table.TryGetValue(group, out list))
                        {
                            list = new List<KeyEntryInfo>();
                            table[group] = list;
                        }
                        list.Add(entry);
                    }
                }
            }
            return table;
        }

        private static Stream OpenTable(string fileName, string resource)
        {
            string directory = OverrideDirectory;
            if (!string.IsNullOrEmpty(directory))
            {
                string path = Path.Combine(directory, fileName);
                if (File.Exists(path))
                {
                    return File.OpenRead(path);
                }
            }

            Assembly assembly = typeof(KeyDatabase).Assembly;
            Stream stream = assembly.GetManifestResourceStream(resource);
            if (stream == null)
            {
                return null;
            }
            return new GZipStream(stream, CompressionMode.Decompress);
        }
    }
}
