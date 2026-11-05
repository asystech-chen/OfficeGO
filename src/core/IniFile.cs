using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Minimal INI reader. Supports [sections], key=value, ; and # comments,
    /// quoted values and optional inline comments after whitespace.
    /// Read-only by design: the installer never writes INI files.
    /// </summary>
    public sealed class IniFile
    {
        private readonly Dictionary<string, Dictionary<string, string>> _sections =
            new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

        public string Path { get; private set; }

        public static IniFile Load(string path)
        {
            IniFile ini = new IniFile();
            ini.Path = path;
            string current = string.Empty;

            foreach (string raw in File.ReadAllLines(path, Encoding.UTF8))
            {
                string line = raw.Trim();
                if (line.Length == 0)
                {
                    continue;
                }
                if (line[0] == ';' || line[0] == '#')
                {
                    continue;
                }
                if (line[0] == '[')
                {
                    int end = line.IndexOf(']');
                    if (end > 0)
                    {
                        current = line.Substring(1, end - 1).Trim();
                    }
                    continue;
                }

                int eq = line.IndexOf('=');
                if (eq <= 0)
                {
                    continue;
                }

                string key = line.Substring(0, eq).Trim();
                string value = Unquote(StripInlineComment(line.Substring(eq + 1).Trim()));

                Dictionary<string, string> section;
                if (!ini._sections.TryGetValue(current, out section))
                {
                    section = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    ini._sections[current] = section;
                }
                section[key] = value;
            }

            return ini;
        }

        public bool HasSection(string section)
        {
            return _sections.ContainsKey(section);
        }

        public string Get(string section, string key, string fallback)
        {
            Dictionary<string, string> values;
            if (_sections.TryGetValue(section, out values))
            {
                string value;
                if (values.TryGetValue(key, out value))
                {
                    return value;
                }
            }
            return fallback;
        }

        public bool GetBool(string section, string key, bool fallback)
        {
            string value = Get(section, key, null);
            if (value == null)
            {
                return fallback;
            }
            return ParseBool(value, fallback);
        }

        public int GetInt(string section, string key, int fallback)
        {
            string value = Get(section, key, null);
            int parsed;
            if (value != null && int.TryParse(value, out parsed))
            {
                return parsed;
            }
            return fallback;
        }

        public List<string> GetList(string section, string key, string fallback)
        {
            string value = Get(section, key, null);
            if (value == null)
            {
                value = fallback;
            }
            return SplitList(value);
        }

        public static List<string> SplitList(string value)
        {
            List<string> result = new List<string>();
            if (string.IsNullOrWhiteSpace(value))
            {
                return result;
            }
            foreach (string part in value.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string item = part.Trim();
                if (item.Length > 0)
                {
                    result.Add(item);
                }
            }
            return result;
        }

        public static bool ParseBool(string value, bool fallback)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return fallback;
            }
            switch (value.Trim().ToLowerInvariant())
            {
                case "1":
                case "true":
                case "yes":
                case "on":
                case "y":
                    return true;
                case "0":
                case "false":
                case "no":
                case "off":
                case "n":
                    return false;
                default:
                    return fallback;
            }
        }

        private static string StripInlineComment(string value)
        {
            bool inQuote = false;
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (c == '"')
                {
                    inQuote = !inQuote;
                }
                else if (!inQuote && (c == ';' || c == '#') && (i == 0 || char.IsWhiteSpace(value[i - 1])))
                {
                    return value.Substring(0, i).Trim();
                }
            }
            return value;
        }

        private static string Unquote(string value)
        {
            if (value.Length >= 2 && value[0] == '"' && value[value.Length - 1] == '"')
            {
                return value.Substring(1, value.Length - 2);
            }
            return value;
        }
    }
}
