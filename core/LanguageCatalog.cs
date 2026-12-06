using System;
using System.Collections.Generic;

namespace OfficeInstaller.Core
{
    public sealed class LanguageEntry
    {
        public string Code;
        public string Name;

        public LanguageEntry(string code, string name)
        {
            Code = code;
            Name = name;
        }

        public override string ToString()
        {
            return Name + " (" + Code + ")";
        }
    }

    /// <summary>Common Office display/proofing languages.</summary>
    public static class LanguageCatalog
    {
        public static readonly List<LanguageEntry> All = new List<LanguageEntry>
        {
            new LanguageEntry("zh-CN", "中文（简体）"),
            new LanguageEntry("zh-TW", "中文（繁体）"),
            new LanguageEntry("en-US", "English (United States)"),
            new LanguageEntry("en-GB", "English (United Kingdom)"),
            new LanguageEntry("ja-JP", "日本語"),
            new LanguageEntry("ko-KR", "한국어"),
            new LanguageEntry("de-DE", "Deutsch"),
            new LanguageEntry("fr-FR", "Français"),
            new LanguageEntry("es-ES", "Español"),
            new LanguageEntry("pt-BR", "Português (Brasil)"),
            new LanguageEntry("ru-RU", "Русский"),
            new LanguageEntry("it-IT", "Italiano"),
            new LanguageEntry("nl-NL", "Nederlands"),
            new LanguageEntry("pl-PL", "Polski"),
            new LanguageEntry("tr-TR", "Türkçe"),
            new LanguageEntry("ar-SA", "العربية")
        };

        public static LanguageEntry Find(string code)
        {
            if (string.IsNullOrWhiteSpace(code))
            {
                return null;
            }
            foreach (LanguageEntry entry in All)
            {
                if (string.Equals(entry.Code, code.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return null;
        }
    }
}
