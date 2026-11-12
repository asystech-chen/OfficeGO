using System;
using System.Collections.Generic;

namespace OfficeInstaller.Core
{
    /// <summary>Office Click-to-Run constants: channel GUIDs, LCIDs, CDN layout.</summary>
    public static class C2RConstants
    {
        public const string CdnBase = "http://officecdn.microsoft.com/db";
        public const string VersionApi = "https://mrodevicemgr.officeapps.live.com/mrodevicemgrsvc/api/v2/C2RReleaseData";

        /// <summary>User-Agent for C2R requests; follows the assembly version.</summary>
        public static readonly string UserAgent =
            "OfficeGO/" + typeof(C2RConstants).Assembly.GetName().Version.ToString(3);

        // Canonical channel name -> audience FFN (channel GUID).
        private static readonly Dictionary<string, string> Channels =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "Beta",               "5440fd1f-7ecb-4221-8110-145efaa6372f" },
            { "MonthlyPreview",     "64256afe-f5d9-4f86-8936-8840a6a4f5be" },
            { "Current",            "492350f6-3a01-4f97-b9c0-c7c6ddf67d60" },
            { "MonthlyEnterprise",  "55336b82-a18d-4dd6-b5f6-9e5095c314a6" },
            { "SemiAnnualPreview",  "b8f9b850-328d-4355-9145-c59439a0c4cf" },
            { "SemiAnnual",         "7ffbc6bf-bc32-4f92-8982-f9dd17fd3114" },
            { "DevMain",            "ea4a4090-de26-49d7-93c1-91bff9e53fc3" },
            { "MicrosoftElite",     "b61285dd-d9f7-41f2-9757-8f61cba4e9c8" },
            { "PerpetualVL2019",    "f2e724c1-748f-4b47-8fb8-8e0d210e9208" },
            { "MicrosoftLTSC2019",  "1d2d2ea6-1680-4c56-ac58-a441c8c24ff9" },
            { "PerpetualVL2021",    "5030841d-c919-4594-8d2d-84ae4f96e58e" },
            { "MicrosoftLTSC2021",  "86752282-5841-4120-ac80-db03ae6b5fdb" },
            { "PerpetualVL2024",    "7983bac0-e531-40cf-be00-fd24fe66619c" },
            { "MicrosoftLTSC2024",  "c02d8fe6-5242-4da8-972f-82ee55e00671" }
        };

        // Friendly aliases used by ODT and community tools.
        private static readonly Dictionary<string, string> ChannelAliases =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "Monthly",          "Current" },
            { "CurrentChannel",   "Current" },
            { "InsiderFast",      "Beta" },
            { "DogfoodDevMain",   "DevMain" },
            { "Perpetual2019",    "PerpetualVL2019" },
            { "MicrosoftLTSC",    "MicrosoftLTSC2019" },
            { "Perpetual2021",    "PerpetualVL2021" },
            { "Perpetual2024",    "PerpetualVL2024" }
        };

        // Language culture -> decimal LCID used in C2R cab names.
        private static readonly Dictionary<string, int> Lcids =
            new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            { "ar-SA", 1025 }, { "bg-BG", 1026 }, { "cs-CZ", 1029 }, { "da-DK", 1030 },
            { "de-DE", 1031 }, { "el-GR", 1032 }, { "en-US", 1033 }, { "es-ES", 3082 },
            { "et-EE", 1061 }, { "fi-FI", 1035 }, { "fr-FR", 1036 }, { "he-IL", 1037 },
            { "hr-HR", 1050 }, { "hu-HU", 1038 }, { "it-IT", 1040 }, { "ja-JP", 1041 },
            { "ko-KR", 1042 }, { "lt-LT", 1063 }, { "lv-LV", 1062 }, { "nb-NO", 1044 },
            { "nl-NL", 1043 }, { "pl-PL", 1045 }, { "pt-BR", 1046 }, { "pt-PT", 2070 },
            { "ro-RO", 1048 }, { "ru-RU", 1049 }, { "sk-SK", 1051 }, { "sl-SI", 1060 },
            { "sr-Latn-RS", 9242 }, { "sv-SE", 1053 }, { "th-TH", 1054 }, { "tr-TR", 1055 },
            { "uk-UA", 1058 }, { "zh-CN", 2052 }, { "zh-TW", 1028 }, { "hi-IN", 1081 },
            { "id-ID", 1057 }, { "kk-KZ", 1087 }, { "MS-MY", 1086 }, { "vi-VN", 1066 },
            { "en-GB", 2057 }, { "es-MX", 2058 }, { "fr-CA", 3084 }
        };

        public static string ResolveChannel(string channel, out string canonical, out string ffn)
        {
            canonical = null;
            ffn = null;
            if (string.IsNullOrWhiteSpace(channel))
            {
                return "通道不能为空";
            }

            string value = channel.Trim();
            string alias;
            if (ChannelAliases.TryGetValue(value, out alias))
            {
                value = alias;
            }

            if (Channels.TryGetValue(value, out ffn))
            {
                // Preserve the canonical casing from the table (e.g. CURRENT -> Current).
                foreach (KeyValuePair<string, string> pair in Channels)
                {
                    if (string.Equals(pair.Key, value, StringComparison.OrdinalIgnoreCase))
                    {
                        canonical = pair.Key;
                        ffn = pair.Value;
                        break;
                    }
                }
                return null;
            }

            // Accept a raw channel GUID.
            foreach (KeyValuePair<string, string> pair in Channels)
            {
                if (string.Equals(pair.Value, value, StringComparison.OrdinalIgnoreCase))
                {
                    canonical = pair.Key;
                    ffn = pair.Value;
                    return null;
                }
            }

            return "未知通道: " + channel;
        }

        public static bool TryGetLcid(string culture, out int lcid)
        {
            lcid = 0;
            if (string.IsNullOrWhiteSpace(culture))
            {
                return false;
            }
            return Lcids.TryGetValue(culture.Trim(), out lcid);
        }

        /// <summary>Returns the canonical casing, e.g. zh-cn -> zh-CN.</summary>
        public static string CanonicalLanguage(string culture)
        {
            if (string.IsNullOrWhiteSpace(culture))
            {
                return culture;
            }
            foreach (string key in Lcids.Keys)
            {
                if (string.Equals(key, culture.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    return key;
                }
            }
            return culture.Trim();
        }

        private static readonly Dictionary<string, string> ProductIds =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "O365ProPlusRetail", "O365ProPlusRetail" },
            { "O365HomePremRetail", "O365HomePremRetail" },
            { "O365BusinessRetail", "O365BusinessRetail" },
            { "O365SmallBusPremRetail", "O365SmallBusPremRetail" },
            { "O365EduCloudRetail", "O365EduCloudRetail" },
            { "ProPlus2024Volume", "ProPlus2024Volume" },
            { "Standard2024Volume", "Standard2024Volume" },
            { "ProPlus2021Volume", "ProPlus2021Volume" },
            { "Standard2021Volume", "Standard2021Volume" },
            { "ProPlus2019Volume", "ProPlus2019Volume" },
            { "Standard2019Volume", "Standard2019Volume" },
            { "VisioProRetail", "VisioProRetail" },
            { "VisioStdRetail", "VisioStdRetail" },
            { "VisioPro2024Volume", "VisioPro2024Volume" },
            { "VisioStd2024Volume", "VisioStd2024Volume" },
            { "VisioPro2021Volume", "VisioPro2021Volume" },
            { "VisioStd2021Volume", "VisioStd2021Volume" },
            { "VisioPro2019Volume", "VisioPro2019Volume" },
            { "VisioStd2019Volume", "VisioStd2019Volume" },
            { "ProjectProRetail", "ProjectProRetail" },
            { "ProjectStdRetail", "ProjectStdRetail" },
            { "ProjectPro2024Volume", "ProjectPro2024Volume" },
            { "ProjectStd2024Volume", "ProjectStd2024Volume" },
            { "ProjectPro2021Volume", "ProjectPro2021Volume" },
            { "ProjectStd2021Volume", "ProjectStd2021Volume" },
            { "ProjectPro2019Volume", "ProjectPro2019Volume" },
            { "ProjectStd2019Volume", "ProjectStd2019Volume" },
            { "WordRetail", "WordRetail" },
            { "ExcelRetail", "ExcelRetail" },
            { "PowerPointRetail", "PowerPointRetail" },
            { "OutlookRetail", "OutlookRetail" },
            { "AccessRetail", "AccessRetail" },
            { "PublisherRetail", "PublisherRetail" },
            { "OneNoteRetail", "OneNoteRetail" },
            { "MondoVolume", "MondoVolume" }
        };

        private static readonly Dictionary<string, string> AppNames =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "Access", "Access" }, { "Excel", "Excel" }, { "Lync", "Lync" },
            { "OneDrive", "OneDrive" }, { "OneNote", "OneNote" }, { "Outlook", "Outlook" },
            { "PowerPoint", "PowerPoint" }, { "Publisher", "Publisher" }, { "Teams", "Teams" },
            { "Word", "Word" }, { "Groove", "Groove" }
        };

        /// <summary>Known SKUs are returned with canonical casing; unknown ones are kept as typed.</summary>
        public static string CanonicalProduct(string product)
        {
            if (string.IsNullOrWhiteSpace(product))
            {
                return product;
            }
            string canonical;
            return ProductIds.TryGetValue(product.Trim(), out canonical) ? canonical : product.Trim();
        }

        public static string CanonicalApp(string app)
        {
            if (string.IsNullOrWhiteSpace(app))
            {
                return app;
            }
            string canonical;
            return AppNames.TryGetValue(app.Trim(), out canonical) ? canonical : app.Trim();
        }

        /// <summary>Returns bitness string "64" or "32" for an arch.</summary>
        public static string Bitness(string arch)
        {
            return string.Equals(arch, "x86", StringComparison.OrdinalIgnoreCase) ? "32" : "64";
        }

        /// <summary>Returns the C2R arch token, e.g. x64 / x86.</summary>
        public static string ArchToken(string arch)
        {
            return string.Equals(arch, "x86", StringComparison.OrdinalIgnoreCase) ? "x86" : "x64";
        }

        /// <summary>
        /// Bitness of the ClickToRun bootstrap on this machine. The service is
        /// 64-bit on 64-bit Windows even when Office itself is 32-bit.
        /// </summary>
        public static string BootstrapBitness()
        {
            return Environment.Is64BitOperatingSystem ? "64" : "32";
        }
    }
}
