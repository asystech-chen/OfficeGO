using System;
using System.Collections.Generic;

namespace OfficeInstaller.Core
{
    public sealed class ProductEntry
    {
        public string Id;
        public string Name;
        public string Category;
        /// <summary>可选组件；null = 未知产品（显示全部），空数组 = 不显示组件区。</summary>
        public string[] Apps;
        /// <summary>单应用产品：组件固定，不可取消。</summary>
        public bool LockApps;
        /// <summary>单产品模式（勾选多个独立 SKU），不是真正的套件。</summary>
        public bool IsSingle;
        public string Year;
        public bool IsVolume;
        /// <summary>旧目录里的独立应用 SKU（Word2024Retail 等），UI 不再列出。</summary>
        public bool IsIndividualSku;

        public ProductEntry(string id, string name, string category)
        {
            Id = id;
            Name = name;
            Category = category;
            Apps = ProductCatalog.AppsFor(id);
            LockApps = Apps != null && Apps.Length == 1;
            IsSingle = ProductCatalog.IsSingle(id);
            Year = ProductCatalog.SingleYear(id);
            IsVolume = ProductCatalog.IsSingleVolume(id);
            string legacyYear;
            bool legacyVolume;
            string legacyApp;
            IsIndividualSku = ProductCatalog.TryParseLegacySingle(
                id, out legacyYear, out legacyVolume, out legacyApp);
        }

        public override string ToString()
        {
            return Name + " (" + Id + ")";
        }
    }

    /// <summary>Known Office C2R product IDs with Chinese display names.</summary>
    public static class ProductCatalog
    {
        public const string TypeMicrosoft365 = "Microsoft 365";
        public const string TypeOffice2024 = "Office 2024";
        public const string TypeOffice2021 = "Office 2021";
        public const string TypeOffice2019 = "Office 2019";
        public const string TypeOffice2016 = "Office 2016";
        public const string TypeMondo = "Mondo";

        /// <summary>Product types in the order the configuration window shows them.</summary>
        public static readonly string[] Types =
        {
            TypeMicrosoft365,
            TypeOffice2024,
            TypeOffice2021,
            TypeOffice2019,
            TypeOffice2016,
            TypeMondo
        };

        public static readonly List<ProductEntry> All = Build();

        /// <summary>Years that support the "single product" (individual SKU) mode.</summary>
        public static readonly string[] SingleYears = { "2024", "2021", "2019", "2016" };

        public static string TypeForYear(string year)
        {
            if (year == "2024") return TypeOffice2024;
            if (year == "2021") return TypeOffice2021;
            if (year == "2019") return TypeOffice2019;
            return TypeOffice2016;
        }

        private const string SinglePrefix = "__Single";

        public static string SingleId(string year, bool volume)
        {
            return SinglePrefix + year + (volume ? "Volume" : "Retail");
        }

        public static bool IsSingle(string id)
        {
            return !string.IsNullOrEmpty(id) &&
                id.StartsWith(SinglePrefix, StringComparison.OrdinalIgnoreCase);
        }

        public static string SingleYear(string id)
        {
            if (!IsSingle(id))
            {
                return null;
            }
            string value = id.Substring(SinglePrefix.Length);
            return value.Length >= 4 ? value.Substring(0, 4) : null;
        }

        public static bool IsSingleVolume(string id)
        {
            return IsSingle(id) && id.EndsWith("Volume", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Individual apps that Microsoft actually sells for the given year and
        /// flavor. Some apps (OneNote, Skype for Business) only exist in one
        /// flavor, so they are not offered everywhere.
        /// </summary>
        public static string[] SingleAppsFor(string year, bool volume)
        {
            List<string> apps = new List<string> { "Word", "Excel", "PowerPoint", "Outlook", "Access" };
            if (!string.Equals(year, "2024", StringComparison.Ordinal))
            {
                apps.Add("Publisher");
            }
            if (string.Equals(year, "2016", StringComparison.Ordinal))
            {
                apps.Add("OneNote");
            }
            else if (string.Equals(year, "2021", StringComparison.Ordinal) && !volume)
            {
                apps.Add("OneNote");
            }
            // 2024 has no retail Skype SKU; the other years have both flavors.
            if (!string.Equals(year, "2024", StringComparison.Ordinal) || volume)
            {
                apps.Add("Lync");
            }
            return apps.ToArray();
        }

        /// <summary>Maps a checked component to its individual C2R product ID.</summary>
        public static string SingleSku(string app, string year, bool volume)
        {
            string suffix = volume ? "Volume" : "Retail";
            string name = app ?? string.Empty;
            if (string.Equals(name, "Lync", StringComparison.OrdinalIgnoreCase))
            {
                name = "SkypeForBusiness";
            }

            string result = string.Equals(year, "2016", StringComparison.Ordinal)
                ? name + suffix
                : name + year + suffix;
            ProductEntry entry = Find(result);
            return entry != null ? entry.Id : result;
        }

        /// <summary>
        /// Recognizes legacy individual SKUs (e.g. Word2024Retail) so old INI
        /// files can be migrated to the single-product mode.
        /// </summary>
        public static bool TryParseLegacySingle(string id, out string year, out bool volume, out string app)
        {
            year = null;
            volume = false;
            app = null;
            if (string.IsNullOrWhiteSpace(id) || IsSingle(id))
            {
                return false;
            }

            string value = id.Trim();
            string lower = value.ToLowerInvariant();
            if (!lower.EndsWith("retail") && !lower.EndsWith("volume"))
            {
                return false;
            }
            volume = lower.EndsWith("volume");
            lower = lower.Substring(0, lower.Length - 6);

            string[] apps = { "powerpoint", "skypeforbusiness", "onenote", "outlook", "publisher", "excel", "access", "word" };
            string matched = null;
            foreach (string candidate in apps)
            {
                if (lower.StartsWith(candidate, StringComparison.Ordinal))
                {
                    matched = candidate;
                    break;
                }
            }
            if (matched == null)
            {
                return false;
            }

            string rest = lower.Substring(matched.Length);
            if (rest.Length == 4 && (rest == "2019" || rest == "2021" || rest == "2024"))
            {
                year = rest;
            }
            else if (rest.Length != 0)
            {
                return false;
            }
            else
            {
                year = "2016";
            }

            switch (matched)
            {
                case "powerpoint": app = "PowerPoint"; break;
                case "skypeforbusiness": app = "Lync"; break;
                case "onenote": app = "OneNote"; break;
                case "outlook": app = "Outlook"; break;
                case "publisher": app = "Publisher"; break;
                case "excel": app = "Excel"; break;
                case "access": app = "Access"; break;
                default: app = "Word"; break;
            }
            return true;
        }

        public static List<ProductEntry> ByType(string type)
        {
            List<ProductEntry> result = new List<ProductEntry>();
            foreach (ProductEntry entry in All)
            {
                if (string.Equals(entry.Category, type, StringComparison.OrdinalIgnoreCase))
                {
                    result.Add(entry);
                }
            }
            return result;
        }

        /// <summary>Product type of a known product ID, or null for custom IDs.</summary>
        public static string TypeOf(string id)
        {
            ProductEntry entry = Find(id);
            return entry == null ? null : entry.Category;
        }

        /// <summary>
        /// Year used for the "also install Visio / Project" shortcuts.
        /// Returns null when the product has no matching perpetual add-on
        /// (Microsoft 365 and Mondo already include them).
        /// </summary>
        public static string AddonYear(string productId)
        {
            if (string.IsNullOrWhiteSpace(productId))
            {
                return "2016";
            }

            string value = productId.Trim().ToLowerInvariant();
            if (value.StartsWith("o365") || value.StartsWith("mondo"))
            {
                return null;
            }
            if (IsSingle(productId))
            {
                return SingleYear(productId);
            }
            if (value.Contains("2024"))
            {
                return "2024";
            }
            if (value.Contains("2021"))
            {
                return "2021";
            }
            if (value.Contains("2019"))
            {
                return "2019";
            }
            return "2016";
        }

        public static ProductEntry Find(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return null;
            }
            foreach (ProductEntry entry in All)
            {
                if (string.Equals(entry.Id, id.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return null;
        }

        /// <summary>
        /// Components that the given product can actually install.
        /// Returns null for unknown products (caller keeps the full list).
        /// </summary>
        public static string[] AllowedApps(string productId)
        {
            ProductEntry entry = Find(productId);
            return entry == null ? null : entry.Apps;
        }

        private static string[] M365AppList()
        {
            return new[]
            {
                "Word", "Excel", "PowerPoint", "Outlook", "Access", "Publisher",
                "OneNote", "OneDrive", "Teams", "Lync", "Groove"
            };
        }

        /// <summary>
        /// Channel matching the SKU: only volume/LTSC products use the perpetual
        /// channels; retail and Microsoft 365 products are delivered on Current.
        /// </summary>
        public static string RecommendedChannel(string productId)
        {
            if (string.IsNullOrWhiteSpace(productId))
            {
                return "Current";
            }

            if (IsSingle(productId))
            {
                if (!IsSingleVolume(productId))
                {
                    return "Current";
                }
                string singleYear = SingleYear(productId);
                if (singleYear == "2024") return "PerpetualVL2024";
                if (singleYear == "2021") return "PerpetualVL2021";
                if (singleYear == "2019") return "PerpetualVL2019";
                return "Current";
            }

            string value = productId.Trim();
            if (!value.EndsWith("Volume", StringComparison.OrdinalIgnoreCase))
            {
                return "Current";
            }
            if (value.IndexOf("2024", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "PerpetualVL2024";
            }
            if (value.IndexOf("2021", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "PerpetualVL2021";
            }
            if (value.IndexOf("2019", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return "PerpetualVL2019";
            }
            // Office 2016 volume and Mondo have no perpetual channel of their own.
            return "Current";
        }

        internal static string[] AppsFor(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return null;
            }

            if (IsSingle(id))
            {
                return SingleAppsFor(SingleYear(id), IsSingleVolume(id));
            }

            string v = id.Trim().ToLowerInvariant();

            // Visio / Project / Skype for Business are standalone products.
            if (v.StartsWith("visio") || v.StartsWith("project") || v.StartsWith("skype"))
            {
                return new string[0];
            }

            string single = SingleApp(v);
            if (single != null)
            {
                return new[] { single };
            }

            // Microsoft 365 and Mondo include everything.
            if (v.StartsWith("o365") || v.StartsWith("mondo"))
            {
                List<string> apps = new List<string>(M365AppList());
                if (v.Contains("noteams"))
                {
                    apps.Remove("Teams");
                }
                return apps.ToArray();
            }

            bool is2024 = v.Contains("2024");
            bool is2021 = v.Contains("2021");
            bool volume = v.EndsWith("volume");

            // Consumer / home suites: no Access, no Publisher, no Skype.
            if (v.StartsWith("home") || v.StartsWith("personal"))
            {
                bool outlook = !v.StartsWith("homestudent") && !v.StartsWith("home2024");
                return BuildApps(false, false, outlook, false, false, false);
            }

            // Perpetual commercial suites.
            bool standard = v.StartsWith("standard");
            bool access = !standard;
            // Publisher is gone from 2024; Groove (OneDrive for Business) only
            // exists in 2021 and older packages; Teams ships with LTSC 2021.
            bool publisher = !is2024;
            bool groove = !is2024;
            bool lync = volume || !is2024;
            bool teams = volume && is2021;

            return BuildApps(access, publisher, true, teams, lync, groove);
        }

        /// <summary>
        /// "产品槽位"：同一槽位只能保留一个产品密钥。
        /// Office 套件共用一个槽位；Visio/Project 各一个；单个应用按 app 区分。
        /// </summary>
        public static string KeySlot(string productId)
        {
            if (string.IsNullOrWhiteSpace(productId))
            {
                return null;
            }
            ProductEntry entry = Find(productId);
            string value = (entry != null ? entry.Id : productId).Trim().ToLowerInvariant();
            if (value.StartsWith("visio"))
            {
                return "Visio";
            }
            if (value.StartsWith("project"))
            {
                return "Project";
            }
            if (value.StartsWith("skypeforbusiness") || value.StartsWith("lync"))
            {
                return "Skype for Business";
            }
            string single = SingleApp(value);
            if (single != null)
            {
                return single;
            }
            return "Office 套件";
        }

        private static string SingleApp(string v)
        {
            if (v.StartsWith("word")) return "Word";
            if (v.StartsWith("excel")) return "Excel";
            if (v.StartsWith("powerpoint")) return "PowerPoint";
            if (v.StartsWith("outlook")) return "Outlook";
            if (v.StartsWith("access")) return "Access";
            if (v.StartsWith("publisher")) return "Publisher";
            if (v.StartsWith("onenote")) return "OneNote";
            return null;
        }

        private static string[] BuildApps(
            bool access, bool publisher, bool outlook, bool teams, bool lync, bool groove)
        {
            List<string> apps = new List<string> { "Word", "Excel", "PowerPoint" };
            if (outlook) apps.Add("Outlook");
            if (access) apps.Add("Access");
            if (publisher) apps.Add("Publisher");
            apps.Add("OneNote");
            apps.Add("OneDrive");
            if (teams) apps.Add("Teams");
            if (lync) apps.Add("Lync");
            if (groove) apps.Add("Groove");
            return apps.ToArray();
        }

        /// <summary>Accepts "Name (ID)" or a bare ID.</summary>
        public static string ParseId(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return string.Empty;
            }
            string value = text.Trim();
            int open = value.LastIndexOf('(');
            int close = value.LastIndexOf(')');
            if (open >= 0 && close > open)
            {
                return value.Substring(open + 1, close - open - 1).Trim();
            }
            return value;
        }

        private static List<ProductEntry> Build()
        {
            List<ProductEntry> list = new List<ProductEntry>();

            Add(list, "Microsoft 365", "Microsoft 365 企业版", "O365ProPlusRetail");
            Add(list, "Microsoft 365", "Microsoft 365 企业版（不含 Teams）", "O365ProPlusEEANoTeamsRetail");
            Add(list, "Microsoft 365", "Microsoft 365 商业版", "O365BusinessRetail");
            Add(list, "Microsoft 365", "Microsoft 365 商业版（不含 Teams）", "O365BusinessEEANoTeamsRetail");
            Add(list, "Microsoft 365", "Microsoft 365 小型企业高级版", "O365SmallBusPremRetail");
            Add(list, "Microsoft 365", "Microsoft 365 家庭版", "O365HomePremRetail");
            Add(list, "Microsoft 365", "Microsoft 365 教育版", "O365EduCloudRetail");

            Add(list, "Office 2024", "Office 专业增强版 2024", "ProPlus2024Retail");
            Add(list, "Office 2024", "Office 专业版 2024", "Professional2024Retail");
            Add(list, "Office 2024", "Office 家庭版 2024", "Home2024Retail");
            Add(list, "Office 2024", "Office 小型企业版 2024", "HomeBusiness2024Retail");
            Add(list, "Office 2024", "Word 2024", "Word2024Retail");
            Add(list, "Office 2024", "Excel 2024", "Excel2024Retail");
            Add(list, "Office 2024", "PowerPoint 2024", "PowerPoint2024Retail");
            Add(list, "Office 2024", "Outlook 2024", "Outlook2024Retail");
            Add(list, "Office 2024", "Access 2024", "Access2024Retail");
            Add(list, "Office 2024", "OneNote（免费版）", "OneNoteFreeRetail");
            Add(list, "Office 2024", "Project Professional 2024", "ProjectPro2024Retail");
            Add(list, "Office 2024", "Project Standard 2024", "ProjectStd2024Retail");
            Add(list, "Office 2024", "Visio Professional 2024", "VisioPro2024Retail");
            Add(list, "Office 2024", "Visio Standard 2024", "VisioStd2024Retail");
            Add(list, "Office 2024", "Office LTSC 专业增强版 2024（批量）", "ProPlus2024Volume");
            Add(list, "Office 2024", "Office LTSC 标准版 2024（批量）", "Standard2024Volume");
            Add(list, "Office 2024", "Word 2024（批量）", "Word2024Volume");
            Add(list, "Office 2024", "Excel 2024（批量）", "Excel2024Volume");
            Add(list, "Office 2024", "PowerPoint 2024（批量）", "PowerPoint2024Volume");
            Add(list, "Office 2024", "Outlook 2024（批量）", "Outlook2024Volume");
            Add(list, "Office 2024", "Access 2024（批量）", "Access2024Volume");
            Add(list, "Office 2024", "OneNote 2024（批量）", "OneNote2024Volume");
            Add(list, "Office 2024", "Project Professional 2024（批量）", "ProjectPro2024Volume");
            Add(list, "Office 2024", "Project Standard 2024（批量）", "ProjectStd2024Volume");
            Add(list, "Office 2024", "Visio Professional 2024（批量）", "VisioPro2024Volume");
            Add(list, "Office 2024", "Visio Standard 2024（批量）", "VisioStd2024Volume");
            Add(list, "Office 2024", "Skype for Business 2024（批量）", "SkypeforBusiness2024Volume");
            AddSingle(list, "Office 2024", "2024", false);
            AddSingle(list, "Office 2024", "2024", true);

            Add(list, "Office 2021", "Office 专业增强版 2021", "ProPlus2021Retail");
            Add(list, "Office 2021", "Office 专业版 2021", "Professional2021Retail");
            Add(list, "Office 2021", "Office 个人版 2021", "Personal2021Retail");
            Add(list, "Office 2021", "Office 家庭与学生版 2021", "HomeStudent2021Retail");
            Add(list, "Office 2021", "Office 小型企业版 2021", "HomeBusiness2021Retail");
            Add(list, "Office 2021", "Word 2021", "Word2021Retail");
            Add(list, "Office 2021", "Excel 2021", "Excel2021Retail");
            Add(list, "Office 2021", "PowerPoint 2021", "PowerPoint2021Retail");
            Add(list, "Office 2021", "Outlook 2021", "Outlook2021Retail");
            Add(list, "Office 2021", "Access 2021", "Access2021Retail");
            Add(list, "Office 2021", "Publisher 2021", "Publisher2021Retail");
            Add(list, "Office 2021", "Project Professional 2021", "ProjectPro2021Retail");
            Add(list, "Office 2021", "Project Standard 2021", "ProjectStd2021Retail");
            Add(list, "Office 2021", "Visio Professional 2021", "VisioPro2021Retail");
            Add(list, "Office 2021", "Visio Standard 2021", "VisioStd2021Retail");
            Add(list, "Office 2021", "Office LTSC 专业增强版 2021（批量）", "ProPlus2021Volume");
            Add(list, "Office 2021", "Office LTSC 标准版 2021（批量）", "Standard2021Volume");
            Add(list, "Office 2021", "Office LTSC 专业增强版 2021（SPLA）", "ProPlusSPLA2021Volume");
            Add(list, "Office 2021", "Office LTSC 标准版 2021（SPLA）", "StandardSPLA2021Volume");
            Add(list, "Office 2021", "Word 2021（批量）", "Word2021Volume");
            Add(list, "Office 2021", "Excel 2021（批量）", "Excel2021Volume");
            Add(list, "Office 2021", "PowerPoint 2021（批量）", "PowerPoint2021Volume");
            Add(list, "Office 2021", "Outlook 2021（批量）", "Outlook2021Volume");
            Add(list, "Office 2021", "Access 2021（批量）", "Access2021Volume");
            Add(list, "Office 2021", "Publisher 2021（批量）", "Publisher2021Volume");
            Add(list, "Office 2021", "OneNote 2021（批量）", "OneNote2021Volume");
            Add(list, "Office 2021", "Project Professional 2021（批量）", "ProjectPro2021Volume");
            Add(list, "Office 2021", "Project Standard 2021（批量）", "ProjectStd2021Volume");
            Add(list, "Office 2021", "Visio Professional 2021（批量）", "VisioPro2021Volume");
            Add(list, "Office 2021", "Visio Standard 2021（批量）", "VisioStd2021Volume");
            Add(list, "Office 2021", "Skype for Business 2021（批量）", "SkypeforBusiness2021Volume");
            AddSingle(list, "Office 2021", "2021", false);
            AddSingle(list, "Office 2021", "2021", true);

            Add(list, "Office 2019", "Office 专业增强版 2019", "ProPlus2019Retail");
            Add(list, "Office 2019", "Office 标准版 2019", "Standard2019Retail");
            Add(list, "Office 2019", "Word 2019", "Word2019Retail");
            Add(list, "Office 2019", "Excel 2019", "Excel2019Retail");
            Add(list, "Office 2019", "PowerPoint 2019", "PowerPoint2019Retail");
            Add(list, "Office 2019", "Outlook 2019", "Outlook2019Retail");
            Add(list, "Office 2019", "Access 2019", "Access2019Retail");
            Add(list, "Office 2019", "Publisher 2019", "Publisher2019Retail");
            Add(list, "Office 2019", "Project Professional 2019", "ProjectPro2019Retail");
            Add(list, "Office 2019", "Project Standard 2019", "ProjectStd2019Retail");
            Add(list, "Office 2019", "Visio Professional 2019", "VisioPro2019Retail");
            Add(list, "Office 2019", "Visio Standard 2019", "VisioStd2019Retail");
            Add(list, "Office 2019", "Office 专业增强版 2019（批量）", "ProPlus2019Volume");
            Add(list, "Office 2019", "Office 标准版 2019（批量）", "Standard2019Volume");
            Add(list, "Office 2019", "Word 2019（批量）", "Word2019Volume");
            Add(list, "Office 2019", "Excel 2019（批量）", "Excel2019Volume");
            Add(list, "Office 2019", "PowerPoint 2019（批量）", "PowerPoint2019Volume");
            Add(list, "Office 2019", "Outlook 2019（批量）", "Outlook2019Volume");
            Add(list, "Office 2019", "Access 2019（批量）", "Access2019Volume");
            Add(list, "Office 2019", "Publisher 2019（批量）", "Publisher2019Volume");
            Add(list, "Office 2019", "Project Professional 2019（批量）", "ProjectPro2019Volume");
            Add(list, "Office 2019", "Project Standard 2019（批量）", "ProjectStd2019Volume");
            Add(list, "Office 2019", "Visio Professional 2019（批量）", "VisioPro2019Volume");
            Add(list, "Office 2019", "Visio Standard 2019（批量）", "VisioStd2019Volume");
            Add(list, "Office 2019", "Skype for Business 2019（批量）", "SkypeForBusiness2019Volume");
            AddSingle(list, "Office 2019", "2019", false);
            AddSingle(list, "Office 2019", "2019", true);

            Add(list, "Office 2016", "Office 专业增强版 2016（批量）", "ProPlusVolume");
            Add(list, "Office 2016", "Office 标准版 2016（批量）", "StandardVolume");
            Add(list, TypeMondo, "Office Mondo 2016（批量）", "MondoVolume");
            Add(list, "Office 2016", "Word 2016（批量）", "WordVolume");
            Add(list, "Office 2016", "Excel 2016（批量）", "ExcelVolume");
            Add(list, "Office 2016", "PowerPoint 2016（批量）", "PowerPointVolume");
            Add(list, "Office 2016", "Outlook 2016（批量）", "OutlookVolume");
            Add(list, "Office 2016", "Access 2016（批量）", "AccessVolume");
            Add(list, "Office 2016", "Publisher 2016（批量）", "PublisherVolume");
            Add(list, "Office 2016", "OneNote 2016（批量）", "OneNoteVolume");
            Add(list, "Office 2016", "Project Professional 2016（批量）", "ProjectProVolume");
            Add(list, "Office 2016", "Project Standard 2016（批量）", "ProjectStdVolume");
            Add(list, "Office 2016", "Visio Professional 2016（批量）", "VisioProVolume");
            Add(list, "Office 2016", "Visio Standard 2016（批量）", "VisioStdVolume");
            Add(list, "Office 2016", "Office 专业增强版 2016（零售）", "ProPlusRetail");
            Add(list, "Office 2016", "Office 专业版 2016（零售）", "ProfessionalRetail");
            Add(list, "Office 2016", "Office 家庭与学生版 2016（零售）", "HomeStudentRetail");
            Add(list, "Office 2016", "Office 家庭与企业版 2016（零售）", "HomeBusinessRetail");
            AddSingle(list, "Office 2016", "2016", false);
            AddSingle(list, "Office 2016", "2016", true);

            return list;
        }

        private static void Add(List<ProductEntry> list, string category, string name, string id)
        {
            list.Add(new ProductEntry(id, name, category));
        }

        private static void AddSingle(List<ProductEntry> list, string category, string year, bool volume)
        {
            string id = SingleId(year, volume);
            string name = "单个产品（" + (volume ? "VL" : "Retail") + "）";
            list.Add(new ProductEntry(id, name, category));
        }
    }
}
