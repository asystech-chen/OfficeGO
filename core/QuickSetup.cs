using System;
using System.Collections.Generic;
using System.Text;

namespace OfficeInstaller.Core
{
    /// <summary>Result of trying to recognize a product key without any network access.</summary>
    public enum KeyLookupStatus
    {
        InvalidFormat,
        Unknown,
        Recognized,
        WindowsKey
    }

    public sealed class KeyLookupResult
    {
        public KeyLookupStatus Status;
        public string ProductId;
        public string ProductName;
        public string Channel;
        public bool IsVolume;
        public string KeyType;
        public string PartNumber;
        public string Description;
        public string Message;
        /// <summary>Key is redeemed/bound to an account; OSPP must not use it.</summary>
        public bool AccountBound;
    }

    /// <summary>Product preset for the "three core apps" quick button.</summary>
    public sealed class QuickPreset
    {
        public string Type;
        public string Product;
        public string Channel;
        public List<string> ExcludedApps;
    }

    /// <summary>
    /// One-click presets used by the configuration window. Kept free of
    /// WinForms so the rules can be unit-tested on Linux.
    /// </summary>
    public static class QuickSetup
    {
        /// <summary>The three apps a non-technical user usually wants.</summary>
        public static readonly string[] ThreeApps = { "Word", "Excel", "PowerPoint" };

        /// <summary>Latest consumer suite with the three core apps (Windows 10/11).</summary>
        public const string ThreeAppProduct = "Home2024Retail";

        /// <summary>Fallback for Windows 7, which cannot install the 2024 package.</summary>
        public const string ThreeAppProductWin7 = "HomeStudentRetail";

        /// <summary>
        /// Preset for a user who only wants Word, Excel and PowerPoint.
        /// Windows 7 cannot install the 2024 package, so it falls back to the
        /// 2016 Home &amp; Student retail product.
        /// </summary>
        public static QuickPreset ThreeAppSuite(string platform)
        {
            string normalized = PlatformCatalog.NormalizePlatform(platform);
            string product = normalized == PlatformCatalog.PlatformWin7
                ? ThreeAppProductWin7
                : ThreeAppProduct;

            ProductEntry entry = ProductCatalog.Find(product);
            QuickPreset preset = new QuickPreset();
            preset.Product = product;
            preset.Type = entry != null ? entry.Category : ProductCatalog.TypeOffice2024;
            preset.Channel = "Current";
            preset.ExcludedApps = ExcludedAppsForThree(product);
            return preset;
        }

        /// <summary>All components of the product except the three core apps.</summary>
        public static List<string> ExcludedAppsForThree(string productId)
        {
            List<string> excluded = new List<string>();
            string[] apps = ProductCatalog.AllowedApps(productId);
            if (apps == null)
            {
                return excluded;
            }

            HashSet<string> keep = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string app in ThreeApps)
            {
                keep.Add(app);
            }

            foreach (string app in apps)
            {
                if (!keep.Contains(app))
                {
                    excluded.Add(app);
                }
            }
            return excluded;
        }

        /// <summary>已识别密钥对应的产品槽位；未识别返回 null。</summary>
        public static string SlotForKey(string key)
        {
            KeyLookupResult match = MatchKey(key);
            if (match.Status != KeyLookupStatus.Recognized)
            {
                return null;
            }
            return ProductCatalog.KeySlot(match.ProductId);
        }

        /// <summary>
        /// Recognizes a product key offline. Office 2013+ and Windows 8+ keys
        /// carry their SKU group id inside the key, so retail, MAK, GVLK and
        /// OEM keys can all be resolved without contacting Microsoft.
        /// </summary>
        public static KeyLookupResult MatchKey(string key)
        {
            KeyLookupResult result = new KeyLookupResult();

            string canonical;
            string digits;
            string formatError = ProductKeyFormat.Validate(key, out canonical, out digits);
            if (formatError != null)
            {
                result.Status = KeyLookupStatus.InvalidFormat;
                result.Message = formatError;
                return result;
            }

            DecodedProductKey decoded;
            if (!KeyDecoder.TryDecode(canonical, out decoded))
            {
                result.Status = KeyLookupStatus.InvalidFormat;
                result.Message = "无法解析该密钥，请检查是否输入正确。";
                return result;
            }
            if (!decoded.ChecksumValid)
            {
                result.Status = KeyLookupStatus.InvalidFormat;
                result.Message = "密钥校验位不正确，可能有个字符输错了。";
                return result;
            }

            BindingKeyInfo binding;
            if (KnownBindingKeys.TryGet(decoded.Group, out binding))
            {
                ProductEntry bound = ProductCatalog.Find(binding.ProductId);
                if (bound != null)
                {
                    result.Status = KeyLookupStatus.Recognized;
                    result.ProductId = bound.Id;
                    result.ProductName = bound.Name;
                    result.Channel = ProductCatalog.RecommendedChannel(bound.Id);
                    result.IsVolume = false;
                    result.AccountBound = true;
                    result.KeyType = "Retail:Binding";
                    result.Description = binding.ProductName;
                    result.Message = binding.Note;
                    return result;
                }
            }

            KeyEntryInfo info;
            if (!KeyDatabase.TryResolve(decoded, out info))
            {
                result.Status = KeyLookupStatus.Unknown;
                result.Message = "格式和校验位都正确，但不在已收录的产品表中。\r\n" +
                                 "这类密钥可能是兑换型/订阅型（需在 setup.office.com 或 Microsoft 账户中兑换），也可能是较新的 SKU。";
                return result;
            }

            result.KeyType = info.KeyType;
            result.PartNumber = info.PartNumber;
            result.Description = info.Description;
            result.ProductName = info.Description;

            if (info.Family == KeyFamily.Windows)
            {
                result.Status = KeyLookupStatus.WindowsKey;
                result.Message = "这是 Windows 密钥（" + info.Description + "），不是 Office 密钥。";
                return result;
            }

            string productId = MapEditionToProduct(info.Edition);
            ProductEntry entry = productId == null ? null : ProductCatalog.Find(productId);
            if (entry == null)
            {
                result.Status = KeyLookupStatus.Unknown;
                result.Message = "识别到 " + info.Description + "，但该产品不在当前目录中，请手动选择。";
                return result;
            }

            result.Status = KeyLookupStatus.Recognized;
            result.ProductId = entry.Id;
            result.ProductName = entry.Name;
            result.Channel = ProductCatalog.RecommendedChannel(entry.Id);
            result.IsVolume = entry.Id.EndsWith("Volume", StringComparison.OrdinalIgnoreCase);
            result.AccountBound = RequiresAccount(info.Eula);
            if (result.AccountBound)
            {
                result.Message = "该密钥是兑换/绑定型（" + info.Description + "）。" +
                                 "请到 setup.office.com 兑换并绑定 Microsoft 账户。" +
                                 "仍可继续安装所选产品，安装后登录该账户即可激活；本工具不会把密钥写入 OSPP。";
            }
            return result;
        }

        /// <summary>
        /// Only perpetual and volume keys can be installed with OSPP. PIN,
        /// subscription, trial, free and grace keys must be redeemed or are
        /// not sellable at all.
        /// </summary>
        private static bool RequiresAccount(string eula)
        {
            string value = (eula ?? string.Empty).Trim().ToLowerInvariant();
            if (value.Length == 0)
            {
                return false;
            }
            return value != "ltperp" && value != "ltmak" && value != "ltkms";
        }

        /// <summary>
        /// Maps a pkeyconfig `EditionId` onto our catalog id. Grace-period
        /// editions share the same product; OEM keys keep their retail
        /// edition name.
        /// </summary>
        private static string MapEditionToProduct(string edition)
        {
            if (string.IsNullOrWhiteSpace(edition))
            {
                return null;
            }
            string value = edition.Trim();
            if (ProductCatalog.Find(value) != null)
            {
                return value;
            }
            const string grace = "_Grace";
            if (value.EndsWith(grace, StringComparison.OrdinalIgnoreCase))
            {
                string baseEdition = value.Substring(0, value.Length - grace.Length);
                if (ProductCatalog.Find(baseEdition) != null)
                {
                    return baseEdition;
                }
            }
            return null;
        }
    }
}
