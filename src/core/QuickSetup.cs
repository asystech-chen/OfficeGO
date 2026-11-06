using System;
using System.Collections.Generic;
using System.Security.Cryptography;
using System.Text;

namespace OfficeInstaller.Core
{
    /// <summary>Result of trying to recognize a product key without any network access.</summary>
    public enum KeyLookupStatus
    {
        InvalidFormat,
        Unknown,
        Recognized
    }

    public sealed class KeyLookupResult
    {
        public KeyLookupStatus Status;
        public string ProductId;
        public string ProductName;
        public string Channel;
        public bool IsVolume;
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
        /// Public KMS client keys (GVLK) hashed with SHA-256. The project does
        /// not embed product keys; hashes are enough to recognize a key the
        /// user already owns and avoids shipping key material.
        /// </summary>
        private static readonly Dictionary<string, string> KnownKeyHashes =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "58ba1749e639cdac0bbe69cd7f9dae69722087cb8f13dc0d7a71a35c10312f3c", "ProPlusVolume" },
                { "0388dbf62aded45f6c150a70060b0091d0edea960613ecd33c415bc6d077d7da", "StandardVolume" },
                { "d3b808091e180999847195e1651915410cfdde125a9977f02cb0c9a54d5b7858", "MondoVolume" },

                { "b703ac5030b711ae2227d16f4d242973bd8c918a4ac47e715fd527f53900a679", "ProPlus2019Volume" },
                { "47d6c085dd3b974c463f9a0c9f7f1f9cf61140dcddbd446bebfbf495b0c1baf0", "Standard2019Volume" },
                { "c4fa99e58dce2d714cee154ceb54d022eeb04a6009349236c4d506a5aa28e90f", "Access2019Volume" },
                { "0d9e7294bdf513f3abf695ee33bfdf5c4264160c6a44385fee5ab5d202749afa", "Excel2019Volume" },
                { "1ff2280eb3de4d688561e161cb4ab1f26c524b0e62719c69b83e184ece850266", "Outlook2019Volume" },
                { "a4f7bfaa29a705687248adad81badbba5eb882cef0cd7d01cf2cbbd0ea8ce9ba", "PowerPoint2019Volume" },
                { "07f96ec729aa04830db77f3675d33343a0f871df5917f49709a72fa1a7b3119a", "Publisher2019Volume" },
                { "16d97fe0772cd04524b9cd24bcd300ac310c9293a949e66e2d799dc5527eafb3", "SkypeForBusiness2019Volume" },
                { "720debcbebab3cdcc274443e116471428b5fa119d7e092a1a6880693ceb618d1", "Word2019Volume" },
                { "50edb2fa033dc4f1a810bda1ce72427c36880e6d66f859822c6acb37c29cab8f", "ProjectPro2019Volume" },
                { "0e87c30e83cd972d6affd53e4ed82744c2836315cf4bf53c0bc4c3c469e4e750", "ProjectStd2019Volume" },
                { "1e3960c603f408290e4c2b600eab2488e21b0556d01b57bf8a15f6a1aa839f35", "VisioPro2019Volume" },
                { "13b6d604b11953de132ffbbe70ca7abed9d3732ce0f2f2664b38cad809efaeef", "VisioStd2019Volume" },

                { "78d27d261ee6ff075fce294ad19853bde09083ba118f6a37e364a98c7d60435c", "ProPlus2021Volume" },
                { "1a46ec9446c429c8f88e74ad5873ee0551733e4382baa016ad13d5ab6a30c79d", "Standard2021Volume" },
                { "ca63c754ccd526ae65dc35e8f7947bb8e2248ad3cf9ccf2b5b20b4da16dd9fa7", "Access2021Volume" },
                { "01fa9b34b9d1e2f5fe491489146364ecab1b7323238dff95874c6d6a86764838", "Excel2021Volume" },
                { "9105fae8ed119298e37fdcf69406dfbe5c52990f5ecc8930dc25777a3e4ad9ad", "Outlook2021Volume" },
                { "bef51206dce2b71d5845d5a65b0ae0b137d9d8cba2dcba3b0968dfd974433c32", "PowerPoint2021Volume" },
                { "bccb51de4215762c718bc9c9767fe91da59df3faee67e43fe13d17174f8b2d43", "Publisher2021Volume" },
                { "ed3c3037a3d52993e71999532b62fedbce1c8b032a807e04d1cc05f0eef30be9", "SkypeForBusiness2021Volume" },
                { "4f66485be42b43b514face40089b2f72b7373dce54f730157347c4861557aa00", "Word2021Volume" },
                { "2b4337fa4594042913e8e53fdbfbadf9a70f62894585be6d41be320381e86609", "ProjectPro2021Volume" },
                { "ecd95d0fd4f38681f1d87dd7b693a5d53e40a073e6c2b8828ff88e8285b23051", "ProjectStd2021Volume" },
                { "2c0d93aa19132884dfb4082a7d76960e5111c305223d63089c574850941b28cc", "VisioPro2021Volume" },
                { "8ae89c35f8bd18c1967630be36d5f2b05824ca3195eae070c0a775a6d405d72b", "VisioStd2021Volume" },

                { "d0a13ac62dc0f01254cd367291fc9a35eef2820fb3b2fd9817015da28eb26f35", "ProPlus2024Volume" },
                { "a56dcd17bf7ed5e59fb5911e62db8ef7af6bdcd8c863ac36e17e35048b57db4c", "Standard2024Volume" },
                { "18aa7eec55472e6bffb76afbc13d9b0e1293770ece061e2223cd95f3762f88f6", "Access2024Volume" },
                { "70102932deda67cf1ebe9f3ccc1f8f3a3150322c34538058c8097cb4e7d6b102", "Excel2024Volume" },
                { "b0982f17b02adfbb64dfcbbb63f0fa3eee12ef62816379f7cc9b48d8c517d087", "Outlook2024Volume" },
                { "e355a0b0d2b7d8171a398022f274adedbf5c168bb12510da371157d3dba04d07", "PowerPoint2024Volume" },
                { "5b6f3c7a381d49052235ad91993b3a86ef4bfe8f25b5b9f4631ccc1ce8b0f469", "SkypeForBusiness2024Volume" },
                { "154cdc770c3802be446435174440ecc251516ec5077bc59c769174b69be5cdd3", "Word2024Volume" },
                { "779c1557fb71a73c86e3edb9303ec36e74e73bc7fbc893a4b490a4d6ec890529", "ProjectPro2024Volume" },
                { "778cefc0d01469ba5c8b442ae8f7e4290ef8316f615940e4dba9481c3b84c7b4", "ProjectStd2024Volume" },
                { "d3f3f17ffc6d4b2b8cf0275b692d51d6c94a3b66b4cd48527eabdf5994bf4fe0", "VisioPro2024Volume" },
                { "d68aac165f556377404f9bb8786973ae91f927986124e9d6388268f83e2d4805", "VisioStd2024Volume" }
            };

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

        /// <summary>
        /// Recognizes product keys that can be resolved offline. Only public
        /// KMS client keys are knowable; retail and MAK keys are unique and
        /// cannot be mapped to a product without contacting Microsoft.
        /// </summary>
        public static KeyLookupResult MatchKey(string key)
        {
            KeyLookupResult result = new KeyLookupResult();
            if (!ActivationRules.LooksLikeProductKey(key))
            {
                result.Status = KeyLookupStatus.InvalidFormat;
                return result;
            }

            string productId;
            if (!KnownKeyHashes.TryGetValue(HashKey(key), out productId))
            {
                result.Status = KeyLookupStatus.Unknown;
                return result;
            }

            ProductEntry entry = ProductCatalog.Find(productId);
            result.Status = KeyLookupStatus.Recognized;
            result.ProductId = entry != null ? entry.Id : productId;
            result.ProductName = entry != null ? entry.Name : productId;
            result.Channel = ProductCatalog.RecommendedChannel(result.ProductId);
            result.IsVolume = result.ProductId.EndsWith("Volume", StringComparison.OrdinalIgnoreCase);
            return result;
        }

        private static string HashKey(string key)
        {
            string normalized = (key ?? string.Empty)
                .Replace("-", string.Empty)
                .Replace(" ", string.Empty)
                .Trim()
                .ToUpperInvariant();

            byte[] bytes;
            using (SHA256 sha = SHA256.Create())
            {
                bytes = sha.ComputeHash(Encoding.ASCII.GetBytes(normalized));
            }

            StringBuilder text = new StringBuilder(bytes.Length * 2);
            foreach (byte value in bytes)
            {
                text.Append(value.ToString("x2"));
            }
            return text.ToString();
        }
    }
}
