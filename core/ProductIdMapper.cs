using System;
using System.Text.RegularExpressions;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Maps the main Office product + channel generation to the matching
    /// Visio / Project SKU.
    /// </summary>
    public static class ProductIdMapper
    {
        private static readonly Regex YearPattern =
            new Regex(@"(2019|2021|2024)", RegexOptions.IgnoreCase);

        public static string Visio(string baseProduct, string edition)
        {
            return Build("Visio", baseProduct, edition);
        }

        public static string Project(string baseProduct, string edition)
        {
            return Build("Project", baseProduct, edition);
        }

        private static string Build(string family, string baseProduct, string edition)
        {
            string normalizedEdition = NormalizeEdition(edition);

            string product = baseProduct ?? string.Empty;
            bool isVolume = product.EndsWith("Volume", StringComparison.OrdinalIgnoreCase);
            Match match = YearPattern.Match(product);
            if (match.Success)
            {
                return family + normalizedEdition + match.Groups[1].Value + (isVolume ? "Volume" : "Retail");
            }

            return family + normalizedEdition + (isVolume ? "Volume" : "Retail");
        }

        /// <summary>Accepts Pro / Professional / Std / Standard (case-insensitive).</summary>
        public static string NormalizeEdition(string edition)
        {
            string value = (edition ?? string.Empty).Trim().ToLowerInvariant();
            switch (value)
            {
                case "pro":
                case "professional":
                    return "Pro";
                case "std":
                case "standard":
                    return "Std";
                default:
                    throw new ConfigException("版本只支持 Pro / Std: " + edition);
            }
        }
    }
}
