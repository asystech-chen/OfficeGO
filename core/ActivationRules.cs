using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Pure rules for deciding whether KMS activation applies, and for reading
    /// OSPP output. Kept free of registry/process APIs so it can be unit-tested
    /// on Linux.
    /// </summary>
    public static class ActivationRules
    {
        // Office volume SKUs: ProPlus2024Volume, Standard2021Volume, ProPlusVolume (2016), ...
        private static readonly Regex LtscProductPattern = new Regex(
            @"^(ProPlus|Standard|Mondo|ProjectPro|ProjectStd|VisioPro|VisioStd|Word|Excel|PowerPoint|Outlook|Access|Publisher|OneNote)(SPLA)?(2019|2021|2024)?Volume$",
            RegexOptions.IgnoreCase);

        // Fallback: OSPP output like "Office21ProPlus2021VL_KMS_Client edition".
        private static readonly Regex LtscEditionPattern = new Regex(
            @"(2019|2021|2024)VL_(KMS|MAK)_Client",
            RegexOptions.IgnoreCase);

        public static bool IsLtsc(IEnumerable<string> productIds)
        {
            if (productIds == null)
            {
                return false;
            }
            foreach (string id in productIds)
            {
                string value = (id ?? string.Empty).Trim();
                if (value.Length == 0)
                {
                    continue;
                }
                if (LtscProductPattern.IsMatch(value))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>O365 SKUs are Microsoft 365 subscriptions, activated by account sign-in.</summary>
        public static bool IsSubscriptionProduct(string productId)
        {
            if (string.IsNullOrWhiteSpace(productId))
            {
                return false;
            }
            return productId.Trim().StartsWith("O365", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsSubscription(IEnumerable<string> productIds)
        {
            if (productIds == null)
            {
                return false;
            }
            foreach (string id in productIds)
            {
                if (IsSubscriptionProduct(id))
                {
                    return true;
                }
            }
            return false;
        }

        public static bool IsLtscEditionText(string osppOutput)
        {
            return !string.IsNullOrEmpty(osppOutput) && LtscEditionPattern.IsMatch(osppOutput);
        }

        public static bool IsLicensed(string osppOutput)
        {
            if (string.IsNullOrEmpty(osppOutput))
            {
                return false;
            }
            // OSPP prints "LICENSE STATUS:  ---LICENSED---" when activated.
            // "---UNLICENSED---" does not contain "---LICENSED---".
            // Mixed states (one product licensed, another not) count as not licensed.
            bool licensed = osppOutput.IndexOf("---LICENSED---", StringComparison.OrdinalIgnoreCase) >= 0;
            bool unlicensed = osppOutput.IndexOf("---UNLICENSED---", StringComparison.OrdinalIgnoreCase) >= 0;
            return licensed && !unlicensed;
        }

        /// <summary>
        /// Office product keys are 25 characters from the product-key
        /// alphabet, grouped five by five, with exactly one `N` marker.
        /// </summary>
        public static bool LooksLikeProductKey(string key)
        {
            string canonical;
            string digits;
            return ProductKeyFormat.Validate(key, out canonical, out digits) == null;
        }

        /// <summary>Never log a full product key; keep the last group only.</summary>
        public static string MaskKey(string key)
        {
            if (string.IsNullOrWhiteSpace(key))
            {
                return "(空)";
            }
            string value = key.Trim();
            if (value.Length <= 5)
            {
                return "*****";
            }
            string tail = value.Substring(value.Length - 5);
            return "*****-*****-*****-*****-" + tail;
        }

        /// <summary>Masks /inpkey:... inside an OSPP argument string.</summary>
        public static string MaskArguments(string arguments)
        {
            if (string.IsNullOrEmpty(arguments))
            {
                return arguments;
            }
            return Regex.Replace(arguments, @"(/inpkey:)([^\s]+)", delegate(Match match)
            {
                return match.Groups[1].Value + MaskKey(match.Groups[2].Value);
            }, RegexOptions.IgnoreCase);
        }

        public static List<string> SplitProductIds(string registryValue)
        {
            List<string> result = new List<string>();
            if (string.IsNullOrWhiteSpace(registryValue))
            {
                return result;
            }
            foreach (string part in registryValue.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string value = part.Trim();
                if (value.Length > 0)
                {
                    result.Add(value);
                }
            }
            return result;
        }
    }
}
