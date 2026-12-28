using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using Microsoft.Win32;
using OfficeInstaller.Core;

namespace OfficeInstaller
{
    /// <summary>
    /// Optional post-install activation. Volume/LTSC SKUs use OSPP KMS or MAK;
    /// retail SKUs may install a user-supplied retail key. Microsoft 365
    /// subscriptions are account-bound and are not activated here.
    /// </summary>
    internal static class Activation
    {
        private const string Office16 = "Office16";

        /// <summary>Returns true when licensed or skipped; false when activation failed.</summary>
        public static bool TryActivate(InstallConfig cfg, Logger log)
        {
            if (!cfg.KmsEnabled)
            {
                log.Debug("激活未启用");
                return true;
            }

            string ospp = FindOspp(log);
            if (ospp == null)
            {
                log.Warn("未找到 OSPP.VBS，跳过激活");
                return true;
            }

            string status = RunOspp(ospp, "/dstatus", log);
            List<string> productIds = ReadProductIds(log);

            if (ActivationRules.IsLicensed(status))
            {
                log.Info("Office 已处于已授权状态，无需激活");
                return true;
            }

            bool isVolume = ActivationRules.IsLtsc(productIds)
                || (productIds.Count == 0 && ActivationRules.IsLtscEditionText(status));

            List<string> keys = cfg.EffectiveActivationKeys();
            bool hasKey = keys.Count > 0;
            bool hasHost = !string.IsNullOrWhiteSpace(cfg.KmsHost);

            if (!isVolume)
            {
                return TryActivateRetail(cfg, ospp, productIds, keys, hasKey, log);
            }

            if (!hasKey && !hasHost)
            {
                log.Warn("检测到 LTSC/批量版，但未配置 KmsHost 或产品密钥，跳过激活");
                return true;
            }

            foreach (string key in keys)
            {
                log.Info("安装产品密钥: " + ActivationRules.MaskKey(key));
                RunOspp(ospp, "/inpkey:" + key, log);
            }

            if (hasHost)
            {
                log.Info("使用 KMS 主机: " + cfg.KmsHost.Trim() + ":" + cfg.KmsPort);
                RunOspp(ospp, "/sethst:" + cfg.KmsHost.Trim(), log);
                if (cfg.KmsPort != 1688)
                {
                    RunOspp(ospp, "/setacctskmsport:" + cfg.KmsPort, log);
                }
            }
            else
            {
                log.Info("未配置 KMS 主机，按 MAK 联网激活");
            }

            string actOutput = RunOspp(ospp, "/act", log);
            string after = RunOspp(ospp, "/dstatus", log);

            if (ActivationRules.IsLicensed(after))
            {
                log.Info(hasHost ? "KMS 激活成功" : "MAK 激活成功");
                return true;
            }

            log.Warn("激活未成功。OSPP 输出片段: " + Excerpt(actOutput));
            log.Warn(hasHost
                ? "请确认 KMS 主机可达、端口正确，且已安装与版本匹配的 GVLK/密钥"
                : "请确认网络可达，且该 MAK 密钥仍有效、未超过激活次数");
            return false;
        }

        /// <summary>
        /// Retail editions are activated with the key that came with the license.
        /// Account-bound / subscription licenses must be redeemed by signing in.
        /// </summary>
        private static bool TryActivateRetail(
            InstallConfig cfg, string ospp, List<string> productIds, List<string> keys, bool hasKey, Logger log)
        {
            if (!hasKey)
            {
                log.Info("非批量版且未提供产品密钥，跳过激活（Microsoft 365 订阅请登录账户）");
                return true;
            }

            if (ActivationRules.IsSubscription(productIds) ||
                ActivationRules.IsSubscriptionProduct(cfg.Product))
            {
                log.Warn("Microsoft 365 订阅版不通过产品密钥激活，请登录 Microsoft 账户");
                return true;
            }

            bool applied = false;
            foreach (string key in keys)
            {
                if (!ActivationRules.LooksLikeProductKey(key))
                {
                    log.Warn("产品密钥格式不正确（应为 25 位，5 组）：" + ActivationRules.MaskKey(key));
                    continue;
                }

                log.Info("安装零售产品密钥: " + ActivationRules.MaskKey(key));
                RunOspp(ospp, "/inpkey:" + key, log);
                applied = true;
            }
            if (!applied)
            {
                return true;
            }

            string actOutput = RunOspp(ospp, "/act", log);
            string after = RunOspp(ospp, "/dstatus", log);

            if (ActivationRules.IsLicensed(after))
            {
                log.Info("零售密钥激活成功");
                return true;
            }

            log.Warn("零售密钥激活未成功。若该密钥绑定 Microsoft 账户，请在 Office 中登录账户完成激活");
            log.Warn("OSPP 输出片段: " + Excerpt(actOutput));
            return false;
        }

        private static string FindOspp(Logger log)
        {
            string installPath = ReadRegistryString(
                @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration", "InstallPath");

            List<string> candidates = new List<string>();
            if (!string.IsNullOrEmpty(installPath))
            {
                candidates.Add(Path.Combine(installPath.TrimEnd('\\'), Office16, "OSPP.VBS"));
            }

            string pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            string pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            candidates.Add(Path.Combine(pf, "Microsoft Office", "root", Office16, "OSPP.VBS"));
            if (!string.IsNullOrEmpty(pf86))
            {
                candidates.Add(Path.Combine(pf86, "Microsoft Office", "root", Office16, "OSPP.VBS"));
            }

            foreach (string candidate in candidates)
            {
                try
                {
                    if (File.Exists(candidate))
                    {
                        log.Debug("OSPP: " + candidate);
                        return candidate;
                    }
                }
                catch
                {
                    // Ignore unreadable candidates.
                }
            }
            return null;
        }

        private static List<string> ReadProductIds(Logger log)
        {
            string value = ReadRegistryString(
                @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration", "ProductReleaseIds");
            List<string> ids = ActivationRules.SplitProductIds(value);
            if (ids.Count > 0)
            {
                log.Debug("ProductReleaseIds: " + string.Join(",", ids.ToArray()));
            }
            return ids;
        }

        private static string ReadRegistryString(string subKey, string name)
        {
            foreach (RegistryView view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    using (RegistryKey key = baseKey.OpenSubKey(subKey))
                    {
                        if (key != null)
                        {
                            object value = key.GetValue(name);
                            if (value != null)
                            {
                                string text = value.ToString();
                                if (!string.IsNullOrWhiteSpace(text))
                                {
                                    return text;
                                }
                            }
                        }
                    }
                }
                catch
                {
                    // Try the next view.
                }
            }
            return null;
        }

        private static string RunOspp(string osppPath, string arguments, Logger log)
        {
            try
            {
                string cscript = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.System), "cscript.exe");

                ProcessStartInfo info = new ProcessStartInfo();
                info.FileName = cscript;
                info.Arguments = "//nologo \"" + osppPath + "\" " + arguments;
                info.UseShellExecute = false;
                info.CreateNoWindow = true;
                info.RedirectStandardOutput = true;
                info.RedirectStandardError = true;

                using (Process process = Process.Start(info))
                {
                    if (process == null)
                    {
                        return string.Empty;
                    }

                    ProcessTracker.Register(process);
                    Task<string> stdout = process.StandardOutput.ReadToEndAsync();
                    Task<string> stderr = process.StandardError.ReadToEndAsync();

                    if (!process.WaitForExit(180000))
                    {
                        try { process.Kill(); } catch { }
                        log.Warn("OSPP 执行超时: " + ActivationRules.MaskArguments(arguments));
                        return string.Empty;
                    }

                    string output = stdout.GetAwaiter().GetResult() + stderr.GetAwaiter().GetResult();
                    ProcessTracker.Unregister(process);
                    log.Debug("OSPP " + ActivationRules.MaskArguments(arguments) + " => " + Excerpt(output));
                    return output;
                }
            }
            catch (Exception ex)
            {
                log.Warn("OSPP 执行失败 (" + ActivationRules.MaskArguments(arguments) + "): " + ex.Message);
                return string.Empty;
            }
        }

        private static string Excerpt(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "(空)";
            }
            string normalized = text.Replace("\r", " ").Replace("\n", " ").Trim();
            return normalized.Length <= 400 ? normalized : normalized.Substring(0, 400) + "...";
        }
    }
}
