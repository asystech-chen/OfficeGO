using System;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace OfficeInstaller.Core
{
    /// <summary>Resolves the latest available C2R build for a channel.</summary>
    public static class C2RVersion
    {
        private static readonly Regex AvailableBuildPattern =
            new Regex("\"AvailableBuild\"\\s*:\\s*\"([^\"]+)\"", RegexOptions.IgnoreCase);

        public static string GetLatestBuild(string channelFfn, Logger log, int timeoutSeconds)
        {
            string url = C2RConstants.VersionApi + "?audienceFFN=" + channelFfn;

            using (HttpClient client = new HttpClient())
            {
                client.Timeout = TimeSpan.FromSeconds(timeoutSeconds <= 0 ? 30 : timeoutSeconds);
                TryEnableTls12();

                log.Debug("查询版本: " + url);
                string json = client.GetStringAsync(url).GetAwaiter().GetResult();
                Match match = AvailableBuildPattern.Match(json);
                if (!match.Success)
                {
                    throw new InstallerException("版本接口响应中未找到 AvailableBuild");
                }

                string build = match.Groups[1].Value;
                if (!Regex.IsMatch(build, @"^\d+\.\d+\.\d+\.\d+$"))
                {
                    throw new InstallerException("版本接口返回了非法版本号: " + build);
                }

                log.Info("在线最新版本 (" + channelFfn + "): " + build);
                return build;
            }
        }

        internal static void TryEnableTls12()
        {
            try
            {
                System.Net.ServicePointManager.SecurityProtocol |=
                    System.Net.SecurityProtocolType.Tls12;

                // .NET Framework defaults to 2 connections per host. With that
                // limit the segmented downloader would serialize its 8 ranges.
                System.Net.ServicePointManager.DefaultConnectionLimit = 32;
                System.Net.ServicePointManager.Expect100Continue = false;
                System.Net.ServicePointManager.UseNagleAlgorithm = false;
            }
            catch
            {
                // Older frameworks may not expose Tls12; HttpClient defaults are fine.
            }
        }
    }

    public sealed class InstallerException : Exception
    {
        public InstallerException(string message) : base(message) { }
    }
}
