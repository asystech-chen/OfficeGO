using System;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;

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
            TryEnableTls12();
            log.Debug("查询版本: " + url);

            HttpWebRequest request = (HttpWebRequest)WebRequest.Create(url);
            request.Method = "GET";
            request.UserAgent = C2RConstants.UserAgent;
            request.Timeout = Math.Max(1, timeoutSeconds <= 0 ? 30 : timeoutSeconds) * 1000;
            request.ReadWriteTimeout = 30000;

            string json;
            using (HttpWebResponse response = (HttpWebResponse)request.GetResponse())
            using (StreamReader reader = new StreamReader(response.GetResponseStream()))
            {
                json = reader.ReadToEnd();
            }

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
                // Older frameworks may not expose Tls12.
            }
        }
    }

    public sealed class InstallerException : Exception
    {
        public InstallerException(string message) : base(message) { }
        public InstallerException(string message, Exception inner) : base(message, inner) { }
    }
}
