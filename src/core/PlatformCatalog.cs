using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeInstaller.Core
{
    /// <summary>Windows generation the user is preparing the source package for.</summary>
    public enum WindowsPlatform
    {
        Win10Or11 = 0,
        Win7 = 1
    }

    /// <summary>
    /// Platform / architecture detection and the platform-to-product matrix.
    /// Windows 7 support is limited to the builds Microsoft still publishes for
    /// that OS (frozen since January 2023).
    /// </summary>
    public static class PlatformCatalog
    {
        public const string PlatformWin10Or11 = "Win10Or11";
        public const string PlatformWin7 = "Win7";

        /// <summary>Last build offered for Windows 7 on the Current channel.</summary>
        public const string Win7FrozenBuild = "16.0.12527.22286";

        /// <summary>Date the Windows 7 build above was published by Microsoft.</summary>
        public const string Win7FrozenBuildDate = "2023-01-10";

        /// <summary>Date this snapshot table was captured from C2RReleaseData.</summary>
        public const string SnapshotDate = "2026-11-05";

        /// <summary>
        /// Latest builds per channel FFN at SnapshotDate. Used when the machine
        /// is offline and the live version query fails.
        /// </summary>
        private static readonly Dictionary<string, string> SnapshotBuilds =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "492350f6-3a01-4f97-b9c0-c7c6ddf67d60", "16.0.20527.20150" }, // Current
                { "55336b82-a18d-4dd6-b5f6-9e5095c314a6", "16.0.20430.20180" }, // MonthlyEnterprise
                { "7ffbc6bf-bc32-4f92-8982-f9dd17fd3114", "16.0.20430.20178" }, // SemiAnnual
                { "b8f9b850-328d-4355-9145-c59439a0c4cf", "16.0.19725.20674" }, // SemiAnnualPreview
                { "64256afe-f5d9-4f86-8936-8840a6a4f5be", "16.0.20625.20034" }, // MonthlyPreview
                { "5440fd1f-7ecb-4221-8110-145efaa6372f", "16.0.20625.20032" }, // Beta
                { "7983bac0-e531-40cf-be00-fd24fe66619c", "16.0.17932.21056" }, // PerpetualVL2024
                { "5030841d-c919-4594-8d2d-84ae4f96e58e", "16.0.14334.20974" }, // PerpetualVL2021
                { "f2e724c1-748f-4b47-8fb8-8e0d210e9208", "16.0.10417.20228" }  // PerpetualVL2019
            };

        public static string KnownLatestBuild(string channelFfn)
        {
            string build;
            if (!string.IsNullOrEmpty(channelFfn) &&
                SnapshotBuilds.TryGetValue(channelFfn, out build))
            {
                return build;
            }
            return string.Empty;
        }

        public static WindowsPlatform ClassifyVersion(uint major, uint minor)
        {
            return major == 6 && minor == 1 ? WindowsPlatform.Win7 : WindowsPlatform.Win10Or11;
        }

        public static WindowsPlatform DetectWindows()
        {
            uint major;
            uint minor;
            if (TryGetWindowsVersion(out major, out minor))
            {
                return ClassifyVersion(major, minor);
            }

            // Fallback: without an application manifest Environment.OSVersion
            // reports 6.2 on Windows 10+, so this only helps on old systems.
            Version version = Environment.OSVersion.Version;
            return ClassifyVersion((uint)version.Major, (uint)version.Minor);
        }

        public static string DetectedPlatformName()
        {
            return DetectWindows() == WindowsPlatform.Win7 ? PlatformWin7 : PlatformWin10Or11;
        }

        public static string NormalizePlatform(string value)
        {
            if (string.Equals(value, PlatformWin7, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(value, "Windows 7", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(value, "win7", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(value, "6.1", StringComparison.OrdinalIgnoreCase))
            {
                return PlatformWin7;
            }
            return PlatformWin10Or11;
        }

        public static string[] AvailableTypes(string platform)
        {
            if (NormalizePlatform(platform) == PlatformWin7)
            {
                return new[]
                {
                    ProductCatalog.TypeMicrosoft365,
                    ProductCatalog.TypeOffice2016,
                    ProductCatalog.TypeMondo
                };
            }
            return (string[])ProductCatalog.Types.Clone();
        }

        public static bool SupportsType(string platform, string type)
        {
            foreach (string item in AvailableTypes(platform))
            {
                if (string.Equals(item, type, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>Architecture that matches the current machine.</summary>
        public static string DetectArch()
        {
            string raw = Environment.GetEnvironmentVariable("PROCESSOR_ARCHITEW6432");
            if (string.IsNullOrEmpty(raw))
            {
                raw = Environment.GetEnvironmentVariable("PROCESSOR_ARCHITECTURE");
            }
            string arch = NormalizeArch(raw);
            if (!string.IsNullOrEmpty(arch))
            {
                return arch;
            }

            return Environment.Is64BitOperatingSystem ? "x64" : "x86";
        }

        public static string NormalizeArch(string value)
        {
            string arch = (value ?? string.Empty).Trim().ToLowerInvariant();
            switch (arch)
            {
                case "amd64":
                case "x86_64":
                case "x64":
                    return "x64";
                case "x86":
                case "i386":
                case "i686":
                    return "x86";
                case "arm64":
                case "aarch64":
                    return "arm64";
                default:
                    return string.Empty;
            }
        }

        public static string DescribePlatform()
        {
            uint major;
            uint minor;
            uint build;
            if (!TryGetWindowsVersion(out major, out minor, out build))
            {
                return DetectWindows() == WindowsPlatform.Win7 ? "Windows 7" : "Windows 10 / 11";
            }

            string name = ClassifyVersion(major, minor) == WindowsPlatform.Win7
                ? "Windows 7"
                : (major >= 10 ? "Windows 10 / 11" : "Windows " + major + "." + minor);
            return name + " (" + major + "." + minor + "." + build + ")";
        }

        private static bool TryGetWindowsVersion(out uint major, out uint minor)
        {
            uint build;
            return TryGetWindowsVersion(out major, out minor, out build);
        }

        private static bool TryGetWindowsVersion(out uint major, out uint minor, out uint build)
        {
            major = 0;
            minor = 0;
            build = 0;
            try
            {
                RtlOsVersionInfo info = new RtlOsVersionInfo();
                info.Size = (uint)Marshal.SizeOf(typeof(RtlOsVersionInfo));
                if (RtlGetVersion(ref info) == 0)
                {
                    major = info.MajorVersion;
                    minor = info.MinorVersion;
                    build = info.BuildNumber;
                    return true;
                }
            }
            catch
            {
                // ntdll is not available (unit tests run on Linux).
            }
            return false;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct RtlOsVersionInfo
        {
            public uint Size;
            public uint MajorVersion;
            public uint MinorVersion;
            public uint BuildNumber;
            public uint PlatformId;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 128)]
            public string CsdVersion;
            public ushort ServicePackMajor;
            public ushort ServicePackMinor;
            public ushort SuiteMask;
            public byte ProductType;
            public byte Reserved;
        }

        [DllImport("ntdll.dll", SetLastError = true)]
        private static extern int RtlGetVersion(ref RtlOsVersionInfo versionInfo);
    }
}
