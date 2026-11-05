using System;
using System.Runtime.InteropServices;

namespace OfficeInstaller
{
    /// <summary>
    /// Enables DPI awareness before any window is created. Per-monitor v2 first
    /// (Windows 10 1703+), then system DPI as a fallback.
    /// </summary>
    internal static class DpiHelper
    {
        private static readonly IntPtr PerMonitorAwareV2 = new IntPtr(-4);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetProcessDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetProcessDPIAware();

        public static void Enable()
        {
            // System DPI awareness is the safest option for WinForms on
            // .NET Framework: layout scales with the primary monitor DPI.
            try
            {
                SetProcessDPIAware();
            }
            catch
            {
                // Ignore; the app will run DPI-unaware.
            }
        }
    }
}
