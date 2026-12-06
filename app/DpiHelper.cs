using System.Runtime.InteropServices;

namespace OfficeInstaller
{
    /// <summary>
    /// Enables system DPI awareness before any window is created.
    /// </summary>
    internal static class DpiHelper
    {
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
