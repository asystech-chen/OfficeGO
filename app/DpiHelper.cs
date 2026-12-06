using System;
using System.Drawing;
using System.Windows.Forms;
using System.Runtime.InteropServices;

namespace OfficeInstaller
{
    /// <summary>
    /// Enables system DPI awareness before any window is created.
    /// </summary>
    internal static class DpiHelper
    {
        private const int LogPixelsX = 88;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetProcessDPIAware();

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        [DllImport("gdi32.dll")]
        private static extern int GetDeviceCaps(IntPtr hdc, int index);

        /// <summary>Current system DPI from GDI (LOGPIXELSX).</summary>
        public static int GetSystemDpi()
        {
            try
            {
                IntPtr dc = GetDC(IntPtr.Zero);
                if (dc != IntPtr.Zero)
                {
                    int dpi = GetDeviceCaps(dc, LogPixelsX);
                    ReleaseDC(IntPtr.Zero, dc);
                    if (dpi >= 96)
                    {
                        return dpi;
                    }
                }
            }
            catch
            {
                // Fall through to the default.
            }
            return 96;
        }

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

        /// <summary>
        /// Scales a fixed-size dialog when WinForms did not apply the system
        /// DPI itself (happens with some Wine versions). Skips when the form
        /// already has the expected client size.
        /// </summary>
        public static void ScaleFormIfNeeded(Form form, Size designSize)
        {
            if (form == null)
            {
                return;
            }

            float scale = GetSystemDpi() / 96f;
            if (scale <= 1.01f ||
                form.ClientSize.Width >= designSize.Width * scale * 0.9f)
            {
                return;
            }

            form.SuspendLayout();
            try
            {
                form.Scale(new SizeF(scale, scale));
                form.ClientSize = new Size(
                    (int)Math.Round(designSize.Width * scale),
                    (int)Math.Round(designSize.Height * scale));
            }
            finally
            {
                form.ResumeLayout(true);
            }
        }
    }
}
