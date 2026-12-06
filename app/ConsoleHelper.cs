using System;
using System.IO;
using System.Runtime.InteropServices;

namespace OfficeInstaller
{
    /// <summary>
    /// WinExe has no console. When launched from cmd (e.g. --dry-run), attach to
    /// the parent console so output is visible. Failure is harmless.
    /// </summary>
    internal static class ConsoleHelper
    {
        private const int AttachParentProcess = -1;

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool AttachConsole(int processId);

        private static bool _attached;

        public static bool HasConsole
        {
            get { return _attached; }
        }

        public static void Attach()
        {
            try
            {
                if (AttachConsole(AttachParentProcess))
                {
                    StreamWriter writer = new StreamWriter(Console.OpenStandardOutput());
                    writer.AutoFlush = true;
                    Console.SetOut(writer);

                    StreamWriter error = new StreamWriter(Console.OpenStandardError());
                    error.AutoFlush = true;
                    Console.SetError(error);

                    _attached = true;
                }
            }
            catch
            {
                _attached = false;
            }
        }

        public static void Detach()
        {
            if (!_attached)
            {
                return;
            }
            try
            {
                Console.Out.Flush();
            }
            catch
            {
                // Ignore.
            }
        }
    }
}
