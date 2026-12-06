using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Tracks child processes started by the installer (OfficeClickToRun,
    /// cscript) and kills their process trees when the installer exits.
    /// </summary>
    public static class ProcessTracker
    {
        private static readonly object Gate = new object();
        private static readonly List<int> Pids = new List<int>();
        private static bool _hooked;

        public static void Register(Process process)
        {
            if (process == null)
            {
                return;
            }
            lock (Gate)
            {
                if (!Pids.Contains(process.Id))
                {
                    Pids.Add(process.Id);
                }
            }
            JobObject.Assign(process);
            Hook();
        }

        public static void Unregister(Process process)
        {
            if (process == null)
            {
                return;
            }
            lock (Gate)
            {
                Pids.Remove(process.Id);
            }
        }

        public static void KillAll()
        {
            int[] pids;
            lock (Gate)
            {
                pids = Pids.ToArray();
                Pids.Clear();
            }

            foreach (int pid in pids)
            {
                try
                {
                    ProcessStartInfo info = new ProcessStartInfo();
                    info.FileName = "taskkill.exe";
                    info.Arguments = "/T /F /PID " + pid;
                    info.UseShellExecute = false;
                    info.CreateNoWindow = true;
                    using (Process killer = Process.Start(info))
                    {
                        if (killer != null)
                        {
                            killer.WaitForExit(5000);
                        }
                    }
                }
                catch
                {
                    // Best effort: the process may already be gone.
                }
            }
        }

        private static void Hook()
        {
            if (_hooked)
            {
                return;
            }
            _hooked = true;

            AppDomain.CurrentDomain.ProcessExit += delegate { KillAll(); };
            try
            {
                Console.CancelKeyPress += delegate(object sender, ConsoleCancelEventArgs e)
                {
                    KillAll();
                };
            }
            catch
            {
                // No console attached.
            }
        }
    }
}
