using System;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace OfficeInstaller.Core
{
    /// <summary>
    /// Windows Job Object with KILL_ON_JOB_CLOSE. Children assigned to the job
    /// are terminated by the OS when the installer process exits, including
    /// when it is killed from Task Manager.
    /// </summary>
    internal static class JobObject
    {
        private const uint JobObjectExtendedLimitInformation = 9;
        private const uint JobObjectLimitKillOnJobClose = 0x2000;
        private const uint ProcessSetQuota = 0x0100;
        private const uint ProcessTerminate = 0x0001;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr CreateJobObject(IntPtr attributes, string name);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool SetInformationJobObject(
            IntPtr job, uint infoClass, IntPtr info, uint length);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr OpenProcess(uint access, bool inherit, int pid);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr handle);

        [StructLayout(LayoutKind.Sequential)]
        private struct BasicLimitInformation
        {
            public long PerProcessUserTimeLimit;
            public long PerJobUserTimeLimit;
            public uint LimitFlags;
            public UIntPtr MinimumWorkingSetSize;
            public UIntPtr MaximumWorkingSetSize;
            public uint ActiveProcessLimit;
            public UIntPtr Affinity;
            public uint PriorityClass;
            public uint SchedulingClass;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct IoCounters
        {
            public ulong ReadOperationCount;
            public ulong WriteOperationCount;
            public ulong OtherOperationCount;
            public ulong ReadTransferCount;
            public ulong WriteTransferCount;
            public ulong OtherTransferCount;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ExtendedLimitInformation
        {
            public BasicLimitInformation BasicLimitInformation;
            public IoCounters IoInfo;
            public UIntPtr ProcessMemoryLimit;
            public UIntPtr JobMemoryLimit;
            public UIntPtr PeakProcessMemoryUsed;
            public UIntPtr PeakJobMemoryUsed;
        }

        private static IntPtr _job = IntPtr.Zero;
        private static bool _failed;

        internal static void Assign(Process process)
        {
            if (process == null || _failed)
            {
                return;
            }

            try
            {
                if (_job == IntPtr.Zero)
                {
                    _job = CreateJobObject(IntPtr.Zero, null);
                    if (_job == IntPtr.Zero)
                    {
                        _failed = true;
                        return;
                    }

                    ExtendedLimitInformation info = new ExtendedLimitInformation();
                    info.BasicLimitInformation.LimitFlags = JobObjectLimitKillOnJobClose;
                    int size = Marshal.SizeOf(typeof(ExtendedLimitInformation));
                    IntPtr buffer = Marshal.AllocHGlobal(size);
                    try
                    {
                        Marshal.StructureToPtr(info, buffer, false);
                        if (!SetInformationJobObject(
                            _job, JobObjectExtendedLimitInformation, buffer, (uint)size))
                        {
                            _failed = true;
                            return;
                        }
                    }
                    finally
                    {
                        Marshal.FreeHGlobal(buffer);
                    }
                }

                IntPtr handle = OpenProcess(ProcessSetQuota | ProcessTerminate, false, process.Id);
                if (handle == IntPtr.Zero)
                {
                    return;
                }
                try
                {
                    AssignProcessToJobObject(_job, handle);
                }
                finally
                {
                    CloseHandle(handle);
                }
            }
            catch
            {
                _failed = true;
            }
        }
    }
}
