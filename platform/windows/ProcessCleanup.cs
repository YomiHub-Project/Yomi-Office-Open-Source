// Yomi-Office Open Source v0.2.0 - Safe process cleanup scoped to Yomi-Office install directories
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Management;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.Win32;

namespace OfficeOpenSourceCleanup
{
    public static class ProcessCleanup
    {
        const uint TH32CS_SNAPPROCESS = 0x00000002;
        const uint PROCESS_QUERY_LIMITED_INFORMATION = 0x1000;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct PROCESSENTRY32W
        {
            public uint dwSize;
            public uint cntUsage;
            public uint th32ProcessID;
            public IntPtr th32DefaultHeapID;
            public uint th32ModuleID;
            public uint cntThreads;
            public uint th32ParentProcessID;
            public int pcPriClassBase;
            public uint dwFlags;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szExeFile;
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern IntPtr CreateToolhelp32Snapshot(uint dwFlags, uint th32ProcessID);

        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern bool Process32FirstW(IntPtr hSnapshot, ref PROCESSENTRY32W lppe);

        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern bool Process32NextW(IntPtr hSnapshot, ref PROCESSENTRY32W lppe);

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern IntPtr OpenProcess(uint dwDesiredAccess, bool bInheritHandle, uint dwProcessId);

        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool CloseHandle(IntPtr hObject);

        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern bool QueryFullProcessImageNameW(IntPtr hProcess, uint dwFlags, StringBuilder lpExeName, ref uint lpdwSize);

        static string GetProcessPath(int pid)
        {
            IntPtr h = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, (uint)pid);
            if (h != IntPtr.Zero)
            {
                try
                {
                    StringBuilder sb = new StringBuilder(1024);
                    uint len = (uint)sb.Capacity;
                    if (QueryFullProcessImageNameW(h, 0, sb, ref len))
                        return sb.ToString();
                }
                finally { CloseHandle(h); }
            }
            try { return Process.GetProcessById(pid).MainModule.FileName; }
            catch { return null; }
        }

        static string NormalizeDir(string dir)
        {
            if (string.IsNullOrEmpty(dir)) return null;
            try { return Path.GetFullPath(dir.Trim().Trim('"')).TrimEnd('\\') + "\\"; }
            catch { return null; }
        }

        static bool StartsWithAny(string path, List<string> normDirs)
        {
            if (string.IsNullOrEmpty(path)) return false;
            foreach (string d in normDirs)
                if (path.StartsWith(d, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        static bool IsTargetChildExe(string exeName)
        {
            if (string.IsNullOrEmpty(exeName)) return false;
            return exeName.Equals("msedgewebview2.exe", StringComparison.OrdinalIgnoreCase)
                || exeName.Equals("soffice.bin", StringComparison.OrdinalIgnoreCase)
                || exeName.Equals("soffice.exe", StringComparison.OrdinalIgnoreCase)
                || exeName.Equals("crashpad_handler.exe", StringComparison.OrdinalIgnoreCase)
                || exeName.Equals("OfficeOpenSource.exe", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Closes OfficeOpenSource.exe, soffice.bin/exe, and their child msedgewebview2.exe processes
        /// scoped strictly to the specified installation directories.
        /// </summary>
        public static void CloseInDirs(IEnumerable<string> dirs, int excludePid)
        {
            List<string> normDirs = new List<string>();
            if (dirs != null)
            {
                foreach (string d in dirs)
                {
                    string n = NormalizeDir(d);
                    if (n != null && !normDirs.Contains(n)) normDirs.Add(n);
                }
            }
            if (normDirs.Count == 0) return;

            Dictionary<int, string> exeNames = new Dictionary<int, string>();
            Dictionary<int, List<int>> children = new Dictionary<int, List<int>>();
            IntPtr snap = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
            if (snap != IntPtr.Zero && snap != new IntPtr(-1))
            {
                try
                {
                    PROCESSENTRY32W pe = new PROCESSENTRY32W();
                    pe.dwSize = (uint)Marshal.SizeOf(typeof(PROCESSENTRY32W));
                    if (Process32FirstW(snap, ref pe))
                    {
                        do
                        {
                            int pid = (int)pe.th32ProcessID;
                            int ppid = (int)pe.th32ParentProcessID;
                            exeNames[pid] = pe.szExeFile ?? "";
                            List<int> list;
                            if (!children.TryGetValue(ppid, out list))
                            {
                                list = new List<int>();
                                children[ppid] = list;
                            }
                            list.Add(pid);
                        } while (Process32NextW(snap, ref pe));
                    }
                }
                finally { CloseHandle(snap); }
            }

            HashSet<int> toKill = new HashSet<int>();
            Queue<int> bfs = new Queue<int>();

            foreach (KeyValuePair<int, string> kv in exeNames)
            {
                int pid = kv.Key;
                if (pid == excludePid) continue;
                string name = kv.Value;
                if (name.Equals("OfficeOpenSource.exe", StringComparison.OrdinalIgnoreCase)
                    || name.Equals("soffice.bin", StringComparison.OrdinalIgnoreCase)
                    || name.Equals("soffice.exe", StringComparison.OrdinalIgnoreCase))
                {
                    string path = GetProcessPath(pid);
                    if (StartsWithAny(path, normDirs))
                    {
                        toKill.Add(pid);
                        if (name.Equals("OfficeOpenSource.exe", StringComparison.OrdinalIgnoreCase))
                            bfs.Enqueue(pid);
                    }
                }
            }

            HashSet<int> visited = new HashSet<int>();
            while (bfs.Count > 0)
            {
                int p = bfs.Dequeue();
                if (!visited.Add(p)) continue;
                List<int> ch;
                if (!children.TryGetValue(p, out ch)) continue;
                foreach (int cpid in ch)
                {
                    if (cpid == excludePid) continue;
                    string cname;
                    if (exeNames.TryGetValue(cpid, out cname) && IsTargetChildExe(cname))
                        toKill.Add(cpid);
                    bfs.Enqueue(cpid);
                }
            }

            // Catch orphaned msedgewebview2.exe whose user-data-dir belongs to this install
            string defaultInst = NormalizeDir(Path.Combine(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs"), "YomiOfficeOpenSource"));
            bool includesDefaultInst = false;
            foreach (string d in normDirs)
            {
                if (defaultInst != null && d.Equals(defaultInst, StringComparison.OrdinalIgnoreCase))
                    includesDefaultInst = true;
            }
            string lad = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            List<string> profileHints = new List<string>();
            foreach (string d in normDirs)
                profileHints.Add(d.TrimEnd('\\'));
            if (includesDefaultInst && !string.IsNullOrEmpty(lad))
            {
                profileHints.Add(Path.Combine(lad, @"OfficeOpenSource\webview2_profile"));
                profileHints.Add(Path.Combine(lad, @"OfficeOpenSource\profile-ai-wv2"));
                profileHints.Add(Path.Combine(lad, @"YomiOfficeOpenSource\aiweb"));
            }

            try
            {
                using (ManagementObjectSearcher s = new ManagementObjectSearcher("SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name='msedgewebview2.exe'"))
                using (ManagementObjectCollection res = s.Get())
                {
                    foreach (ManagementObject mo in res)
                    {
                        try
                        {
                            int pid = Convert.ToInt32(mo["ProcessId"]);
                            if (pid == excludePid || toKill.Contains(pid)) continue;
                            string cmd = Convert.ToString(mo["CommandLine"]) ?? "";
                            foreach (string hint in profileHints)
                            {
                                if (cmd.IndexOf(hint, StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    toKill.Add(pid);
                                    break;
                                }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }

            if (toKill.Count == 0) return;

            List<Process> killed = new List<Process>();
            foreach (int pid in toKill)
            {
                try
                {
                    Process p = Process.GetProcessById(pid);
                    p.Kill();
                    killed.Add(p);
                }
                catch { }
            }
            foreach (Process p in killed)
            {
                try { p.WaitForExit(4000); } catch { }
                try { p.Dispose(); } catch { }
            }
            Thread.Sleep(250);
        }

        public static string FindExistingInstallDir()
        {
            string[] subKeys = {
                @"Software\Microsoft\Windows\CurrentVersion\Uninstall\YomiOfficeOpenSource",
                @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OfficeOpenSource"
            };
            foreach (RegistryKey root in new[] { Registry.CurrentUser, Registry.LocalMachine })
            {
                foreach (string sub in subKeys)
                {
                    try
                    {
                        using (RegistryKey k = root.OpenSubKey(sub))
                        {
                            if (k != null)
                            {
                                string d = k.GetValue("InstallLocation") as string;
                                if (!string.IsNullOrEmpty(d)) return d;
                            }
                        }
                    }
                    catch { }
                }
            }
            return null;
        }

#if CLOSE_HELPER_MAIN
        [STAThread]
        static int Main(string[] args)
        {
            List<string> dirs = new List<string>();
            if (args != null)
            {
                foreach (string a in args)
                    if (!string.IsNullOrEmpty(a)) dirs.Add(a);
            }
            string existing = FindExistingInstallDir();
            if (!string.IsNullOrEmpty(existing)) dirs.Add(existing);
            string defDir = Path.Combine(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs"), "YomiOfficeOpenSource");
            if (dirs.Count == 0) dirs.Add(defDir);
            CloseInDirs(dirs, Process.GetCurrentProcess().Id);
            return 0;
        }
#endif
    }
}
