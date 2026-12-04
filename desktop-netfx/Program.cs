using System;
using System.Diagnostics;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32.SafeHandles;

namespace MiniDocx.Desktop
{
    internal static class Program
    {
        private const string LaunchPrefix = "Local\\LightDocx.Launch.";

        [STAThread]
        private static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            var documentPath = args.Length >= 2 && string.Equals(args[0], "--open", StringComparison.OrdinalIgnoreCase) ? args[1] : null;
            Guid launchId;
            var launchToken = args.Length == 4 && args[2] == "--open-result" && Guid.TryParseExact(args[3], "N", out launchId) ? args[3] : null;
            try
            {
                using (var form = new MainForm(documentPath))
                {
                    if (!form.PrepareInitialDocument())
                    {
                        ReportLaunch(launchToken, 2);
                        return;
                    }
                    ReportLaunch(launchToken, 1);
                    launchToken = null;
                    Application.Run(form);
                }
            }
            catch
            {
                ReportLaunch(launchToken, -1);
                throw;
            }
        }

        internal static bool OpenDocumentWindow(string documentPath)
        {
            var token = Guid.NewGuid().ToString("N");
            using (var result = MemoryMappedFile.CreateNew(LaunchPrefix + token, 4))
            using (var ready = new EventWaitHandle(false, EventResetMode.ManualReset, LaunchPrefix + token + ".Ready"))
            using (var process = Process.Start(new ProcessStartInfo
            {
                FileName = Application.ExecutablePath,
                Arguments = "--open \"" + documentPath + "\" --open-result " + token,
                UseShellExecute = false,
            }))
            {
                // 等待子进程完成原子认领，而不是把“进程已启动”误报为“文件已打开”。
                if (!ready.WaitOne(30000)) throw new TimeoutException("新窗口未能完成文件认领。");
                using (var view = result.CreateViewAccessor())
                {
                    var status = view.ReadInt32(0);
                    if (status != 1 && status != 2) throw new InvalidOperationException("新窗口启动失败。");
                    return status == 2;
                }
            }
        }

        private static void ReportLaunch(string token, int status)
        {
            if (token == null) return;
            try
            {
                using (var result = MemoryMappedFile.OpenExisting(LaunchPrefix + token))
                using (var view = result.CreateViewAccessor())
                using (var ready = EventWaitHandle.OpenExisting(LaunchPrefix + token + ".Ready"))
                {
                    view.Write(0, status);
                    view.Flush();
                    ready.Set();
                }
            }
            catch (FileNotFoundException) { }
            catch (WaitHandleCannotBeOpenedException) { }
        }
    }

    internal sealed class DocumentOwnership : IDisposable
    {
        internal static readonly int ActivationMessage = RegisterWindowMessage("LightDocx.ActivateDocument.v1");
        private const string Prefix = "Local\\LightDocx.Document.v1.";
        private readonly Mutex ownership;
        private readonly MemoryMappedFile windowInfo;
        private bool disposed;
        internal readonly string Path;

        private DocumentOwnership(string path, Mutex ownership, MemoryMappedFile windowInfo)
        {
            Path = path;
            this.ownership = ownership;
            this.windowInfo = windowInfo;
        }

        internal static string NormalizePath(string path)
        {
            var fullPath = System.IO.Path.GetFullPath(path);
            var existing = fullPath;
            var suffix = "";
            while (!File.Exists(existing) && !Directory.Exists(existing))
            {
                var parent = System.IO.Path.GetDirectoryName(existing);
                if (string.IsNullOrEmpty(parent)) return fullPath;
                suffix = System.IO.Path.Combine(System.IO.Path.GetFileName(existing), suffix);
                existing = parent;
            }
            // 通过文件句柄解析符号链接、目录联接及 8.3 短路径；保存新文件时解析其已有父目录。
            using (var handle = CreateFile(existing, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero))
            {
                if (!handle.IsInvalid)
                {
                    var buffer = new StringBuilder(512);
                    var length = GetFinalPathNameByHandle(handle, buffer, (uint)buffer.Capacity, 0);
                    if (length >= buffer.Capacity)
                    {
                        buffer.Capacity = checked((int)length + 1);
                        length = GetFinalPathNameByHandle(handle, buffer, (uint)buffer.Capacity, 0);
                    }
                    if (length > 0 && length < buffer.Capacity)
                    {
                        var resolved = buffer.ToString();
                        if (resolved.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) resolved = @"\\" + resolved.Substring(8);
                        else if (resolved.StartsWith(@"\\?\", StringComparison.Ordinal)) resolved = resolved.Substring(4);
                        return string.IsNullOrEmpty(suffix) ? resolved : System.IO.Path.Combine(resolved, suffix);
                    }
                }
            }
            return fullPath;
        }

        internal static bool TryAcquire(string absolutePath, IntPtr window, out DocumentOwnership claim)
        {
            claim = null;
            string key;
            using (var hash = SHA256.Create())
                key = BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(absolutePath.ToUpperInvariant()))).Replace("-", "");
            IntPtr existingWindow = IntPtr.Zero;
            int existingProcess = 0;
            using (var gate = new Mutex(false, Prefix + "Registry"))
            {
                Enter(gate);
                try
                {
                    var owner = new Mutex(false, Prefix + key);
                    MemoryMappedFile info = null;
                    var acquired = false;
                    try
                    {
                        acquired = Enter(owner, 0);
                        info = MemoryMappedFile.CreateOrOpen(Prefix + key + ".Window", 16);
                        using (var view = info.CreateViewAccessor())
                        {
                            if (acquired)
                            {
                                view.Write(0, window.ToInt64());
                                view.Write(8, Process.GetCurrentProcess().Id);
                                view.Flush();
                                claim = new DocumentOwnership(absolutePath, owner, info);
                                return true;
                            }
                            existingWindow = new IntPtr(view.ReadInt64(0));
                            existingProcess = view.ReadInt32(8);
                        }
                    }
                    finally
                    {
                        if (claim == null)
                        {
                            if (info != null) info.Dispose();
                            if (acquired) owner.ReleaseMutex();
                            owner.Dispose();
                        }
                    }
                }
                finally { gate.ReleaseMutex(); }
            }
            uint processId;
            if (existingWindow != IntPtr.Zero && GetWindowThreadProcessId(existingWindow, out processId) != 0 && processId == (uint)existingProcess)
                Activate(existingWindow, existingProcess);
            return false;
        }

        internal static void Activate(IntPtr window, int processId)
        {
            AllowSetForegroundWindow((uint)processId);
            if (IsIconic(window)) ShowWindowAsync(window, 9);
            SetForegroundWindow(window);
            PostMessage(window, ActivationMessage, IntPtr.Zero, IntPtr.Zero);
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            using (var gate = new Mutex(false, Prefix + "Registry"))
            {
                Enter(gate);
                try
                {
                    windowInfo.Dispose();
                    ownership.ReleaseMutex();
                    ownership.Dispose();
                }
                finally { gate.ReleaseMutex(); }
            }
        }

        private static bool Enter(Mutex mutex, int milliseconds = Timeout.Infinite)
        {
            try { return mutex.WaitOne(milliseconds); }
            catch (AbandonedMutexException) { return true; }
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFile(string path, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder path, uint length, uint flags);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int RegisterWindowMessage(string message);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
        [DllImport("user32.dll")] private static extern bool AllowSetForegroundWindow(uint processId);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr window);
        [DllImport("user32.dll")] private static extern bool ShowWindowAsync(IntPtr window, int command);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);
    }
}
