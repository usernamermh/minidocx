using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Globalization;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace MiniDocx.Desktop
{
    public sealed class MainForm : Form
    {
        private const string AppHost = "app.localhost";
        private readonly WebView2 webView = new WebView2 { Dock = DockStyle.Fill };
        private readonly Timer monitorTimer = new Timer { Interval = 2000 };
        private string initialDocumentPath;
        private DocumentOwnership documentOwnership;
        private bool documentLoaded;
        private static ulong lastIdle;
        private static ulong lastTotal;

        public MainForm(string documentPath = null)
        {
            initialDocumentPath = documentPath;
            Text = "轻文档";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(920, 620);
            Size = new Size(1240, 840);
            Controls.Add(webView);
            monitorTimer.Tick += delegate { PublishRuntimeStats(); };
            Shown += async delegate { await LoadFrontendAsync(); };
        }

        internal bool PrepareInitialDocument()
        {
            if (string.IsNullOrWhiteSpace(initialDocumentPath)) return true;
            initialDocumentPath = DocumentOwnership.NormalizePath(initialDocumentPath);
            return DocumentOwnership.TryAcquire(initialDocumentPath, Handle, out documentOwnership);
        }

        protected override void WndProc(ref Message message)
        {
            if (message.Msg == DocumentOwnership.ActivationMessage)
            {
                if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
                if (Visible) { BringToFront(); Activate(); }
            }
            base.WndProc(ref message);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && documentOwnership != null)
            {
                documentOwnership.Dispose();
                documentOwnership = null;
            }
            base.Dispose(disposing);
        }

        private async Task LoadFrontendAsync()
        {
            var distPath = FindDistPath();
            if (distPath == null)
            {
                ReleaseUnloadedDocument();
                ShowError("Frontend build was not found. Run the project build first.");
                return;
            }

            try
            {
                await webView.EnsureCoreWebView2Async(null);
                webView.CoreWebView2.AddHostObjectToScript("nativeBridge", new NativeBridge(this));
                webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                    AppHost,
                    distPath,
                    CoreWebView2HostResourceAccessKind.DenyCors);
                webView.CoreWebView2.Navigate("https://" + AppHost + "/index.html");
                webView.CoreWebView2.NavigationCompleted += delegate { PublishRuntimeStats(); monitorTimer.Start(); };
            }
            catch (Exception exception)
            {
                ReleaseUnloadedDocument();
                ShowError("WebView2 could not start: " + exception.Message);
            }
        }

        private void PublishRuntimeStats()
        {
            try
            {
                if (webView.CoreWebView2 != null)
                    webView.CoreWebView2.PostWebMessageAsJson("{\"type\":\"runtime-stats\",\"data\":" + RuntimeStatsFromBridge() + "}");
            }
            catch { }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            monitorTimer.Stop();
            monitorTimer.Dispose();
            if (documentOwnership != null)
            {
                documentOwnership.Dispose();
                documentOwnership = null;
            }
            base.OnFormClosed(e);
        }

        public string OpenDocxFromBridge()
        {
            using (var dialog = new OpenFileDialog { Filter = "Word document (*.docx)|*.docx", Title = "Open DOCX" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return "";
                return OpenDocxAtPathFromBridge(dialog.FileName);
            }
        }

        public string OpenDocxAtPathFromBridge(string documentPath)
        {
            var absolutePath = DocumentOwnership.NormalizePath(documentPath);
            if (OwnsDocument(absolutePath) && documentLoaded)
            {
                DocumentOwnership.Activate(Handle, Process.GetCurrentProcess().Id);
                return ActivatedResult(absolutePath);
            }
            DocumentOwnership candidate = null;
            var pendingInitial = OwnsDocument(absolutePath);
            if (!pendingInitial && !DocumentOwnership.TryAcquire(absolutePath, Handle, out candidate)) return ActivatedResult(absolutePath);
            try
            {
                if (!File.Exists(absolutePath)) throw new FileNotFoundException("DOCX file was not found.", absolutePath);
                var result = RunWorker(string.Format("--read-docx \"{0}\"", absolutePath));
                CommitDocument(candidate);
                candidate = null;
                return result;
            }
            catch
            {
                if (pendingInitial) ReleaseUnloadedDocument();
                throw;
            }
            finally { if (candidate != null) candidate.Dispose(); }
        }

        public string OpenDocxInNewWindowFromBridge()
        {
            using (var dialog = new OpenFileDialog { Filter = "Word document (*.docx)|*.docx", Title = "Open DOCX in a new window" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return "";
                var absolutePath = DocumentOwnership.NormalizePath(dialog.FileName);
                if (OwnsDocument(absolutePath))
                {
                    DocumentOwnership.Activate(Handle, Process.GetCurrentProcess().Id);
                    return ActivatedResult(absolutePath);
                }
                var activated = Program.OpenDocumentWindow(absolutePath);
                return activated ? ActivatedResult(absolutePath) : "{\"opened\":\"" + EscapeJson(absolutePath) + "\"}";
            }
        }

        public string InitialDocumentPathFromBridge() { return initialDocumentPath ?? ""; }

        public void SetWindowTitleFromBridge(string documentPath, bool isDirty)
        {
            Text = (string.IsNullOrWhiteSpace(documentPath) ? "轻文档" : DocumentOwnership.NormalizePath(documentPath)) + (isDirty ? "（未保存）" : "");
        }

        private bool OwnsDocument(string absolutePath)
        {
            return documentOwnership != null && string.Equals(documentOwnership.Path, absolutePath, StringComparison.OrdinalIgnoreCase);
        }

        private void CommitDocument(DocumentOwnership candidate)
        {
            if (candidate != null)
            {
                var previous = documentOwnership;
                documentOwnership = candidate;
                if (previous != null) previous.Dispose();
            }
            documentLoaded = true;
        }

        private void ReleaseUnloadedDocument()
        {
            if (documentLoaded || documentOwnership == null) return;
            documentOwnership.Dispose();
            documentOwnership = null;
        }

        private static string ActivatedResult(string path) { return "{\"activated\":true,\"path\":\"" + EscapeJson(path) + "\"}"; }
        private static string EscapeJson(string value) { return value.Replace("\\", "\\\\").Replace("\"", "\\\""); }

        public string SaveDocxFromBridge(string payload, string destinationPath)
        {
            if (!string.IsNullOrWhiteSpace(destinationPath))
            {
                return WriteDocx(payload, destinationPath);
            }
            using (var dialog = new SaveFileDialog { Filter = "Word document (*.docx)|*.docx", FileName = "document.docx", Title = "Save DOCX" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return "";
                return WriteDocx(payload, dialog.FileName);
            }
        }

        private string WriteDocx(string payload, string destinationPath)
        {
            var absolutePath = DocumentOwnership.NormalizePath(destinationPath);
            DocumentOwnership candidate = null;
            if (!OwnsDocument(absolutePath) && !DocumentOwnership.TryAcquire(absolutePath, Handle, out candidate)) return ActivatedResult(absolutePath);
            var payloadPath = Path.Combine(Path.GetTempPath(), "neon-docx-" + Guid.NewGuid().ToString("N") + ".json");
            try
            {
                File.WriteAllText(payloadPath, payload);
                var result = RunWorker(string.Format("--write-docx \"{0}\" \"{1}\"", payloadPath, absolutePath));
                CommitDocument(candidate);
                candidate = null;
                return result;
            }
            catch
            {
                ReleaseUnloadedDocument();
                throw;
            }
            finally
            {
                if (candidate != null) candidate.Dispose();
                if (File.Exists(payloadPath)) File.Delete(payloadPath);
            }
        }

        public string RuntimeStatsFromBridge()
        {
            using (var process = Process.GetCurrentProcess())
            {
                var memory = new MemoryStatusEx();
                memory.Length = (uint)Marshal.SizeOf(memory);
                GlobalMemoryStatusEx(ref memory);
                var cpu = ReadSystemCpuPercent();
                return "{\"workingSetBytes\":" + process.WorkingSet64 + ",\"systemMemoryUsedBytes\":" + (memory.TotalPhys - memory.AvailPhys) + ",\"systemMemoryTotalBytes\":" + memory.TotalPhys + ",\"systemCpuPercent\":" + cpu.ToString("F1", CultureInfo.InvariantCulture) + "}";
            }
        }

        public string CleanupResourcesFromBridge()
        {
            var cleaned = CleanupCurrentProcessWorkingSet();
            return "{\"cleanedCount\":" + cleaned + ",\"stats\":" + RuntimeStatsFromBridge() + "}";
        }

        private static int CleanupCurrentProcessWorkingSet()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            using (var process = Process.GetCurrentProcess())
            {
                SetProcessWorkingSetSize(process.Handle, new IntPtr(-1), new IntPtr(-1));
            }
            return 1;
        }

        public string CleanupGlobalResourcesFromBridge()
        {
            var applicationCleaned = CleanupCurrentProcessWorkingSet();
            var systemCleaned = 0;
            var skipped = 0;
            var currentProcessId = Process.GetCurrentProcess().Id;
            foreach (var process in Process.GetProcesses())
            {
                try
                {
                    if (process.Id == currentProcessId) continue;
                    var handle = OpenProcess(ProcessSetQuota | ProcessQueryInformation, false, process.Id);
                    if (handle == IntPtr.Zero) { skipped += 1; continue; }
                    try
                    {
                        if (EmptyWorkingSet(handle)) systemCleaned += 1; else skipped += 1;
                    }
                    finally { CloseHandle(handle); }
                }
                catch { skipped += 1; }
                finally { process.Dispose(); }
            }
            return string.Format("{{\"applicationCleanedCount\":{0},\"systemCleanedCount\":{1},\"skippedCount\":{2},\"stats\":{3}}}", applicationCleaned, systemCleaned, skipped, RuntimeStatsFromBridge());
        }

        private static double ReadSystemCpuPercent()
        {
            FileTime idle; FileTime kernel; FileTime user;
            if (!GetSystemTimes(out idle, out kernel, out user)) return 0;
            var idleNow = ToUInt64(idle);
            var totalNow = ToUInt64(kernel) + ToUInt64(user);
            if (lastTotal == 0) { lastIdle = idleNow; lastTotal = totalNow; return 0; }
            var totalDelta = totalNow - lastTotal;
            var idleDelta = idleNow - lastIdle;
            lastIdle = idleNow; lastTotal = totalNow;
            return totalDelta == 0 ? 0 : Math.Max(0, Math.Min(100, 100.0 * (totalDelta - idleDelta) / totalDelta));
        }

        private static ulong ToUInt64(FileTime value) { return ((ulong)value.HighDateTime << 32) + value.LowDateTime; }

        [StructLayout(LayoutKind.Sequential)] private struct FileTime { public uint LowDateTime; public uint HighDateTime; }
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)] private struct MemoryStatusEx { public uint Length; public uint MemoryLoad; public ulong TotalPhys; public ulong AvailPhys; public ulong TotalPageFile; public ulong AvailPageFile; public ulong TotalVirtual; public ulong AvailVirtual; public ulong AvailExtendedVirtual; }
        [DllImport("kernel32.dll")] private static extern bool GetSystemTimes(out FileTime idle, out FileTime kernel, out FileTime user);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern bool GlobalMemoryStatusEx(ref MemoryStatusEx buffer);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern bool SetProcessWorkingSetSize(IntPtr process, IntPtr minimum, IntPtr maximum);
        private const uint ProcessSetQuota = 0x0100;
        private const uint ProcessQueryInformation = 0x0400;
        [DllImport("kernel32.dll", SetLastError = true)] private static extern IntPtr OpenProcess(uint access, bool inheritHandle, int processId);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern bool CloseHandle(IntPtr handle);
        [DllImport("psapi.dll", SetLastError = true)] private static extern bool EmptyWorkingSet(IntPtr process);

        private static string RunWorker(string arguments)
        {
            var projectRoot = FindProjectRoot();
            var python = @"D:\codes\venvs\docs\.venv\Scripts\python.exe";
            var worker = Path.Combine(projectRoot, "worker", "docx_worker.py");
            if (!File.Exists(python) || !File.Exists(worker)) throw new FileNotFoundException("DOCX worker or Python environment was not found.");
            var info = new ProcessStartInfo
            {
                FileName = python,
                Arguments = string.Format("\"{0}\" {1}", worker, arguments),
                WorkingDirectory = projectRoot,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
            };
            using (var process = Process.Start(info))
            {
                var output = process.StandardOutput.ReadToEnd();
                var error = process.StandardError.ReadToEnd();
                process.WaitForExit();
                if (process.ExitCode != 0) throw new InvalidOperationException(error);
                return output;
            }
        }

        private static string FindDistPath()
        {
            var directory = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            for (var index = 0; index < 5 && directory != null; index += 1)
            {
                var candidate = Path.Combine(directory.FullName, "dist", "index.html");
                if (File.Exists(candidate)) return Path.GetDirectoryName(candidate);
                directory = directory.Parent;
            }
            return null;
        }

        private static string FindProjectRoot()
        {
            var directory = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            for (var index = 0; index < 5 && directory != null; index += 1)
            {
                if (File.Exists(Path.Combine(directory.FullName, "worker", "docx_worker.py"))) return directory.FullName;
                directory = directory.Parent;
            }
            throw new DirectoryNotFoundException("The NEON DOCX workspace was not found.");
        }

        private void ShowError(string message)
        {
            webView.Visible = false;
            var label = new Label
            {
                Dock = DockStyle.Fill,
                Text = message,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font(Font.FontFamily, 12),
            };
            Controls.Add(label);
            label.BringToFront();
        }
    }

    [System.Runtime.InteropServices.ComVisible(true)]
    public sealed class NativeBridge
    {
        private readonly MainForm owner;

        public NativeBridge(MainForm owner) { this.owner = owner; }

        public string openDocx()
        {
            return (string)owner.Invoke(new Func<string>(owner.OpenDocxFromBridge));
        }

        public string openDocxAtPath(string documentPath)
        {
            return (string)owner.Invoke(new Func<string>(() => owner.OpenDocxAtPathFromBridge(documentPath)));
        }

        public string openDocxInNewWindow()
        {
            return (string)owner.Invoke(new Func<string>(owner.OpenDocxInNewWindowFromBridge));
        }

        public string initialDocumentPath()
        {
            return (string)owner.Invoke(new Func<string>(owner.InitialDocumentPathFromBridge));
        }

        public void setWindowTitle(string documentPath, bool isDirty)
        {
            owner.Invoke(new Action<string, bool>(owner.SetWindowTitleFromBridge), documentPath, isDirty);
        }

        public string saveDocx(string payload, string destinationPath)
        {
            return (string)owner.Invoke(new Func<string>(() => owner.SaveDocxFromBridge(payload, destinationPath)));
        }

        public string runtimeStats()
        {
            return (string)owner.Invoke(new Func<string>(owner.RuntimeStatsFromBridge));
        }

        public string cleanupResources()
        {
            return owner.CleanupResourcesFromBridge();
        }

        public string cleanupGlobalResources()
        {
            return (string)owner.Invoke(new Func<string>(owner.CleanupGlobalResourcesFromBridge));
        }
    }
}
