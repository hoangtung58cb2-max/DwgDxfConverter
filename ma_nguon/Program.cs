// =====================================================================
//  DWG <-> DXF Batch Converter  (Chuyển đổi hàng loạt DWG ↔ DXF)
//  - Kéo thả nhiều file / thư mục, chạy song song, giữ nguyên tên bản vẽ
//  - Bộ máy chuyển đổi: ODA File Converter (miễn phí)
//    https://www.opendesign.com/guestfiles/oda_file_converter
//  - Viết theo cú pháp C# 5 để có thể tự biên dịch bằng csc.exe có sẵn
//    trong Windows (.NET Framework 4.x) – xem build.bat
// =====================================================================
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: System.Reflection.AssemblyTitle("DWG-DXF Batch Converter")]
[assembly: System.Reflection.AssemblyDescription("Chuyen doi hang loat DWG <-> DXF (ODA File Converter)")]
[assembly: System.Reflection.AssemblyProduct("DWG-DXF Batch Converter")]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]
[assembly: System.Reflection.AssemblyFileVersion("1.0.0.0")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.5", FrameworkDisplayName = ".NET Framework 4.5")]

namespace DwgDxfBatch
{
    static class Program
    {
        [DllImport("user32.dll")]
        static extern bool SetProcessDPIAware();

        public static bool IsWindows
        {
            get { return Environment.OSVersion.Platform == PlatformID.Win32NT; }
        }

        [STAThread]
        static void Main(string[] args)
        {
            if (IsWindows) { try { SetProcessDPIAware(); } catch { } }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.ThreadException += delegate(object s, ThreadExceptionEventArgs e)
            {
                MessageBox.Show("Lỗi không mong muốn:\n" + e.Exception.Message, "DWG ↔ DXF",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            };
            Application.Run(new MainForm(args));
        }
    }

    enum JobState { Waiting, Running, Done, Skipped, Error, Stopped }

    class Job
    {
        public string Source;          // đường dẫn đầy đủ file gốc
        public string BaseDir;         // gốc để giữ cấu trúc thư mục (null = file lẻ)
        public string SrcExt;          // "DWG" | "DXF"
        public long Size;
        public JobState State = JobState.Waiting;
        public string Message = "";
        public string Note = "";
        public string Target;          // "DWG" | "DXF"
        public string OutPath;
        public bool Overwrite;
        public DateTime Started;
        public double Seconds = -1;
        public ListViewItem Item;
        public volatile bool KillRequested;
    }

    // ------------------------------------------------------------------
    //  Lưu cài đặt: %APPDATA%\DwgDxfBatch\settings.ini
    // ------------------------------------------------------------------
    class Settings
    {
        public string OdaPath = "";
        public string OutDir = "";
        public bool SameAsSource = false;
        public bool KeepStructure = true;
        public bool IncludeSub = true;
        public bool Audit = false;
        public bool OpenWhenDone = true;
        public int Mode = 0, Version = 0, Conflict = 0, Threads = 0;

        static string FilePath
        {
            get
            {
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "DwgDxfBatch");
                return Path.Combine(dir, "settings.ini");
            }
        }

        public static Settings Load()
        {
            var s = new Settings();
            try
            {
                if (!File.Exists(FilePath)) return s;
                foreach (string line in File.ReadAllLines(FilePath, Encoding.UTF8))
                {
                    int i = line.IndexOf('=');
                    if (i <= 0) continue;
                    string k = line.Substring(0, i).Trim(), v = line.Substring(i + 1).Trim();
                    switch (k)
                    {
                        case "OdaPath": s.OdaPath = v; break;
                        case "OutDir": s.OutDir = v; break;
                        case "SameAsSource": s.SameAsSource = v == "1"; break;
                        case "KeepStructure": s.KeepStructure = v == "1"; break;
                        case "IncludeSub": s.IncludeSub = v == "1"; break;
                        case "Audit": s.Audit = v == "1"; break;
                        case "OpenWhenDone": s.OpenWhenDone = v == "1"; break;
                        case "Mode": int.TryParse(v, out s.Mode); break;
                        case "Version": int.TryParse(v, out s.Version); break;
                        case "Conflict": int.TryParse(v, out s.Conflict); break;
                        case "Threads": int.TryParse(v, out s.Threads); break;
                    }
                }
            }
            catch { }
            return s;
        }

        public void Save()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
                var sb = new StringBuilder();
                sb.AppendLine("OdaPath=" + OdaPath);
                sb.AppendLine("OutDir=" + OutDir);
                sb.AppendLine("SameAsSource=" + (SameAsSource ? "1" : "0"));
                sb.AppendLine("KeepStructure=" + (KeepStructure ? "1" : "0"));
                sb.AppendLine("IncludeSub=" + (IncludeSub ? "1" : "0"));
                sb.AppendLine("Audit=" + (Audit ? "1" : "0"));
                sb.AppendLine("OpenWhenDone=" + (OpenWhenDone ? "1" : "0"));
                sb.AppendLine("Mode=" + Mode);
                sb.AppendLine("Version=" + Version);
                sb.AppendLine("Conflict=" + Conflict);
                sb.AppendLine("Threads=" + Threads);
                File.WriteAllText(FilePath, sb.ToString(), Encoding.UTF8);
            }
            catch { }
        }
    }

    // ------------------------------------------------------------------
    //  Gọi ODA File Converter cho từng file
    // ------------------------------------------------------------------
    static class Oda
    {
        public static readonly string[] VersionCodes =
            { "ACAD2018", "ACAD2013", "ACAD2010", "ACAD2007", "ACAD2004", "ACAD2000", "ACAD14", "ACAD12" };
        public static readonly string[] VersionNames =
        {
            "AutoCAD 2018 trở lên (khuyên dùng)", "AutoCAD 2013 – 2017", "AutoCAD 2010 – 2012",
            "AutoCAD 2007 – 2009", "AutoCAD 2004 – 2006", "AutoCAD 2000 – 2002", "AutoCAD R14", "AutoCAD R12"
        };
        public const string DownloadUrl = "https://www.opendesign.com/guestfiles/oda_file_converter";
        public const string TempPrefix = ".~dwgdxf_";

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CreateHardLink(string lpFileName, string lpExistingFileName, IntPtr lpSecurityAttributes);

        // Tìm ODAFileConverter.exe trong Program Files\ODA\...
        public static string Find()
        {
            var roots = new List<string>();
            foreach (string env in new[] { "ProgramW6432", "ProgramFiles", "ProgramFiles(x86)" })
            {
                string p = Environment.GetEnvironmentVariable(env);
                if (!string.IsNullOrEmpty(p) && !roots.Contains(p, StringComparer.OrdinalIgnoreCase)) roots.Add(p);
            }
            var found = new List<string>();
            foreach (string r in roots)
            {
                try
                {
                    string odaDir = Path.Combine(r, "ODA");
                    if (!Directory.Exists(odaDir)) continue;
                    string direct = Path.Combine(odaDir, "ODAFileConverter.exe");
                    if (File.Exists(direct)) found.Add(direct);
                    foreach (string d in Directory.GetDirectories(odaDir))
                    {
                        string exe = Path.Combine(d, "ODAFileConverter.exe");
                        if (File.Exists(exe)) found.Add(exe);
                    }
                }
                catch { }
            }
            return found.OrderByDescending(f => File.GetLastWriteTimeUtc(f)).FirstOrDefault();
        }

        static string Q(string s) { return "\"" + s + "\""; }

        // Chuyển 1 file. Kết quả ghi vào job.State / job.Message / job.OutPath.
        // Cách làm: đưa file gốc vào thư mục tạm (hard link – không tốn thời gian copy,
        // hoặc copy nếu khác ổ đĩa) với tên ASCII ngắn, để ODA không gặp vấn đề với
        // tên tiếng Việt / ký tự đặc biệt; xong thì đổi tên kết quả về đúng tên gốc.
        public static void Convert(Job job, string odaPath, string verCode, bool audit, Func<bool> cancelled)
        {
            string work = null;
            string destDir = Path.GetDirectoryName(job.OutPath);
            bool createdDest = false;
            try
            {
                createdDest = !Directory.Exists(destDir);
                Directory.CreateDirectory(destDir);
                work = Path.Combine(ChooseWorkRoot(destDir), TempPrefix + Guid.NewGuid().ToString("N").Substring(0, 10));
                string inDir = Path.Combine(work, "in"), outDir = Path.Combine(work, "out");
                Directory.CreateDirectory(inDir);
                Directory.CreateDirectory(outDir);
                try { File.SetAttributes(work, File.GetAttributes(work) | FileAttributes.Hidden); } catch { }

                string inFile = Path.Combine(inDir, "drawing." + job.SrcExt.ToLowerInvariant());
                bool linked = false;
                if (Program.IsWindows && (File.GetAttributes(job.Source) & FileAttributes.ReadOnly) == 0)
                {
                    try { linked = CreateHardLink(inFile, job.Source, IntPtr.Zero); } catch { linked = false; }
                }
                if (!linked)
                {
                    File.Copy(job.Source, inFile, true);
                    File.SetAttributes(inFile, FileAttributes.Normal);
                }
                if (cancelled() || job.KillRequested)
                {
                    job.State = JobState.Stopped;
                    job.Message = job.KillRequested ? "Đã dừng file này" : "Đã dừng";
                    return;
                }

                // ODAFileConverter "in" "out" ACAD2018 DXF 0 0 "*.DWG"
                var psi = new ProcessStartInfo(odaPath);
                psi.Arguments = Q(inDir) + " " + Q(outDir) + " " + verCode + " " + job.Target + " 0 " +
                                (audit ? "1" : "0") + " " + Q("*." + job.SrcExt);
                try { psi.WorkingDirectory = Path.GetDirectoryName(odaPath); } catch { }
                if (Program.IsWindows)
                {
                    psi.UseShellExecute = true;               // để ẩn hẳn cửa sổ ODA
                    psi.WindowStyle = ProcessWindowStyle.Hidden;
                }
                else
                {
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                }

                Process p = Process.Start(psi);
                if (p == null) throw new Exception("Không khởi động được ODA File Converter.");
                try
                {
                    while (!p.WaitForExit(300))
                    {
                        if (cancelled() || job.KillRequested)
                        {
                            try { p.Kill(); } catch { }
                            try { p.WaitForExit(10000); } catch { }
                            job.State = JobState.Stopped;
                            job.Message = job.KillRequested ? "Đã dừng file này" : "Đã dừng";
                            return;
                        }
                    }
                }
                finally { p.Dispose(); }

                string produced = null;
                foreach (string f in Directory.GetFiles(outDir))
                {
                    if (string.Equals(Path.GetExtension(f), "." + job.Target, StringComparison.OrdinalIgnoreCase)
                        && new FileInfo(f).Length > 0) { produced = f; break; }
                }
                string diag = ReadDiagnostics(work);
                if (produced == null)
                {
                    job.State = JobState.Error;
                    job.Message = "ODA không tạo ra file kết quả (bản vẽ có thể bị hỏng, có mật khẩu hoặc định dạng không hỗ trợ)."
                                  + (diag.Length > 0 ? " Chi tiết: " + diag : "");
                    return;
                }

                string final = job.OutPath;
                if (File.Exists(final))
                {
                    if (job.Overwrite)
                    {
                        File.SetAttributes(final, FileAttributes.Normal);
                        File.Delete(final);
                    }
                    else
                    {
                        final = FreeName(final);
                        job.OutPath = final;
                    }
                }
                File.Move(produced, final);
                job.State = JobState.Done;
                job.Message = diag.Length > 0 ? "Có cảnh báo: " + diag : "";
            }
            catch (UnauthorizedAccessException ex)
            {
                job.State = JobState.Error;
                job.Message = "Không có quyền đọc/ghi: " + ex.Message;
            }
            catch (IOException ex)
            {
                job.State = JobState.Error;
                job.Message = "Lỗi đọc/ghi file (file đích có thể đang mở trong AutoCAD, hoặc ổ đĩa đầy): " + ex.Message;
            }
            catch (Exception ex)
            {
                job.State = JobState.Error;
                job.Message = ex.Message;
            }
            finally
            {
                if (work != null) DeleteDir(work);
                if (createdDest && job.State != JobState.Done)
                {
                    try { if (Directory.GetFileSystemEntries(destDir).Length == 0) Directory.Delete(destDir); } catch { }
                }
            }
        }

        // Thư mục tạm phải có đường dẫn chỉ gồm ký tự ASCII (phòng khi ODA không đọc được
        // đường dẫn có dấu tiếng Việt). Ưu tiên đặt cùng ổ đĩa với nơi lưu để hard link
        // và đổi tên file diễn ra tức thì, không phải copy file lớn.
        static readonly HashSet<string> sharedRoots = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        static bool IsAscii(string s)
        {
            foreach (char c in s) if (c > 126) return false;
            return true;
        }

        static string ChooseWorkRoot(string destDir)
        {
            if (IsAscii(destDir)) return destDir;
            var cands = new List<string>();
            try
            {
                string root = Path.GetPathRoot(destDir);
                if (!string.IsNullOrEmpty(root)) cands.Add(Path.Combine(root, ".~dwgdxf_tmp"));
            }
            catch { }
            try { cands.Add(Path.Combine(Path.GetTempPath(), "dwgdxf_tmp")); } catch { }
            foreach (string c in cands)
            {
                if (!IsAscii(c)) continue;
                try
                {
                    Directory.CreateDirectory(c);
                    try { File.SetAttributes(c, File.GetAttributes(c) | FileAttributes.Hidden); } catch { }
                    lock (sharedRoots) sharedRoots.Add(c);
                    return c;
                }
                catch { }
            }
            return destDir;
        }

        // Gọi khi đã chạy xong hết (không còn luồng nào dùng thư mục tạm chung)
        public static void CleanupSharedRoots()
        {
            lock (sharedRoots)
            {
                foreach (string r in sharedRoots)
                {
                    try { if (Directory.Exists(r) && Directory.GetFileSystemEntries(r).Length == 0) Directory.Delete(r); } catch { }
                }
                sharedRoots.Clear();
            }
        }

        // Đọc các file .err/.log mà ODA có thể để lại
        static string ReadDiagnostics(string work)
        {
            var sb = new StringBuilder();
            try
            {
                foreach (string f in Directory.GetFiles(work, "*", SearchOption.AllDirectories))
                {
                    string ext = Path.GetExtension(f).ToLowerInvariant();
                    if (ext == ".dwg" || ext == ".dxf" || ext == ".dxb") continue;
                    string t;
                    try { t = File.ReadAllText(f); } catch { continue; }
                    t = t.Replace("\r", " ").Replace("\n", " ").Trim();
                    if (t.Length == 0) continue;
                    if (sb.Length > 0) sb.Append(" | ");
                    sb.Append(t);
                    if (sb.Length > 400) break;
                }
            }
            catch { }
            string s = sb.ToString();
            return s.Length > 400 ? s.Substring(0, 400) + "…" : s;
        }

        public static string FreeName(string path)
        {
            string dir = Path.GetDirectoryName(path);
            string name = Path.GetFileNameWithoutExtension(path);
            string ext = Path.GetExtension(path);
            for (int k = 1; ; k++)
            {
                string p = Path.Combine(dir, name + " (" + k + ")" + ext);
                if (!File.Exists(p)) return p;
            }
        }

        static void DeleteDir(string dir)
        {
            for (int attempt = 0; attempt < 6; attempt++)
            {
                try
                {
                    if (Directory.Exists(dir)) Directory.Delete(dir, true);
                    return;
                }
                catch { Thread.Sleep(500); }
            }
        }
    }

    class DbListView : ListView
    {
        public DbListView() { DoubleBuffered = true; }
    }

    // ------------------------------------------------------------------
    //  Hộp thoại khi file đích đã tồn tại
    // ------------------------------------------------------------------
    static class ConflictDialog
    {
        // 1 = ghi đè, 2 = bỏ qua, 3 = lưu bản mới (1), 0 = hủy
        public static int Ask(IWin32Window owner, Font font, int count, List<string> examples)
        {
            int result = 0;
            using (var f = new Form())
            {
                f.Text = "File đích đã tồn tại";
                f.Font = font;
                f.AutoScaleMode = AutoScaleMode.Dpi;
                f.FormBorderStyle = FormBorderStyle.FixedDialog;
                f.MinimizeBox = false;
                f.MaximizeBox = false;
                f.ShowInTaskbar = false;
                f.StartPosition = FormStartPosition.CenterParent;
                f.AutoSize = true;
                f.AutoSizeMode = AutoSizeMode.GrowAndShrink;

                var tl = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Padding = new Padding(14), Dock = DockStyle.Fill };
                var l1 = new Label
                {
                    AutoSize = true, MaximumSize = new Size(620, 0),
                    Text = string.Format("Có {0} file kết quả đã có sẵn ở nơi lưu, ví dụ:", count)
                };
                var l2 = new Label
                {
                    AutoSize = true, MaximumSize = new Size(620, 0), ForeColor = Color.DimGray,
                    Margin = new Padding(14, 6, 3, 10),
                    Text = string.Join("\n", examples.ToArray()) + (count > examples.Count ? "\n…" : "")
                };
                var l3 = new Label { AutoSize = true, Text = "Bạn muốn xử lý các file này thế nào?" };
                var fl = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 12, 0, 0) };
                Button b1 = new Button { Text = "Ghi đè", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
                Button b2 = new Button { Text = "Bỏ qua, giữ file cũ", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
                Button b3 = new Button { Text = "Lưu thêm bản mới: tên (1)", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
                Button b4 = new Button { Text = "Hủy", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
                b1.Click += delegate { result = 1; f.Close(); };
                b2.Click += delegate { result = 2; f.Close(); };
                b3.Click += delegate { result = 3; f.Close(); };
                b4.Click += delegate { result = 0; f.Close(); };
                f.CancelButton = b4;
                fl.Controls.AddRange(new Control[] { b1, b2, b3, b4 });
                tl.Controls.Add(l1, 0, 0);
                tl.Controls.Add(l2, 0, 1);
                tl.Controls.Add(l3, 0, 2);
                tl.Controls.Add(fl, 0, 3);
                f.Controls.Add(tl);
                f.ShowDialog(owner);
            }
            return result;
        }
    }

    // ------------------------------------------------------------------
    //  Cửa sổ chính
    // ------------------------------------------------------------------
    class MainForm : Form
    {
        const int COL_NO = 0, COL_NAME = 1, COL_DIR = 2, COL_SIZE = 3, COL_STATE = 4, COL_TIME = 5, COL_SRC = 6;

        static readonly Color Accent = Color.FromArgb(0, 99, 177);
        static readonly Color OkColor = Color.FromArgb(0, 128, 0);
        static readonly Color ErrColor = Color.FromArgb(196, 0, 0);

        readonly Settings cfg;
        readonly List<Job> jobs = new List<Job>();
        readonly Dictionary<string, Job> jobIndex = new Dictionary<string, Job>(StringComparer.OrdinalIgnoreCase);

        DbListView lv;
        Panel dropHint;
        TextBox txtLog, txtOut, txtOda;
        ComboBox cboMode, cboVer, cboConflict;
        NumericUpDown numThreads;
        CheckBox chkSame, chkKeep, chkSub, chkAudit, chkOpen;
        Button btnAddFiles, btnAddFolder, btnRemoveSel, btnRemoveDone, btnClear, btnStart, btnStop, btnBrowseOut, btnOpenOut, btnBrowseOda;
        LinkLabel lnkOda;
        Label lblOdaWarn, lblSummary;
        ProgressBar progress;
        TableLayoutPanel opt;
        FlowLayoutPanel toolbar;
        System.Windows.Forms.Timer uiTimer;
        ToolTip tips;
        float dpi = 1f;

        // trạng thái lượt chạy
        volatile bool cancelRequested;
        bool running;
        readonly object runLock = new object();
        List<Job> runJobs = new List<Job>();
        readonly List<Thread> workers = new List<Thread>();
        int runNext, activeWorkers, runFinished;
        DateTime runStart;
        string runOda, runVer, runOpenDir;
        bool runAudit;

        // tham số dòng lệnh
        bool autoStart, exitWhenDone, closing;
        readonly List<string> startupPaths = new List<string>();

        public MainForm(string[] args)
        {
            cfg = Settings.Load();
            ParseArgs(args ?? new string[0]);
            BuildUi();
            LoadSettingsToUi();
            Log("Sẵn sàng. Kéo thả file .dwg / .dxf (hoặc cả thư mục) vào danh sách phía trên.");
            if (startupPaths.Count > 0) AddPaths(startupPaths);
        }

        void ParseArgs(string[] args)
        {
            foreach (string a in args)
            {
                if (!a.StartsWith("--")) { startupPaths.Add(a); continue; }
                string k = a, v = "";
                int i = a.IndexOf('=');
                if (i > 0) { k = a.Substring(0, i); v = a.Substring(i + 1); }
                switch (k.ToLowerInvariant())
                {
                    case "--start": autoStart = true; break;
                    case "--exit-when-done": exitWhenDone = true; break;
                    case "--oda": cfg.OdaPath = v; break;
                    case "--out": cfg.OutDir = v; cfg.SameAsSource = false; break;
                    case "--same-folder": cfg.SameAsSource = true; break;
                    case "--flat": cfg.KeepStructure = false; break;
                    case "--keep-structure": cfg.KeepStructure = true; break;
                    case "--mode":
                        cfg.Mode = v == "dwg2dxf" ? 1 : v == "dxf2dwg" ? 2 : 0; break;
                    case "--version":
                        int vi = Array.FindIndex(Oda.VersionCodes, c => string.Equals(c, v, StringComparison.OrdinalIgnoreCase));
                        if (vi >= 0) cfg.Version = vi;
                        break;
                    case "--conflict":
                        cfg.Conflict = v == "overwrite" ? 1 : v == "skip" ? 2 : v == "rename" ? 3 : 0; break;
                    case "--threads":
                        int n; if (int.TryParse(v, out n)) cfg.Threads = n; break;
                }
            }
        }

        // ---------------------------------------------------------- UI
        Label L(string text)
        {
            return new Label { Text = text, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 8, 3) };
        }

        Button MkButton(string text, EventHandler onClick)
        {
            var b = new Button { Text = text, AutoSize = true, Padding = new Padding(6, 2, 6, 2), Margin = new Padding(0, 0, 6, 0), UseVisualStyleBackColor = true };
            b.Click += onClick;
            return b;
        }

        int S(int px) { return (int)Math.Round(px * dpi); }

        void BuildUi()
        {
            try { using (var g = Graphics.FromHwnd(IntPtr.Zero)) dpi = g.DpiX / 96f; } catch { dpi = 1f; }

            SuspendLayout();
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Segoe UI", 9.75F);
            Text = "Chuyển đổi hàng loạt DWG ↔ DXF";
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(980, 700);
            MinimumSize = new Size(820, 600);
            AllowDrop = true;
            KeyPreview = true;
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            tips = new ToolTip { AutoPopDelay = 15000 };

            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 7, Padding = new Padding(10, 8, 10, 10) };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // tiêu đề
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // thanh công cụ
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 74));    // danh sách
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 26));    // nhật ký
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // tùy chọn
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // tiến trình
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));       // nút chạy

            // --- tiêu đề
            var header = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, ColumnCount = 1, Margin = new Padding(0, 0, 0, 2) };
            header.Controls.Add(new Label
            {
                Text = "Chuyển đổi hàng loạt DWG ↔ DXF", AutoSize = true,
                Font = new Font("Segoe UI", 14F, FontStyle.Bold), ForeColor = Accent, Margin = new Padding(0)
            }, 0, 0);
            header.Controls.Add(new Label
            {
                Text = "Kéo thả file .dwg / .dxf hoặc cả thư mục vào danh sách. Tên bản vẽ giữ nguyên, chỉ đổi đuôi file.",
                AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(1, 2, 0, 0)
            }, 0, 1);

            // --- thanh công cụ
            toolbar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true, Margin = new Padding(0, 6, 0, 4) };
            btnAddFiles = MkButton("+ Thêm file…", delegate { AddFilesDialog(); });
            btnAddFolder = MkButton("+ Thêm thư mục…", delegate { AddFolderDialog(); });
            btnRemoveSel = MkButton("Xóa mục chọn", delegate { RemoveSelected(); });
            btnRemoveDone = MkButton("Xóa mục đã xong", delegate { RemoveWhere(j => j.State == JobState.Done); });
            btnClear = MkButton("Xóa tất cả", delegate { RemoveWhere(j => true); });
            chkSub = new CheckBox { Text = "Quét cả thư mục con khi thêm thư mục", AutoSize = true, Margin = new Padding(10, 6, 3, 3) };
            toolbar.Controls.AddRange(new Control[] { btnAddFiles, btnAddFolder, btnRemoveSel, btnRemoveDone, btnClear, chkSub });

            // --- danh sách + vùng thả
            var listHost = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0, 2, 0, 6) };
            lv = new DbListView
            {
                Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, HideSelection = false,
                AllowDrop = true, ShowItemToolTips = true, Visible = false
            };
            lv.Columns.Add("#", S(46), HorizontalAlignment.Right);
            lv.Columns.Add("Tên bản vẽ", S(250));
            lv.Columns.Add("Chiều", S(110));
            lv.Columns.Add("Dung lượng", S(88), HorizontalAlignment.Right);
            lv.Columns.Add("Trạng thái", S(200));
            lv.Columns.Add("Thời gian", S(72), HorizontalAlignment.Right);
            lv.Columns.Add("Thư mục gốc", S(380));
            dropHint = new Panel { Dock = DockStyle.Fill, AllowDrop = true, BackColor = Color.FromArgb(246, 249, 253), Cursor = Cursors.Hand };
            dropHint.Paint += PaintDropHint;
            dropHint.Resize += delegate { dropHint.Invalidate(); };
            dropHint.Click += delegate { if (!running) AddFilesDialog(); };
            listHost.Controls.Add(lv);
            listHost.Controls.Add(dropHint);
            foreach (Control c in new Control[] { this, lv, dropHint })
            {
                c.DragEnter += OnDragEnter;
                c.DragOver += OnDragEnter;
                c.DragDrop += OnDragDrop;
            }
            lv.KeyDown += OnListKeyDown;
            lv.DoubleClick += delegate { Job j = SelectedJobs().FirstOrDefault(); if (j != null) RevealJob(j); };
            lv.ContextMenuStrip = BuildContextMenu();

            // --- nhật ký
            txtLog = new TextBox
            {
                Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                BackColor = Color.White, Margin = new Padding(0, 0, 0, 8), Font = new Font("Segoe UI", 9F)
            };

            // --- tùy chọn
            opt = new TableLayoutPanel
            {
                Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 4, BackColor = Color.FromArgb(244, 246, 249),
                Padding = new Padding(8, 6, 8, 6), Margin = new Padding(0, 0, 0, 8)
            };
            opt.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            opt.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));
            opt.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            opt.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));

            cboMode = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(3, 3, 14, 3) };
            cboMode.Items.AddRange(new object[] { "Tự động theo đuôi file: DWG → DXF và DXF → DWG", "Chỉ DWG → DXF", "Chỉ DXF → DWG" });
            cboMode.SelectedIndexChanged += delegate { foreach (Job j in jobs) UpdateItem(j); };
            cboVer = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
            cboVer.Items.AddRange(Oda.VersionNames);
            tips.SetToolTip(cboVer, "AutoCAD 2018 đến các bản mới nhất đều dùng chung định dạng 2018.\nChọn bản cũ hơn nếu người nhận dùng AutoCAD đời cũ.");
            opt.Controls.Add(L("Chiều chuyển đổi:"), 0, 0);
            opt.Controls.Add(cboMode, 1, 0);
            opt.Controls.Add(L("Lưu theo phiên bản:"), 2, 0);
            opt.Controls.Add(cboVer, 3, 0);

            var outRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = new Padding(0) };
            outRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            outRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            outRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            txtOut = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(3, 4, 6, 3) };
            btnBrowseOut = MkButton("Chọn…", delegate { BrowseOut(); });
            btnOpenOut = MkButton("Mở", delegate { string d = txtOut.Text.Trim(); if (Directory.Exists(d)) OpenFolder(d, null); });
            outRow.Controls.Add(txtOut, 0, 0);
            outRow.Controls.Add(btnBrowseOut, 1, 0);
            outRow.Controls.Add(btnOpenOut, 2, 0);
            opt.Controls.Add(L("Thư mục lưu:"), 0, 1);
            opt.Controls.Add(outRow, 1, 1);
            opt.SetColumnSpan(outRow, 3);

            var flow1 = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0) };
            chkSame = new CheckBox { Text = "Lưu ngay cạnh file gốc (không dùng thư mục lưu)", AutoSize = true, Margin = new Padding(3, 3, 18, 3) };
            chkSame.CheckedChanged += delegate { UpdateOutEnabled(); };
            chkKeep = new CheckBox { Text = "Giữ cấu trúc thư mục con (khi thêm cả thư mục)", AutoSize = true };
            tips.SetToolTip(chkKeep, "Bật: thêm thư mục \"Dự án A\" sẽ tạo lại đúng cây thư mục \"Dự án A\\...\" trong thư mục lưu.\nTắt: tất cả bản vẽ được lưu chung vào một thư mục.");
            flow1.Controls.AddRange(new Control[] { chkSame, chkKeep });
            opt.Controls.Add(flow1, 1, 2);
            opt.SetColumnSpan(flow1, 3);

            cboConflict = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Margin = new Padding(3, 3, 14, 3) };
            cboConflict.Items.AddRange(new object[] { "Hỏi tôi trước khi chạy", "Ghi đè", "Bỏ qua, giữ file cũ", "Lưu thêm bản mới: tên (1)" });
            numThreads = new NumericUpDown { Minimum = 1, Maximum = 16, Width = S(64), Anchor = AnchorStyles.Left };
            tips.SetToolTip(numThreads, "Chạy nhiều file song song cho nhanh.\nFile rất nặng (vài trăm MB) nên để 1–2 cho đỡ tốn RAM.");
            opt.Controls.Add(L("Khi file đích đã có:"), 0, 3);
            opt.Controls.Add(cboConflict, 1, 3);
            opt.Controls.Add(L("Số file chạy cùng lúc:"), 2, 3);
            opt.Controls.Add(numThreads, 3, 3);

            var odaRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = new Padding(0) };
            odaRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            odaRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            odaRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            txtOda = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(3, 4, 6, 3) };
            txtOda.TextChanged += delegate { UpdateOdaWarn(); };
            btnBrowseOda = MkButton("Chọn…", delegate { BrowseOda(); });
            lnkOda = new LinkLabel { Text = "Tải miễn phí", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(4, 6, 3, 3) };
            lnkOda.LinkClicked += delegate { OpenUrl(Oda.DownloadUrl); };
            odaRow.Controls.Add(txtOda, 0, 0);
            odaRow.Controls.Add(btnBrowseOda, 1, 0);
            odaRow.Controls.Add(lnkOda, 2, 0);
            opt.Controls.Add(L("ODA File Converter:"), 0, 4);
            opt.Controls.Add(odaRow, 1, 4);
            opt.SetColumnSpan(odaRow, 3);

            var flow2 = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0) };
            chkAudit = new CheckBox { Text = "Kiểm tra và sửa lỗi bản vẽ khi chuyển (Audit)", AutoSize = true, Margin = new Padding(3, 3, 18, 3) };
            chkOpen = new CheckBox { Text = "Mở thư mục lưu khi xong", AutoSize = true, Margin = new Padding(3, 3, 18, 3) };
            lblOdaWarn = new Label
            {
                AutoSize = true, ForeColor = ErrColor, Margin = new Padding(3, 4, 3, 3),
                Text = "Chưa tìm thấy ODA File Converter – bấm “Tải miễn phí”, cài đặt, rồi bấm “Chọn…” hoặc mở lại app."
            };
            flow2.Controls.AddRange(new Control[] { chkAudit, chkOpen, lblOdaWarn });
            opt.Controls.Add(flow2, 1, 5);
            opt.SetColumnSpan(flow2, 3);

            // --- tiến trình
            progress = new ProgressBar { Dock = DockStyle.Fill, Height = S(20), Margin = new Padding(0, 0, 0, 6) };

            // --- hàng nút chạy
            var actions = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = new Padding(0) };
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            lblSummary = new Label { AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = Color.FromArgb(60, 60, 60) };
            btnStop = new Button { Text = "Dừng", AutoSize = true, Padding = new Padding(12, 4, 12, 4), Margin = new Padding(0, 0, 8, 0), Enabled = false };
            btnStop.Click += delegate { RequestStop(); };
            btnStart = new Button
            {
                Text = "Bắt đầu chuyển đổi", AutoSize = true, Padding = new Padding(16, 5, 16, 5), Margin = new Padding(0),
                Font = new Font("Segoe UI", 10.5F, FontStyle.Bold), ForeColor = Color.White, BackColor = Accent,
                FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand
            };
            btnStart.FlatAppearance.BorderSize = 0;
            btnStart.EnabledChanged += delegate { btnStart.BackColor = btnStart.Enabled ? Accent : Color.FromArgb(160, 175, 190); };
            btnStart.Click += delegate { StartRun(); };
            actions.Controls.Add(lblSummary, 0, 0);
            actions.Controls.Add(btnStop, 1, 0);
            actions.Controls.Add(btnStart, 2, 0);

            root.Controls.Add(header, 0, 0);
            root.Controls.Add(toolbar, 0, 1);
            root.Controls.Add(listHost, 0, 2);
            root.Controls.Add(txtLog, 0, 3);
            root.Controls.Add(opt, 0, 4);
            root.Controls.Add(progress, 0, 5);
            root.Controls.Add(actions, 0, 6);
            Controls.Add(root);

            uiTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            uiTimer.Tick += delegate { OnTimerTick(); };

            Load += delegate { FitToScreen(); };
            Shown += delegate { if (autoStart) StartRun(); };
            FormClosing += OnFormClosing;
            ResumeLayout(true);
        }

        void FitToScreen()
        {
            try
            {
                Rectangle wa = Screen.FromControl(this).WorkingArea;
                if (Width > wa.Width) { Width = wa.Width; Left = wa.Left; }
                if (Height > wa.Height) { Height = wa.Height; Top = wa.Top; }
                if (Top < wa.Top) Top = wa.Top;
            }
            catch { }
        }

        ContextMenuStrip BuildContextMenu()
        {
            var ctx = new ContextMenuStrip();
            ToolStripItem miSrc = ctx.Items.Add("Mở thư mục chứa file gốc", null, delegate
            {
                Job j = SelectedJobs().FirstOrDefault();
                if (j != null) OpenFolder(Path.GetDirectoryName(j.Source), j.Source);
            });
            ToolStripItem miOut = ctx.Items.Add("Mở thư mục chứa file đã chuyển", null, delegate
            {
                Job j = SelectedJobs().FirstOrDefault();
                if (j != null && j.OutPath != null && File.Exists(j.OutPath)) OpenFolder(Path.GetDirectoryName(j.OutPath), j.OutPath);
            });
            ctx.Items.Add(new ToolStripSeparator());
            ToolStripItem miStop = ctx.Items.Add("Dừng file đang chạy này", null, delegate
            {
                foreach (Job j in SelectedJobs()) if (j.State == JobState.Running) j.KillRequested = true;
                Log("Đang dừng file được chọn…");
            });
            ToolStripItem miRetry = ctx.Items.Add("Đặt lại để chạy lại", null, delegate
            {
                foreach (Job j in SelectedJobs()) { j.State = JobState.Waiting; j.Message = ""; j.Note = ""; j.Seconds = -1; UpdateItem(j); }
                UpdateSummary();
            });
            ToolStripItem miRemove = ctx.Items.Add("Xóa khỏi danh sách", null, delegate { RemoveSelected(); });
            ctx.Opening += delegate(object s, System.ComponentModel.CancelEventArgs e)
            {
                var sel = SelectedJobs();
                if (sel.Count == 0) { e.Cancel = true; return; }
                Job first = sel[0];
                miSrc.Enabled = true;
                miOut.Enabled = first.OutPath != null && File.Exists(first.OutPath);
                miStop.Enabled = running && sel.Any(j => j.State == JobState.Running);
                miRetry.Enabled = !running;
                miRemove.Enabled = !running;
            };
            return ctx;
        }

        void PaintDropHint(object sender, PaintEventArgs e)
        {
            var p = (Panel)sender;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new Rectangle(S(6), S(6), p.ClientSize.Width - S(13), p.ClientSize.Height - S(13));
            if (r.Width < 40 || r.Height < 40) return;
            using (var pen = new Pen(Color.FromArgb(120, 160, 210), 2f * dpi))
            {
                pen.DashStyle = DashStyle.Dash;
                g.DrawRectangle(pen, r);
            }
            using (var big = new Font(Font.FontFamily, 13f, FontStyle.Bold))
            {
                string t1 = "Kéo thả file DWG / DXF hoặc cả thư mục vào đây";
                string t2 = "hoặc bấm vào khung này để chọn file  ·  thêm bao nhiêu file cũng được, không giới hạn dung lượng";
                int h1 = TextRenderer.MeasureText(t1, big).Height;
                int h2 = TextRenderer.MeasureText(t2, Font).Height;
                int top = r.Top + (r.Height - h1 - h2 - S(8)) / 2;
                TextRenderer.DrawText(g, t1, big, new Rectangle(r.Left, top, r.Width, h1), Accent,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.NoPrefix);
                TextRenderer.DrawText(g, t2, Font, new Rectangle(r.Left + S(10), top + h1 + S(8), r.Width - S(20), h2 * 2), Color.DimGray,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
            }
        }

        void LoadSettingsToUi()
        {
            cboMode.SelectedIndex = Clamp(cfg.Mode, 0, cboMode.Items.Count - 1);
            cboVer.SelectedIndex = Clamp(cfg.Version, 0, cboVer.Items.Count - 1);
            cboConflict.SelectedIndex = Clamp(cfg.Conflict, 0, cboConflict.Items.Count - 1);
            int defThreads = Math.Min(4, Math.Max(1, Environment.ProcessorCount / 2));
            numThreads.Value = Clamp(cfg.Threads > 0 ? cfg.Threads : defThreads, 1, 16);
            txtOut.Text = cfg.OutDir;
            chkSame.Checked = cfg.SameAsSource;
            chkKeep.Checked = cfg.KeepStructure;
            chkSub.Checked = cfg.IncludeSub;
            chkAudit.Checked = cfg.Audit;
            chkOpen.Checked = cfg.OpenWhenDone;
            string oda = cfg.OdaPath;
            if (string.IsNullOrEmpty(oda) || !File.Exists(oda))
            {
                string found = Program.IsWindows ? Oda.Find() : null;
                if (found != null) oda = found;
            }
            txtOda.Text = oda ?? "";
            UpdateOutEnabled();
            UpdateOdaWarn();
            UpdateHint();
            UpdateSummary();
        }

        void SaveUiToSettings()
        {
            cfg.Mode = cboMode.SelectedIndex;
            cfg.Version = cboVer.SelectedIndex;
            cfg.Conflict = cboConflict.SelectedIndex;
            cfg.Threads = (int)numThreads.Value;
            cfg.OutDir = txtOut.Text.Trim();
            cfg.SameAsSource = chkSame.Checked;
            cfg.KeepStructure = chkKeep.Checked;
            cfg.IncludeSub = chkSub.Checked;
            cfg.Audit = chkAudit.Checked;
            cfg.OpenWhenDone = chkOpen.Checked;
            cfg.OdaPath = txtOda.Text.Trim();
        }

        static int Clamp(int v, int lo, int hi) { return v < lo ? lo : v > hi ? hi : v; }

        void UpdateOutEnabled()
        {
            bool on = !chkSame.Checked;
            txtOut.Enabled = on;
            btnBrowseOut.Enabled = on;
            btnOpenOut.Enabled = on;
        }

        void UpdateOdaWarn()
        {
            string p = txtOda.Text.Trim();
            lblOdaWarn.Visible = p.Length == 0 || !File.Exists(p);
        }

        void UpdateHint()
        {
            bool empty = jobs.Count == 0;
            dropHint.Visible = empty;
            lv.Visible = !empty;
        }

        // ---------------------------------------------------------- nhật ký
        void Log(string msg)
        {
            string line = DateTime.Now.ToString("HH:mm:ss") + "  " + msg + Environment.NewLine;
            if (txtLog.TextLength > 300000) txtLog.Text = txtLog.Text.Substring(txtLog.TextLength - 150000);
            txtLog.AppendText(line);
            if (exitWhenDone) Console.Write(line);
        }

        // ---------------------------------------------------------- thêm / xóa file
        static string ExtOf(string path)
        {
            string e = Path.GetExtension(path).ToUpperInvariant();
            return e == ".DWG" ? "DWG" : e == ".DXF" ? "DXF" : null;
        }

        void OnDragEnter(object sender, DragEventArgs e)
        {
            e.Effect = !running && e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        }

        void OnDragDrop(object sender, DragEventArgs e)
        {
            var files = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (files != null && files.Length > 0)
                BeginInvoke(new MethodInvoker(delegate { AddPaths(files); }));   // trả Explorer về ngay
        }

        void AddFilesDialog()
        {
            using (var d = new OpenFileDialog())
            {
                d.Title = "Chọn bản vẽ DWG / DXF";
                d.Multiselect = true;
                d.Filter = "Bản vẽ CAD (*.dwg;*.dxf)|*.dwg;*.dxf|DWG (*.dwg)|*.dwg|DXF (*.dxf)|*.dxf|Tất cả (*.*)|*.*";
                if (d.ShowDialog(this) == DialogResult.OK) AddPaths(d.FileNames);
            }
        }

        void AddFolderDialog()
        {
            using (var d = new FolderBrowserDialog())
            {
                d.Description = "Chọn thư mục chứa bản vẽ (.dwg / .dxf)";
                d.ShowNewFolderButton = false;
                if (d.ShowDialog(this) == DialogResult.OK) AddPaths(new[] { d.SelectedPath });
            }
        }

        void AddPaths(IEnumerable<string> paths)
        {
            if (running) { Log("Đang chuyển đổi – hãy đợi xong (hoặc bấm Dừng) rồi mới thêm file."); return; }
            int added = 0, dup = 0, ignored = 0;
            var newItems = new List<ListViewItem>();
            Cursor old = Cursor;
            Cursor = Cursors.WaitCursor;
            try
            {
                foreach (string raw in paths)
                {
                    string p;
                    try { p = Path.GetFullPath(raw); } catch { ignored++; continue; }
                    if (Directory.Exists(p))
                    {
                        string trimmed = p.Length > 3 ? p.TrimEnd('\\', '/') : p;
                        string baseDir = Path.GetDirectoryName(trimmed) ?? trimmed;
                        foreach (string f in EnumerateCad(trimmed, chkSub.Checked))
                            TryAdd(f, baseDir, newItems, ref added, ref dup);
                    }
                    else if (File.Exists(p))
                    {
                        if (ExtOf(p) != null) TryAdd(p, null, newItems, ref added, ref dup);
                        else ignored++;
                    }
                    else ignored++;
                }
            }
            finally { Cursor = old; }

            if (newItems.Count > 0)
            {
                lv.BeginUpdate();
                lv.Items.AddRange(newItems.ToArray());
                lv.EndUpdate();
            }
            UpdateHint();
            UpdateSummary();
            string msg = "Đã thêm " + added + " bản vẽ.";
            if (dup > 0) msg += " " + dup + " file đã có sẵn trong danh sách.";
            if (ignored > 0) msg += " Bỏ qua " + ignored + " mục không phải DWG/DXF.";
            Log(msg);
        }

        void TryAdd(string file, string baseDir, List<ListViewItem> newItems, ref int added, ref int dup)
        {
            if (jobIndex.ContainsKey(file)) { dup++; return; }
            var j = new Job { Source = file, BaseDir = baseDir, SrcExt = ExtOf(file) };
            try { j.Size = new FileInfo(file).Length; } catch { }
            jobs.Add(j);
            jobIndex[file] = j;
            newItems.Add(MakeItem(j, jobs.Count));
            added++;
        }

        static List<string> EnumerateCad(string root, bool recursive)
        {
            var result = new List<string>();
            var stack = new Stack<string>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                string d = stack.Pop();
                string[] files = new string[0], dirs = new string[0];
                try { files = Directory.GetFiles(d); } catch { }
                Array.Sort(files, StringComparer.OrdinalIgnoreCase);
                foreach (string f in files) if (ExtOf(f) != null) result.Add(f);
                if (!recursive) continue;
                try { dirs = Directory.GetDirectories(d); } catch { }
                Array.Sort(dirs, StringComparer.OrdinalIgnoreCase);
                for (int i = dirs.Length - 1; i >= 0; i--)
                    if (!Path.GetFileName(dirs[i]).StartsWith(Oda.TempPrefix)) stack.Push(dirs[i]);
            }
            return result;
        }

        List<Job> SelectedJobs()
        {
            var list = new List<Job>();
            foreach (ListViewItem it in lv.SelectedItems) list.Add((Job)it.Tag);
            return list;
        }

        void RemoveSelected()
        {
            if (running) return;
            var sel = new HashSet<Job>(SelectedJobs());
            if (sel.Count == 0) return;
            RemoveWhere(j => sel.Contains(j));
        }

        void RemoveWhere(Func<Job, bool> pred)
        {
            if (running) return;
            var keep = jobs.Where(j => !pred(j)).ToList();
            if (keep.Count == jobs.Count) return;
            jobs.Clear();
            jobs.AddRange(keep);
            jobIndex.Clear();
            lv.BeginUpdate();
            lv.Items.Clear();
            var items = new List<ListViewItem>();
            for (int i = 0; i < jobs.Count; i++)
            {
                jobIndex[jobs[i].Source] = jobs[i];
                jobs[i].Item.Text = (i + 1).ToString();
                items.Add(jobs[i].Item);
            }
            lv.Items.AddRange(items.ToArray());
            lv.EndUpdate();
            UpdateHint();
            UpdateSummary();
        }

        void OnListKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Delete) { RemoveSelected(); e.Handled = true; }
            else if (e.Control && e.KeyCode == Keys.A)
            {
                lv.BeginUpdate();
                foreach (ListViewItem it in lv.Items) it.Selected = true;
                lv.EndUpdate();
                e.Handled = true;
            }
        }

        // ---------------------------------------------------------- hiển thị
        ListViewItem MakeItem(Job j, int no)
        {
            var it = new ListViewItem(no.ToString());
            for (int c = 1; c <= COL_SRC; c++) it.SubItems.Add("");
            it.SubItems[COL_NAME].Text = Path.GetFileName(j.Source);
            it.SubItems[COL_SIZE].Text = FormatSize(j.Size);
            it.SubItems[COL_SRC].Text = Path.GetDirectoryName(j.Source);
            it.Tag = j;
            j.Item = it;
            UpdateItem(j);
            return it;
        }

        string TargetFor(string srcExt)
        {
            int mode = cboMode.SelectedIndex;
            if (srcExt == "DWG") return mode == 2 ? null : "DXF";
            if (srcExt == "DXF") return mode == 1 ? null : "DWG";
            return null;
        }

        void UpdateItem(Job j)
        {
            ListViewItem it = j.Item;
            if (it == null) return;
            string t = TargetFor(j.SrcExt);
            it.SubItems[COL_DIR].Text = t == null ? j.SrcExt + " (không đổi)" : j.SrcExt + " → " + t;
            it.SubItems[COL_STATE].Text = StateText(j);
            it.SubItems[COL_TIME].Text = TimeText(j);
            it.ForeColor = j.State == JobState.Done ? OkColor
                         : j.State == JobState.Error ? ErrColor
                         : j.State == JobState.Running ? Accent
                         : (j.State == JobState.Skipped || j.State == JobState.Stopped) ? Color.Gray
                         : SystemColors.WindowText;
            var tip = new StringBuilder(j.Source);
            if (j.OutPath != null && (j.State == JobState.Done || j.State == JobState.Running))
                tip.Append("\n→ ").Append(j.OutPath);
            if (j.Note.Length > 0) tip.Append("\n").Append(j.Note);
            if (j.Message.Length > 0) tip.Append("\n").Append(j.Message);
            it.ToolTipText = tip.ToString();
        }

        static string StateText(Job j)
        {
            switch (j.State)
            {
                case JobState.Waiting: return "Chờ";
                case JobState.Running: return "Đang chuyển…";
                case JobState.Done: return j.Message.Length > 0 ? "Xong (có cảnh báo)" : "Xong";
                case JobState.Skipped: return "Bỏ qua – " + j.Message;
                case JobState.Error: return "Lỗi – " + j.Message;
                case JobState.Stopped: return j.Message.Length > 0 ? j.Message : "Đã dừng";
            }
            return "";
        }

        static string TimeText(Job j)
        {
            if (j.State == JobState.Running) return FormatSecs((DateTime.Now - j.Started).TotalSeconds);
            return j.Seconds >= 0 ? FormatSecs(j.Seconds) : "";
        }

        static string FormatSecs(double s)
        {
            if (s < 60) return s.ToString("0.0") + " s";
            var ts = TimeSpan.FromSeconds(s);
            return ts.TotalHours >= 1 ? ((int)ts.TotalHours) + ":" + ts.ToString("mm\\:ss") : ts.ToString("m\\:ss");
        }

        static string FormatSize(long b)
        {
            if (b < 1024) return b + " B";
            double v = b / 1024.0;
            string[] u = { "KB", "MB", "GB", "TB" };
            int i = 0;
            while (v >= 1024 && i < u.Length - 1) { v /= 1024; i++; }
            return v.ToString(v < 10 ? "0.0" : "0") + " " + u[i];
        }

        void UpdateSummary()
        {
            int done = 0, err = 0, skip = 0;
            long bytes = 0;
            foreach (Job j in jobs)
            {
                bytes += j.Size;
                if (j.State == JobState.Done) done++;
                else if (j.State == JobState.Error) err++;
                else if (j.State == JobState.Skipped) skip++;
            }
            string s = jobs.Count + " bản vẽ · " + FormatSize(bytes);
            if (done > 0) s += " · Xong " + done;
            if (err > 0) s += " · Lỗi " + err;
            if (skip > 0) s += " · Bỏ qua " + skip;
            if (running)
                s += "   |   Đang chạy " + runFinished + "/" + runJobs.Count + " · " + FormatSecs((DateTime.Now - runStart).TotalSeconds);
            lblSummary.Text = s;
        }

        void OnTimerTick()
        {
            foreach (Job j in runJobs)
                if (j.State == JobState.Running && j.Item != null) j.Item.SubItems[COL_TIME].Text = TimeText(j);
            UpdateSummary();
        }

        // ---------------------------------------------------------- chọn thư mục / mở
        void BrowseOut()
        {
            using (var d = new FolderBrowserDialog())
            {
                d.Description = "Chọn thư mục lưu toàn bộ bản vẽ sau khi chuyển đổi";
                d.ShowNewFolderButton = true;
                if (Directory.Exists(txtOut.Text.Trim())) d.SelectedPath = txtOut.Text.Trim();
                if (d.ShowDialog(this) == DialogResult.OK) txtOut.Text = d.SelectedPath;
            }
        }

        void BrowseOda()
        {
            using (var d = new OpenFileDialog())
            {
                d.Title = "Chọn ODAFileConverter.exe";
                d.Filter = "ODA File Converter|ODAFileConverter*.exe|Chương trình (*.exe)|*.exe";
                string cur = txtOda.Text.Trim();
                if (File.Exists(cur)) d.InitialDirectory = Path.GetDirectoryName(cur);
                else if (Directory.Exists(@"C:\Program Files\ODA")) d.InitialDirectory = @"C:\Program Files\ODA";
                if (d.ShowDialog(this) == DialogResult.OK) txtOda.Text = d.FileName;
            }
        }

        static void OpenFolder(string dir, string selectFile)
        {
            if (!Program.IsWindows) return;
            try
            {
                if (selectFile != null && File.Exists(selectFile))
                    Process.Start("explorer.exe", "/select,\"" + selectFile + "\"");
                else if (Directory.Exists(dir))
                    Process.Start("explorer.exe", "\"" + dir + "\"");
            }
            catch { }
        }

        static void OpenUrl(string url)
        {
            try { Process.Start(url); } catch { }
        }

        void RevealJob(Job j)
        {
            if (j.OutPath != null && File.Exists(j.OutPath)) OpenFolder(Path.GetDirectoryName(j.OutPath), j.OutPath);
            else OpenFolder(Path.GetDirectoryName(j.Source), j.Source);
        }

        // ---------------------------------------------------------- lập kế hoạch & chạy
        bool PlanRun(out List<Job> plan)
        {
            plan = new List<Job>();
            bool same = chkSame.Checked, keep = chkKeep.Checked;
            string outRoot = txtOut.Text.Trim();
            if (!same)
            {
                if (outRoot.Length == 0)
                {
                    MessageBox.Show(this, "Hãy chọn thư mục lưu bản vẽ (nút “Chọn…”), hoặc tích “Lưu ngay cạnh file gốc”.",
                        Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
                try { outRoot = Path.GetFullPath(outRoot); Directory.CreateDirectory(outRoot); }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Không tạo/mở được thư mục lưu:\n" + ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
            }

            var candidates = jobs.Where(j => j.State != JobState.Done).ToList();
            if (candidates.Count == 0)
            {
                MessageBox.Show(this, "Tất cả bản vẽ trong danh sách đã chuyển xong.\nMuốn chuyển lại: chọn dòng → chuột phải → “Đặt lại để chạy lại”.",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }

            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (Job j in jobs)
                if (j.State == JobState.Done && j.OutPath != null) used.Add(j.OutPath);

            int renamedDup = 0;
            foreach (Job j in candidates)
            {
                j.Note = "";
                j.Overwrite = false;
                string target = TargetFor(j.SrcExt);
                if (target == null)
                {
                    j.State = JobState.Skipped; j.Message = "không thuộc chiều chuyển đổi đang chọn"; j.OutPath = null;
                    UpdateItem(j);
                    continue;
                }
                if (!File.Exists(j.Source))
                {
                    j.State = JobState.Error; j.Message = "không tìm thấy file gốc (đã bị xóa/đổi tên?)";
                    UpdateItem(j);
                    continue;
                }
                j.Target = target;
                string dir;
                if (same) dir = Path.GetDirectoryName(j.Source);
                else if (keep && j.BaseDir != null) dir = Path.Combine(outRoot, RelativeDir(j));
                else dir = outRoot;
                string name = Path.GetFileNameWithoutExtension(j.Source);
                string ext = "." + target.ToLowerInvariant();
                string outPath = Path.Combine(dir, name + ext);
                if (used.Contains(outPath))
                {
                    for (int k = 2; ; k++)
                    {
                        string cand = Path.Combine(dir, name + " (" + k + ")" + ext);
                        if (!used.Contains(cand) && !File.Exists(cand)) { outPath = cand; break; }
                    }
                    j.Note = "Trùng tên với bản vẽ khác trong danh sách → lưu thành “" + Path.GetFileName(outPath) + "”";
                    renamedDup++;
                }
                used.Add(outPath);
                j.OutPath = outPath;
                j.State = JobState.Waiting;
                j.Message = "";
                plan.Add(j);
            }

            // file đích đã tồn tại trên ổ đĩa
            var existing = plan.Where(j => File.Exists(j.OutPath)).ToList();
            if (existing.Count > 0)
            {
                int policy = cboConflict.SelectedIndex;   // 0 hỏi, 1 ghi đè, 2 bỏ qua, 3 bản mới
                if (policy == 0)
                {
                    var ex = existing.Take(6).Select(j => j.OutPath).ToList();
                    policy = ConflictDialog.Ask(this, Font, existing.Count, ex);
                    if (policy == 0) { foreach (Job j in candidates) UpdateItem(j); return false; }
                }
                foreach (Job j in existing)
                {
                    if (policy == 1) j.Overwrite = true;
                    else if (policy == 2)
                    {
                        j.State = JobState.Skipped; j.Message = "đã có file đích, giữ file cũ";
                        plan.Remove(j);
                    }
                    else
                    {
                        string np = j.OutPath;
                        string d = Path.GetDirectoryName(np), n = Path.GetFileNameWithoutExtension(np), e = Path.GetExtension(np);
                        for (int k = 1; ; k++)
                        {
                            string cand = Path.Combine(d, n + " (" + k + ")" + e);
                            if (!used.Contains(cand) && !File.Exists(cand)) { np = cand; break; }
                        }
                        used.Add(np);
                        j.OutPath = np;
                        j.Note = "Đã có file cùng tên → lưu thành “" + Path.GetFileName(np) + "”";
                    }
                }
            }

            foreach (Job j in candidates) UpdateItem(j);
            if (renamedDup > 0)
                Log(renamedDup + " bản vẽ trùng tên (khác thư mục) sẽ được thêm số (2), (3)… để không ghi đè lên nhau. "
                    + (keep ? "" : "Mẹo: bật “Giữ cấu trúc thư mục con” để giữ nguyên tên."));
            runOpenDir = same ? (plan.Count > 0 ? Path.GetDirectoryName(plan[0].OutPath) : null) : outRoot;
            return true;
        }

        static string RelativeDir(Job j)
        {
            string dir = Path.GetDirectoryName(j.Source) ?? "";
            string b = j.BaseDir ?? "";
            if (b.Length > 0 && dir.StartsWith(b, StringComparison.OrdinalIgnoreCase))
                return dir.Substring(b.Length).TrimStart('\\', '/');
            return "";
        }

        void StartRun()
        {
            if (running) return;
            string oda = txtOda.Text.Trim();
            if (oda.Length == 0 || !File.Exists(oda))
            {
                MessageBox.Show(this,
                    "Chưa có ODA File Converter (công cụ chuyển đổi miễn phí mà app này dùng).\n\n" +
                    "1. Bấm “Tải miễn phí” để tải và cài đặt.\n" +
                    "2. Mở lại app (app tự tìm), hoặc bấm “Chọn…” và chỉ tới ODAFileConverter.exe\n" +
                    "   (thường nằm trong C:\\Program Files\\ODA\\ODAFileConverter …).",
                    Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (jobs.Count == 0)
            {
                MessageBox.Show(this, "Danh sách đang trống. Hãy kéo thả bản vẽ vào trước.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            List<Job> plan;
            if (!PlanRun(out plan)) return;
            SaveUiToSettings();
            if (!exitWhenDone) cfg.Save();
            UpdateSummary();
            if (plan.Count == 0)
            {
                Log("Không có bản vẽ nào cần chuyển.");
                if (exitWhenDone) Close();
                return;
            }

            runJobs = plan;
            runNext = 0;
            runFinished = 0;
            cancelRequested = false;
            runOda = oda;
            runVer = Oda.VersionCodes[Math.Max(0, cboVer.SelectedIndex)];
            runAudit = chkAudit.Checked;
            foreach (Job j in plan) { j.KillRequested = false; j.Seconds = -1; UpdateItem(j); }
            progress.Maximum = plan.Count;
            progress.Value = 0;
            running = true;
            SetRunningUi(true);
            runStart = DateTime.Now;

            int n = Math.Max(1, Math.Min((int)numThreads.Value, plan.Count));
            activeWorkers = n;
            Log("Bắt đầu chuyển " + plan.Count + " bản vẽ · " + n + " file cùng lúc · lưu theo " + cboVer.Text + ".");
            workers.Clear();
            for (int i = 0; i < n; i++)
            {
                var t = new Thread(WorkerLoop) { IsBackground = true, Name = "convert-" + i };
                workers.Add(t);
                t.Start();
            }
            uiTimer.Start();
            UpdateSummary();
        }

        void WorkerLoop()
        {
            while (true)
            {
                Job job = null;
                lock (runLock)
                {
                    if (!cancelRequested && runNext < runJobs.Count) job = runJobs[runNext++];
                }
                if (job == null) break;
                job.State = JobState.Running;
                job.Message = "";
                job.Started = DateTime.Now;
                Post(delegate { UpdateItem(job); });
                Oda.Convert(job, runOda, runVer, runAudit, () => cancelRequested);
                job.Seconds = (DateTime.Now - job.Started).TotalSeconds;
                Post(delegate { OnJobFinished(job); });
            }
            if (Interlocked.Decrement(ref activeWorkers) == 0) Post(OnRunFinished);
        }

        void Post(MethodInvoker a)
        {
            try { if (!IsDisposed && IsHandleCreated) BeginInvoke(a); } catch { }
        }

        void OnJobFinished(Job j)
        {
            UpdateItem(j);
            runFinished++;
            progress.Value = Math.Min(runFinished, progress.Maximum);
            string name = Path.GetFileName(j.Source);
            switch (j.State)
            {
                case JobState.Done:
                    Log("OK    " + name + "  →  " + j.OutPath + "  (" + FormatSecs(j.Seconds) + ")" + (j.Message.Length > 0 ? "  [" + j.Message + "]" : ""));
                    break;
                case JobState.Error:
                    Log("LỖI  " + name + ": " + j.Message);
                    break;
                case JobState.Stopped:
                    Log("Dừng  " + name);
                    break;
            }
            UpdateSummary();
        }

        void OnRunFinished()
        {
            Oda.CleanupSharedRoots();
            if (closing) return;
            uiTimer.Stop();
            running = false;
            SetRunningUi(false);
            int ok = runJobs.Count(j => j.State == JobState.Done);
            int err = runJobs.Count(j => j.State == JobState.Error);
            int notRun = runJobs.Count(j => j.State == JobState.Waiting || j.State == JobState.Stopped);
            foreach (Job j in runJobs) UpdateItem(j);
            string msg = (cancelRequested ? "Đã dừng: " : "Hoàn tất: ") + ok + " thành công, " + err + " lỗi" + (notRun > 0 ? ", " + notRun + " chưa chạy/đã dừng" : "") +
                         ". Thời gian " + FormatSecs((DateTime.Now - runStart).TotalSeconds) + ".";
            Log(msg);
            UpdateSummary();
            if (exitWhenDone)
            {
                foreach (Job j in jobs)
                    Console.WriteLine("RESULT|" + j.State + "|" + j.Source + "|" + (j.OutPath ?? "") + "|" + j.Message + "|" + j.Note);
                Close();
                return;
            }
            if (chkOpen.Checked && ok > 0 && !cancelRequested && runOpenDir != null) OpenFolder(runOpenDir, null);
            MessageBox.Show(this,
                msg + (err > 0 ? "\n\nRê chuột vào dòng báo lỗi để xem chi tiết. Muốn thử lại: chọn dòng → chuột phải → “Đặt lại để chạy lại”." : ""),
                Text, MessageBoxButtons.OK, err > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        void RequestStop()
        {
            if (!running) return;
            cancelRequested = true;
            btnStop.Enabled = false;
            Log("Đang dừng… (các file đang chạy dở sẽ bị hủy, file gốc không bị ảnh hưởng)");
        }

        void SetRunningUi(bool r)
        {
            btnStart.Enabled = !r;
            btnStop.Enabled = r;
            toolbar.Enabled = !r;
            opt.Enabled = !r;
            dropHint.Cursor = r ? Cursors.Default : Cursors.Hand;
        }

        void OnFormClosing(object sender, FormClosingEventArgs e)
        {
            if (running)
            {
                if (!exitWhenDone && MessageBox.Show(this, "Đang chuyển đổi. Dừng lại và thoát?", Text,
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                {
                    e.Cancel = true;
                    return;
                }
                closing = true;
                cancelRequested = true;
                foreach (Thread t in workers) t.Join(15000);
                running = false;
                Oda.CleanupSharedRoots();
            }
            if (!exitWhenDone)
            {
                SaveUiToSettings();
                cfg.Save();
            }
        }
    }
}
