using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Youth Ignite 2026 - Event Slide Restyler")]
[assembly: AssemblyDescription("100% Offline PPTX, PDF & DOCX Event Slide Restyler with Ultra-Dim High-Contrast Templates.")]
[assembly: AssemblyProduct("Youth Ignite 2026 Event Slide Restyler")]
[assembly: AssemblyCompany("Youth Ignite Media Team")]
[assembly: AssemblyCopyright("Youth Ignite 2026 - Momentum in Motion: UNSTOPPABLE")]
[assembly: AssemblyVersion("1.3.1.0")]
[assembly: AssemblyFileVersion("1.3.1.0")]

namespace YouthIgniteSlideRestylerApp
{
    static class Program
    {
        private static Mutex _mutex;

        [STAThread]
        static void Main()
        {
            bool createdNew;
            _mutex = new Mutex(true, "Local\\YouthIgnite2026_SlideRestyler_SingleInstance", out createdNew);
            if (!createdNew)
            {
                MessageBox.Show(
                    "Youth Ignite 2026 Event Slide Restyler is already running.\nCheck your taskbar for the open window.",
                    "Youth Ignite 2026 - Slide Restyler",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
                return;
            }

            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new LauncherForm());

            try { _mutex.ReleaseMutex(); } catch { }
            _mutex.Dispose();
        }
    }

    sealed class EmbeddedRestylerServer : IDisposable
    {
        private readonly TcpListener _listener;
        private readonly Dictionary<string, byte[]> _assets;
        private readonly Dictionary<string, string> _mimes;
        private readonly object _diskLock = new object();
        private volatile bool _running = true;

        public int Port { get; private set; }
        public string BaseUrl { get { return "http://127.0.0.1:" + Port; } }
        public string DataDir { get; private set; }
        private string StateFile { get { return Path.Combine(DataDir, "restyler-state.json"); } }

        public EmbeddedRestylerServer()
        {
            DataDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "YouthIgnite2026SlideRestyler"
            );
            Directory.CreateDirectory(DataDir);

            _assets = LoadEmbeddedAssets();
            _mimes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { ".html", "text/html; charset=utf-8" },
                { ".css", "text/css; charset=utf-8" },
                { ".js", "application/javascript; charset=utf-8" },
                { ".png", "image/png" },
                { ".jpg", "image/jpeg" },
                { ".ico", "image/x-icon" },
                { ".woff2", "font/woff2" },
                { ".ttf", "font/ttf" },
                { ".svg", "image/svg+xml" },
                { ".json", "application/json; charset=utf-8" },
            };

            _listener = new TcpListener(IPAddress.Loopback, 0);
            _listener.Start();
            Port = ((IPEndPoint)_listener.LocalEndpoint).Port;

            Thread t = new Thread(AcceptLoop);
            t.IsBackground = true;
            t.Start();
        }

        private static Dictionary<string, byte[]> LoadEmbeddedAssets()
        {
            var dict = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            Assembly asm = Assembly.GetExecutingAssembly();
            foreach (string resName in asm.GetManifestResourceNames())
            {
                using (Stream s = asm.GetManifestResourceStream(resName))
                {
                    if (s == null) continue;
                    using (MemoryStream ms = new MemoryStream())
                    {
                        s.CopyTo(ms);
                        string norm = resName.Replace('\\', '/').TrimStart('/');
                        dict[norm] = ms.ToArray();
                    }
                }
            }
            return dict;
        }

        private void AcceptLoop()
        {
            while (_running)
            {
                try
                {
                    TcpClient client = _listener.AcceptTcpClient();
                    ThreadPool.QueueUserWorkItem(_ => HandleClient(client));
                }
                catch
                {
                    if (!_running) break;
                }
            }
        }

        private void HandleClient(TcpClient client)
        {
            using (client)
            using (NetworkStream ns = client.GetStream())
            {
                try
                {
                    client.ReceiveTimeout = 30000;
                    client.SendTimeout = 30000;

                    MemoryStream headerBuf = new MemoryStream();
                    byte[] tmp = new byte[8192];
                    int headerEnd = -1;
                    while (headerEnd < 0)
                    {
                        int n = ns.Read(tmp, 0, tmp.Length);
                        if (n <= 0) return;
                        headerBuf.Write(tmp, 0, n);
                        byte[] arr = headerBuf.ToArray();
                        for (int i = 0; i <= arr.Length - 4; i++)
                        {
                            if (arr[i] == 13 && arr[i + 1] == 10 && arr[i + 2] == 13 && arr[i + 3] == 10)
                            {
                                headerEnd = i;
                                break;
                            }
                        }
                        if (headerBuf.Length > 65536) return;
                    }

                    byte[] allRead = headerBuf.ToArray();
                    string headerText = Encoding.ASCII.GetString(allRead, 0, headerEnd);
                    int bodyStart = headerEnd + 4;
                    int extraLen = allRead.Length - bodyStart;

                    string[] lines = headerText.Split(new[] { "\r\n" }, StringSplitOptions.None);
                    if (lines.Length == 0) return;
                    string[] parts = lines[0].Split(' ');
                    if (parts.Length < 2) return;
                    string method = parts[0].ToUpperInvariant();
                    string path = parts[1];
                    int qIdx = path.IndexOf('?');
                    if (qIdx >= 0) path = path.Substring(0, qIdx);

                    long contentLength = 0;
                    for (int i = 1; i < lines.Length; i++)
                    {
                        int col = lines[i].IndexOf(':');
                        if (col > 0)
                        {
                            string hn = lines[i].Substring(0, col).Trim();
                            string hv = lines[i].Substring(col + 1).Trim();
                            if (hn.Equals("Content-Length", StringComparison.OrdinalIgnoreCase))
                                long.TryParse(hv, out contentLength);
                        }
                    }

                    if (path == "/api/health")
                    {
                        SendResponse(ns, 200, "application/json; charset=utf-8", Encoding.UTF8.GetBytes("{\"ok\":true,\"desktop\":true}"));
                        return;
                    }

                    if (path == "/api/state" && method == "GET")
                    {
                        byte[] data = Encoding.UTF8.GetBytes("null");
                        lock (_diskLock)
                        {
                            if (File.Exists(StateFile)) data = File.ReadAllBytes(StateFile);
                        }
                        SendResponse(ns, 200, "application/json; charset=utf-8", data);
                        return;
                    }

                    if (path == "/api/state" && method == "POST")
                    {
                        if (contentLength > 25 * 1024 * 1024)
                        {
                            SendResponse(ns, 413, "text/plain", Encoding.UTF8.GetBytes("Too large"));
                            return;
                        }
                        byte[] body = ReadExactBody(ns, allRead, bodyStart, extraLen, (int)contentLength);
                        lock (_diskLock)
                        {
                            string tmpFile = StateFile + ".tmp";
                            File.WriteAllBytes(tmpFile, body);
                            if (File.Exists(StateFile)) File.Delete(StateFile);
                            File.Move(tmpFile, StateFile);
                        }
                        SendResponse(ns, 200, "application/json; charset=utf-8", Encoding.UTF8.GetBytes("{\"ok\":true}"));
                        return;
                    }

                    string rel = path.TrimStart('/');
                    if (string.IsNullOrEmpty(rel)) rel = "index.html";
                    byte[] asset;
                    if (!_assets.TryGetValue(rel, out asset))
                    {
                        SendResponse(ns, 404, "text/plain; charset=utf-8", Encoding.UTF8.GetBytes("Not Found: " + rel));
                        return;
                    }

                    string ext = Path.GetExtension(rel);
                    string mime = _mimes.ContainsKey(ext) ? _mimes[ext] : "application/octet-stream";
                    SendResponse(ns, 200, mime, asset);
                }
                catch { }
            }
        }

        private static byte[] ReadExactBody(NetworkStream ns, byte[] init, int bodyStart, int extraLen, int contentLength)
        {
            using (MemoryStream ms = new MemoryStream(Math.Max(0, contentLength)))
            {
                int written = 0;
                if (extraLen > 0)
                {
                    int w = Math.Min(extraLen, contentLength);
                    ms.Write(init, bodyStart, w);
                    written += w;
                }
                byte[] buf = new byte[16384];
                while (written < contentLength)
                {
                    int n = ns.Read(buf, 0, Math.Min(buf.Length, contentLength - written));
                    if (n <= 0) break;
                    ms.Write(buf, 0, n);
                    written += n;
                }
                return ms.ToArray();
            }
        }

        private static void SendResponse(NetworkStream ns, int code, string mime, byte[] body)
        {
            string status = code == 200 ? "OK" : (code == 404 ? "Not Found" : "Error");
            string head = "HTTP/1.1 " + code + " " + status + "\r\n" +
                          "Content-Type: " + mime + "\r\n" +
                          "Content-Length: " + body.Length + "\r\n" +
                          "Cache-Control: no-store\r\n" +
                          "X-Content-Type-Options: nosniff\r\n" +
                          "Connection: close\r\n\r\n";
            byte[] hb = Encoding.ASCII.GetBytes(head);
            ns.Write(hb, 0, hb.Length);
            ns.Write(body, 0, body.Length);
        }

        public void Dispose()
        {
            _running = false;
            try { _listener.Stop(); } catch { }
        }
    }

    sealed class LauncherForm : Form
    {
        private readonly EmbeddedRestylerServer _server;

        public LauncherForm()
        {
            _server = new EmbeddedRestylerServer();

            Text = "Youth Ignite 2026 - Event Slide Restyler (Offline)";
            Size = new Size(460, 270);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(8, 12, 19);
            ForeColor = Color.White;

            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            Label title = new Label
            {
                Text = "YOUTH IGNITE 2026 · SLIDE RESTYLER",
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                ForeColor = Color.FromArgb(255, 138, 66),
                AutoSize = true,
                Location = new Point(24, 22)
            };

            Label sub = new Label
            {
                Text = "100% Offline PPTX, PDF & DOCX Event Slide Restyler\nUltra-Dim Background · Auto Multi-Slide Camp Sorter\nRunning locally at: " + _server.BaseUrl,
                Font = new Font("Segoe UI", 9.5f),
                ForeColor = Color.FromArgb(196, 210, 228),
                Size = new Size(405, 68),
                Location = new Point(24, 56)
            };

            Button btnOpen = new Button
            {
                Text = "Open Slide Restyler Studio",
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                BackColor = Color.FromArgb(255, 107, 26),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Size = new Size(215, 42),
                Location = new Point(24, 140),
                Cursor = Cursors.Hand
            };
            btnOpen.FlatAppearance.BorderSize = 0;
            btnOpen.Click += (s, e) => OpenStudioWindow();

            Button btnFolder = new Button
            {
                Text = "Saved Data Folder",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(20, 30, 44),
                ForeColor = Color.FromArgb(112, 232, 255),
                FlatStyle = FlatStyle.Flat,
                Size = new Size(175, 42),
                Location = new Point(250, 140),
                Cursor = Cursors.Hand
            };
            btnFolder.FlatAppearance.BorderColor = Color.FromArgb(8, 196, 232);
            btnFolder.Click += (s, e) => { try { Process.Start("explorer.exe", _server.DataDir); } catch { } };

            Label foot = new Label
            {
                Text = "Keep this small window open while using the Slide Restyler.",
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(135, 152, 175),
                AutoSize = true,
                Location = new Point(24, 200)
            };

            Controls.AddRange(new Control[] { title, sub, btnOpen, btnFolder, foot });

            Shown += (s, e) => OpenStudioWindow();
            FormClosing += (s, e) => _server.Dispose();
        }

        private void OpenStudioWindow()
        {
            string url = _server.BaseUrl + "/index.html";
            string profileDir = Path.Combine(_server.DataDir, "AppProfile");
            Directory.CreateDirectory(profileDir);

            string[] browsers = new[]
            {
                @"C:\Program Files\Google\Chrome\Application\chrome.exe",
                @"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Microsoft\Edge\Application\msedge.exe"
            };

            foreach (string exe in browsers)
            {
                if (File.Exists(exe))
                {
                    try
                    {
                        string args = string.Format(
                            "--app=\"{0}\" --user-data-dir=\"{1}\" --no-first-run --no-default-browser-check --disable-sync --window-size=1380,860",
                            url, profileDir
                        );
                        Process.Start(new ProcessStartInfo(exe, args) { UseShellExecute = false });
                        return;
                    }
                    catch { }
                }
            }

            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
        }
    }
}
