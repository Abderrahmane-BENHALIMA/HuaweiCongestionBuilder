# Setup.ps1 -- creates + builds BuildCongestion.exe (v1.0.6)
# (c) 2026 Abderrahmane BENHALIMA -- BH & Core Transport Planning Engineer
$ErrorActionPreference = 'Stop'
$root = Join-Path (Get-Location) 'BuildCongestion'
New-Item -ItemType Directory -Force -Path $root | Out-Null
Set-Location $root

function W($name, $text) { [IO.File]::WriteAllText((Join-Path $PWD $name), $text, (New-Object Text.UTF8Encoding $true)) }

# ---------------------------------------------------------------
# Generate app.ico
# ---------------------------------------------------------------
Write-Host "Generating app.ico..." -ForegroundColor Cyan
Add-Type -AssemblyName System.Drawing | Out-Null

function New-SatelliteIcon {
    param([string]$OutPath)
    $sizes = @(16, 32, 48, 64, 128, 256)
    $pngs = New-Object System.Collections.ArrayList

    foreach ($s in $sizes) {
        $bmp = New-Object System.Drawing.Bitmap($s, $s)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.Clear([System.Drawing.Color]::Transparent)

        $f = $s / 64.0
        $red   = [System.Drawing.Color]::FromArgb(0xE3, 0x06, 0x13)
        $white = [System.Drawing.Color]::White

        $redBrush = New-Object System.Drawing.SolidBrush($red)
        $m = 2 * $f
        $g.FillEllipse($redBrush, $m, $m, ($s - 2*$m), ($s - 2*$m))
        $redBrush.Dispose()

        $dishPen = New-Object System.Drawing.Pen($white, [float](5.0 * $f))
        $dishPen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
        $dishPen.EndCap   = [System.Drawing.Drawing2D.LineCap]::Round
        $g.DrawArc($dishPen, (14*$f), (30*$f), (36*$f), (20*$f), 0, 180)
        $dishPen.Dispose()

        $wb = New-Object System.Drawing.SolidBrush($white)
        $g.FillEllipse($wb, (29*$f), (22*$f), (6*$f), (6*$f))
        $wb.Dispose()

        $wavePen = New-Object System.Drawing.Pen($white, [float](2.2 * $f))
        $wavePen.StartCap = [System.Drawing.Drawing2D.LineCap]::Round
        $wavePen.EndCap   = [System.Drawing.Drawing2D.LineCap]::Round
        $g.DrawArc($wavePen, (24*$f), (12*$f), (16*$f), (16*$f), 200, 140)
        $g.DrawArc($wavePen, (18*$f),  (6*$f), (28*$f), (28*$f), 210, 120)
        $wavePen.Dispose()

        $g.Dispose()

        $ms = New-Object System.IO.MemoryStream
        $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
        [void]$pngs.Add($ms.ToArray())
        $ms.Dispose()
    }

    $fs = [System.IO.File]::Create($OutPath)
    $bw = New-Object System.IO.BinaryWriter($fs)

    $bw.Write([UInt16]0)
    $bw.Write([UInt16]1)
    $bw.Write([UInt16]$sizes.Count)

    $offset = 6 + 16 * $sizes.Count
    for ($i = 0; $i -lt $sizes.Count; $i++) {
        $sz = $sizes[$i]
        $w  = if ($sz -eq 256) { 0 } else { $sz }
        $h  = if ($sz -eq 256) { 0 } else { $sz }
        $bw.Write([Byte]$w)
        $bw.Write([Byte]$h)
        $bw.Write([Byte]0)
        $bw.Write([Byte]0)
        $bw.Write([UInt16]1)
        $bw.Write([UInt16]32)
        $bw.Write([UInt32]$pngs[$i].Length)
        $bw.Write([UInt32]$offset)
        $offset += $pngs[$i].Length
    }
    for ($i = 0; $i -lt $sizes.Count; $i++) { $bw.Write($pngs[$i]) }

    $bw.Close(); $fs.Close()
}

try {
    New-SatelliteIcon -OutPath (Join-Path $PWD 'app.ico')
    Write-Host "  app.ico created ($((Get-Item app.ico).Length) bytes)" -ForegroundColor Green
} catch {
    Write-Host "  ICO generation failed: $($_.Exception.Message)" -ForegroundColor Yellow
}

# ---------------------------------------------------------------
# Program.cs -- version 1.0.6
# ---------------------------------------------------------------
Write-Host "Writing Program.cs" -ForegroundColor Cyan
W 'Program.cs' @'
using System;
using System.Reflection;
using System.Windows.Forms;

[assembly: AssemblyTitle("Build Congestion - Huawei PM Reporting")]
[assembly: AssemblyProduct("Congestion Huawei")]
[assembly: AssemblyCompany("Abderrahmane BENHALIMA")]
[assembly: AssemblyCopyright("(c) 2026 Abderrahmane BENHALIMA - All rights reserved")]
[assembly: AssemblyVersion("1.0.6.0")]
[assembly: AssemblyFileVersion("1.0.6.0")]

namespace BuildCongestion {
    internal static class Program {
        [STAThread] static void Main() {
            try {
                System.Net.ServicePointManager.SecurityProtocol =
                    (System.Net.SecurityProtocolType)3072 | (System.Net.SecurityProtocolType)768;
            } catch {
                try {
                    System.Net.ServicePointManager.SecurityProtocol =
                        (System.Net.SecurityProtocolType)3072;
                } catch { }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            try { Updater.Check(true); } catch { }

            Application.Run(new MainForm());
        }

        public static void CheckForUpdatesInteractive() {
            Updater.Check(false);
        }
    }
}
'@

# ---------------------------------------------------------------
# Updater.cs
# ---------------------------------------------------------------
Write-Host "Writing Updater.cs" -ForegroundColor Cyan
W 'Updater.cs' @'
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace BuildCongestion {
    public class UpdateInfo {
        public Version Version;
        public string TagName = "";
        public string ReleaseName = "";
        public string ReleaseNotes = "";
        public string DownloadUrl = "";
        public bool HasUpdate = false;
    }

    public static class Updater {

        static Updater() {
            try {
                ServicePointManager.SecurityProtocol =
                    (SecurityProtocolType)3072 | (SecurityProtocolType)768;
            } catch {
                try { ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072; }
                catch { }
            }
            ServicePointManager.Expect100Continue = false;
            ServicePointManager.DefaultConnectionLimit = 10;
        }

        public const string GitHubUser  = "Abderrahmane-BENHALIMA";
        public const string GitHubRepo  = "HuaweiCongestionBuilder";
        public const string UserAgent   = "HuaweiCongestionBuilder-Updater/1.0";
        public const string GitHubToken = "";

        const int HttpTimeoutMs = 20000;
        const int SilentCheckIntervalHours = 24;

        static readonly Color Red       = Color.FromArgb(0xE3, 0x06, 0x13);
        static readonly Color TextDark  = Color.FromArgb(0x1A, 0x1A, 0x1A);
        static readonly Color TextMuted = Color.FromArgb(0x8A, 0x8A, 0x90);
        static readonly Color LineGrey  = Color.FromArgb(0xE8, 0xE8, 0xEC);
        static readonly Color Bg        = Color.FromArgb(0xF7, 0xF7, 0xF9);

        static string StateDir {
            get {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "BuildCongestion");
                try { if (!Directory.Exists(dir)) Directory.CreateDirectory(dir); } catch { }
                return dir;
            }
        }
        static string LastCheckFile { get { return Path.Combine(StateDir, "last_check.txt"); } }
        static string SkippedFile   { get { return Path.Combine(StateDir, "skipped_version.txt"); } }

        public static Version CurrentVersion {
            get { return Assembly.GetExecutingAssembly().GetName().Version; }
        }

        public static void Check(bool silent) {
            try {
                if (silent && !ShouldCheckNow()) return;

                UpdateInfo info = FetchLatestRelease();
                if (info == null) {
                    if (!silent) MessageBox.Show(
                        "Could not retrieve update information.\n" +
                        "Check your internet connection and try again.",
                        "Update Check", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                TouchLastCheck();

                if (!info.HasUpdate) {
                    if (!silent) MessageBox.Show(
                        "You are running the latest version (" + CurrentVersion + ").",
                        "No Updates Available", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (silent && IsSkipped(info.Version)) return;

                ShowUpdateDialog(info);
            } catch (Exception ex) {
                if (!silent) MessageBox.Show(
                    "Update check failed:\n" + ex.Message,
                    "Update Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        static bool ShouldCheckNow() {
            try {
                if (!File.Exists(LastCheckFile)) return true;
                DateTime last;
                if (!DateTime.TryParse(File.ReadAllText(LastCheckFile), out last)) return true;
                return (DateTime.Now - last).TotalHours >= SilentCheckIntervalHours;
            } catch { return true; }
        }
        static void TouchLastCheck() {
            try { File.WriteAllText(LastCheckFile, DateTime.Now.ToString("o")); } catch { }
        }
        static bool IsSkipped(Version v) {
            try {
                if (!File.Exists(SkippedFile)) return false;
                return File.ReadAllText(SkippedFile).Trim() == v.ToString();
            } catch { return false; }
        }
        static void SaveSkipped(Version v) {
            try { File.WriteAllText(SkippedFile, v.ToString()); } catch { }
        }

        static UpdateInfo FetchLatestRelease() {
            string url = "https://api.github.com/repos/" + GitHubUser + "/" + GitHubRepo + "/releases/latest";
            string json = HttpGet(url);
            if (json == null) return null;

            UpdateInfo info = new UpdateInfo();

            Match m = Regex.Match(json, "\"tag_name\"\\s*:\\s*\"([^\"]+)\"");
            if (!m.Success) return null;
            info.TagName = m.Groups[1].Value;

            m = Regex.Match(json, "\"name\"\\s*:\\s*\"((?:[^\"\\\\]|\\\\.)*)\"");
            if (m.Success) info.ReleaseName = UnescapeJson(m.Groups[1].Value);

            m = Regex.Match(json, "\"body\"\\s*:\\s*\"((?:[^\"\\\\]|\\\\.)*)\"");
            if (m.Success) info.ReleaseNotes = UnescapeJson(m.Groups[1].Value);

            m = Regex.Match(json, "\"browser_download_url\"\\s*:\\s*\"([^\"]+\\.exe)\"");
            if (!m.Success) return null;
            info.DownloadUrl = m.Groups[1].Value;

            string verStr = info.TagName.TrimStart('v', 'V');
            try { info.Version = new Version(verStr); } catch { return null; }
            info.HasUpdate = info.Version > CurrentVersion;
            return info;
        }

        static string HttpGet(string url) {
            try {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.UserAgent = UserAgent;
                req.Timeout = HttpTimeoutMs;
                req.ReadWriteTimeout = HttpTimeoutMs;
                req.Accept = "application/vnd.github+json";
                if (!string.IsNullOrEmpty(GitHubToken))
                    req.Headers["Authorization"] = "Bearer " + GitHubToken;

                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                    return sr.ReadToEnd();
            } catch { return null; }
        }

        static string UnescapeJson(string s) {
            if (string.IsNullOrEmpty(s)) return s;
            return s.Replace("\\n", "\n").Replace("\\r", "\r")
                    .Replace("\\t", "\t").Replace("\\\"", "\"")
                    .Replace("\\\\", "\\").Replace("\\/", "/");
        }

        static void ShowUpdateDialog(UpdateInfo info) {
            using (Form dlg = new Form()) {
                dlg.Text = "Update Available";
                dlg.ClientSize = new Size(520, 420);
                dlg.StartPosition = FormStartPosition.CenterScreen;
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false; dlg.MinimizeBox = false;
                dlg.BackColor = Bg; dlg.Font = new Font("Segoe UI", 9F);

                Panel head = new Panel();
                head.Dock = DockStyle.Top; head.Height = 56; head.BackColor = Red;
                Label headLbl = new Label();
                headLbl.Text = "Update Available"; headLbl.ForeColor = Color.White;
                headLbl.Font = new Font("Segoe UI Semibold", 13F, FontStyle.Bold);
                headLbl.AutoSize = true; headLbl.Location = new Point(18, 14);
                head.Controls.Add(headLbl);

                Label lblCur = new Label();
                lblCur.Text = "Your version:  " + CurrentVersion;
                lblCur.ForeColor = TextMuted; lblCur.AutoSize = true;
                lblCur.Location = new Point(18, 72);

                Label lblNew = new Label();
                lblNew.Text = "Latest version:  " + info.Version + "   (" + info.TagName + ")";
                lblNew.ForeColor = TextDark;
                lblNew.Font = new Font("Segoe UI Semibold", 9.5F, FontStyle.Bold);
                lblNew.AutoSize = true; lblNew.Location = new Point(18, 92);

                Label lblNotes = new Label();
                lblNotes.Text = "What's new:"; lblNotes.ForeColor = TextMuted;
                lblNotes.AutoSize = true; lblNotes.Location = new Point(18, 122);

                TextBox txtNotes = new TextBox();
                txtNotes.Multiline = true; txtNotes.ReadOnly = true;
                txtNotes.ScrollBars = ScrollBars.Vertical;
                txtNotes.Location = new Point(18, 144); txtNotes.Size = new Size(484, 180);
                txtNotes.BackColor = Color.White; txtNotes.BorderStyle = BorderStyle.FixedSingle;
                txtNotes.Text = string.IsNullOrEmpty(info.ReleaseNotes)
                    ? "(no release notes provided)" : info.ReleaseNotes;

                Button btnSkip = new Button();
                btnSkip.Text = "Skip This Version"; btnSkip.Size = new Size(140, 32);
                btnSkip.Location = new Point(18, 372); btnSkip.FlatStyle = FlatStyle.Flat;
                btnSkip.BackColor = Color.White; btnSkip.ForeColor = TextMuted;
                btnSkip.Font = new Font("Segoe UI", 9F);
                btnSkip.FlatAppearance.BorderColor = LineGrey;
                btnSkip.FlatAppearance.BorderSize = 1;

                Button btnLater = new Button();
                btnLater.Text = "Remind Me Later"; btnLater.Size = new Size(140, 32);
                btnLater.Location = new Point(166, 372); btnLater.FlatStyle = FlatStyle.Flat;
                btnLater.BackColor = Color.White; btnLater.ForeColor = TextDark;
                btnLater.Font = new Font("Segoe UI", 9F);
                btnLater.FlatAppearance.BorderColor = LineGrey;
                btnLater.FlatAppearance.BorderSize = 1;

                Button btnNow = new Button();
                btnNow.Text = "Install Now"; btnNow.Size = new Size(140, 32);
                btnNow.Location = new Point(362, 372); btnNow.FlatStyle = FlatStyle.Flat;
                btnNow.BackColor = Red; btnNow.ForeColor = Color.White;
                btnNow.Font = new Font("Segoe UI Semibold", 9F, FontStyle.Bold);
                btnNow.FlatAppearance.BorderSize = 0;

                DialogResult action = DialogResult.Cancel;
                btnSkip.Click  += delegate { SaveSkipped(info.Version); dlg.Close(); };
                btnLater.Click += delegate { dlg.Close(); };
                btnNow.Click   += delegate { action = DialogResult.OK; dlg.Close(); };

                dlg.Controls.Add(head); dlg.Controls.Add(lblCur); dlg.Controls.Add(lblNew);
                dlg.Controls.Add(lblNotes); dlg.Controls.Add(txtNotes);
                dlg.Controls.Add(btnSkip); dlg.Controls.Add(btnLater); dlg.Controls.Add(btnNow);

                dlg.ShowDialog();

                if (action != DialogResult.OK) return;

                string downloaded = DownloadWithProgress(info);
                if (downloaded == null) return;

                string currentExe = Application.ExecutablePath;
                string dir = Path.GetDirectoryName(currentExe);
                try {
                    string probe = Path.Combine(dir, "." + Guid.NewGuid().ToString("N") + ".tmp");
                    File.WriteAllText(probe, "x");
                    File.Delete(probe);
                } catch {
                    MessageBox.Show(
                        "Cannot write to the folder where this app is installed:\n" + dir +
                        "\n\nMove BuildCongestion.exe to a writable folder and try again.",
                        "Update Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                ApplyUpdate(downloaded, currentExe);
                Application.Exit();
            }
        }

        static string DownloadWithProgress(UpdateInfo info) {
            string destPath = Path.Combine(Path.GetTempPath(),
                "BuildCongestion_" + info.Version + "_" + Guid.NewGuid().ToString("N") + ".exe");

            Exception failure = null;
            bool success = false;

            using (Form dlg = new Form()) {
                dlg.Text = "Downloading Update";
                dlg.ClientSize = new Size(440, 150);
                dlg.StartPosition = FormStartPosition.CenterScreen;
                dlg.FormBorderStyle = FormBorderStyle.FixedDialog;
                dlg.MaximizeBox = false; dlg.MinimizeBox = false;
                dlg.ControlBox = false;
                dlg.BackColor = Bg; dlg.Font = new Font("Segoe UI", 9F);

                Label lbl = new Label();
                lbl.Text = "Downloading version " + info.Version + "...";
                lbl.ForeColor = TextDark; lbl.AutoSize = true;
                lbl.Location = new Point(20, 20);
                lbl.Font = new Font("Segoe UI Semibold", 10F, FontStyle.Bold);

                Panel bar = new Panel();
                bar.Location = new Point(20, 56); bar.Size = new Size(400, 12); bar.BackColor = LineGrey;
                Panel fill = new Panel();
                fill.Location = new Point(0, 0); fill.Size = new Size(0, 12); fill.BackColor = Red;
                bar.Controls.Add(fill);

                Label lblPct = new Label();
                lblPct.Text = "0 %"; lblPct.ForeColor = TextMuted;
                lblPct.AutoSize = true; lblPct.Location = new Point(20, 78);

                Label lblSize = new Label();
                lblSize.Text = ""; lblSize.ForeColor = TextMuted;
                lblSize.AutoSize = true; lblSize.Location = new Point(120, 78);

                dlg.Controls.Add(lbl); dlg.Controls.Add(bar);
                dlg.Controls.Add(lblPct); dlg.Controls.Add(lblSize);

                dlg.Shown += delegate {
                    ThreadPool.QueueUserWorkItem(delegate {
                        try {
                            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(info.DownloadUrl);
                            req.UserAgent = UserAgent;
                            req.Timeout = HttpTimeoutMs;
                            req.ReadWriteTimeout = HttpTimeoutMs;
                            req.AllowAutoRedirect = true;
                            req.MaximumAutomaticRedirections = 10;
                            if (!string.IsNullOrEmpty(GitHubToken))
                                req.Headers["Authorization"] = "Bearer " + GitHubToken;

                            using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                            using (Stream rs = resp.GetResponseStream())
                            using (FileStream fs = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None)) {
                                long total = resp.ContentLength;
                                byte[] buf = new byte[16384];
                                long read = 0;
                                int n;
                                while ((n = rs.Read(buf, 0, buf.Length)) > 0) {
                                    fs.Write(buf, 0, n);
                                    read += n;
                                    long r = read, tt = total;
                                    if (dlg.IsHandleCreated) dlg.BeginInvoke((MethodInvoker)delegate {
                                        int pct = (tt > 0) ? (int)((r * 100) / tt) : 0;
                                        int w = (tt > 0) ? (int)((400L * r) / tt) : 0;
                                        fill.Width = w;
                                        lblPct.Text = pct + " %";
                                        if (tt > 0) lblSize.Text = FormatSize(r) + " / " + FormatSize(tt);
                                        else lblSize.Text = FormatSize(r);
                                    });
                                }
                            }
                            success = true;
                        } catch (Exception ex) {
                            failure = ex;
                        } finally {
                            if (dlg.IsHandleCreated) dlg.BeginInvoke((MethodInvoker)delegate { dlg.Close(); });
                        }
                    });
                };

                dlg.ShowDialog();
            }

            if (failure != null) {
                MessageBox.Show("Download failed:\n" + failure.Message,
                    "Update Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                try { if (File.Exists(destPath)) File.Delete(destPath); } catch { }
                return null;
            }
            if (!success) return null;

            try {
                using (FileStream fs = new FileStream(destPath, FileMode.Open, FileAccess.Read)) {
                    int b1 = fs.ReadByte(); int b2 = fs.ReadByte();
                    if (b1 != 'M' || b2 != 'Z') throw new Exception("Downloaded file is not a valid Windows executable.");
                }
            } catch (Exception ex) {
                MessageBox.Show("Downloaded file failed validation:\n" + ex.Message,
                    "Update Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                try { File.Delete(destPath); } catch { }
                return null;
            }

            return destPath;
        }

        static string FormatSize(long bytes) {
            if (bytes < 1024) return bytes + " B";
            if (bytes < 1024 * 1024) return (bytes / 1024.0).ToString("0.0") + " KB";
            return (bytes / (1024.0 * 1024.0)).ToString("0.0") + " MB";
        }

        static void ApplyUpdate(string newExePath, string currentExePath) {
            string bat = Path.Combine(Path.GetTempPath(),
                "buildcongestion_updater_" + Guid.NewGuid().ToString("N") + ".bat");

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("@echo off");
            sb.AppendLine("setlocal");
            sb.AppendLine("title BuildCongestion Updater");
            sb.AppendLine("set \"TARGET=" + currentExePath + "\"");
            sb.AppendLine("set \"SOURCE=" + newExePath + "\"");
            sb.AppendLine("set /a TRIES=0");
            sb.AppendLine(":retry");
            sb.AppendLine("set /a TRIES+=1");
            sb.AppendLine("if %TRIES% GTR 60 goto :failed");
            sb.AppendLine("2>nul (>>\"%TARGET%\" type nul) && goto :replace");
            sb.AppendLine("ping -n 2 127.0.0.1 >nul");
            sb.AppendLine("goto :retry");
            sb.AppendLine(":replace");
            sb.AppendLine("copy /y \"%SOURCE%\" \"%TARGET%\" >nul 2>&1");
            sb.AppendLine("if errorlevel 1 (");
            sb.AppendLine("  ping -n 2 127.0.0.1 >nul");
            sb.AppendLine("  goto :retry");
            sb.AppendLine(")");
            sb.AppendLine("start \"\" \"%TARGET%\"");
            sb.AppendLine("del /q \"%SOURCE%\" >nul 2>&1");
            sb.AppendLine("(goto) 2>nul & del \"%~f0\"");
            sb.AppendLine("exit /b 0");
            sb.AppendLine(":failed");
            sb.AppendLine("echo Update failed: target file was still locked after 60 attempts.");
            sb.AppendLine("pause");
            sb.AppendLine("del \"%~f0\"");

            File.WriteAllText(bat, sb.ToString(), Encoding.Default);

            ProcessStartInfo psi = new ProcessStartInfo(bat);
            psi.WindowStyle = ProcessWindowStyle.Hidden;
            psi.UseShellExecute = true;
            Process.Start(psi);
        }
    }
}
'@

# ---------------------------------------------------------------
# WilayaData.cs
# ---------------------------------------------------------------
Write-Host "Writing WilayaData.cs" -ForegroundColor Cyan
W 'WilayaData.cs' @'
namespace BuildCongestion {
    public static class WilayaData {
        public const string Csv = @"Code,Site Code,Wilaya
1,A01,Adrar
2,A02,Chlef
3,A03,Laghouat
4,A04,Oum El Bouaghi
5,A05,Batna
6,A06,Bejaia
7,A07,Biskra
8,A08,Bechar
9,A09,Blida
10,A10,Bouira
11,A11,Tamanrasset
12,A12,Tebessa
13,A13,Tlemcen
14,A14,Tiaret
15,A15,Tizi Ouzou
16,A16,Alger
17,A17,Djelfa
18,A18,Jijel
19,A19,Setif
20,A20,Saida
21,A21,Skikda
22,A22,Sidi Bel Abbes
23,A23,Annaba
24,A24,Guelma
25,A25,Constantine
26,A26,Medea
27,A27,Mostaganem
28,A28,M'Sila
29,A29,Mascara
30,A30,Ouargla
31,A31,Oran
32,A32,El Bayadh
33,A33,Illizi
34,A34,Bordj Bou Arreridj
35,A35,Boumerdes
36,A36,El-Taref
37,A37,Tindouf
38,A38,Tissemsilt
39,A39,El Oued
40,A40,Khenchela
41,A41,Souk Ahras
42,A42,Tipaza
43,A43,Mila
44,A44,Ain Defla
45,A45,Naama
46,A46,Ain Temouchent
47,A47,Ghardaia
48,A48,Relizane
1,O01,Adrar
2,O02,Chlef
3,O03,Laghouat
4,O04,Oum El Bouaghi
5,O05,Batna
6,O06,Bejaea
7,O07,Biskra
8,O08,Bechar
9,O09,Blida
10,O10,Bouira
11,O11,Tamanrasset
12,O12,Tebessa
13,O13,Tlemcen
14,O14,Tiaret
15,O15,Tizi Ouzou
16,O16,Alger
17,O17,Djelfa
18,O18,Jijel
19,O19,Setif
20,O20,Saida
21,O21,Skikda
22,O22,Sidi Bel Abbes
23,O23,Annaba
24,O24,Guelma
25,O25,Constantine
26,O26,Medea
27,O27,Mostaganem
28,O28,M'Sila
29,O29,Mascara
30,O30,Ouargla
31,O31,Oran
32,O32,El Bayadh
33,O33,Illizi
34,O34,Bordj Bou Arreridj
35,O35,Boumerdes
36,O36,El-Taref
37,O37,Tindouf
38,O38,Tissemsilt
39,O39,El Oued
40,O40,Khenchela
41,O41,Souk Ahras
42,O42,Tipaza
43,O43,Mila
44,O44,Ain Defla
45,O45,Naama
46,O46,Ain Temouchent
47,O47,Ghardaia
48,O48,Relizane
1,C01,Adrar
2,C02,Chlef
3,C03,Laghouat
4,C04,Oum El Bouaghi
5,C05,Batna
6,C06,Bejaea
7,C07,Biskra
8,C08,Bechar
9,C09,Blida
10,C10,Bouira
11,C11,Tamanrasset
12,C12,Tebessa
13,C13,Tlemcen
14,C14,Tiaret
15,C15,Tizi Ouzou
16,C16,Alger
17,C17,Djelfa
18,C18,Jijel
19,C19,Setif
20,C20,Saida
21,C21,Skikda
22,C22,Sidi Bel Abbes
23,C23,Annaba
24,C24,Guelma
25,C25,Constantine
26,C26,Medea
27,C27,Mostaganem
28,C28,M'Sila
29,C29,Mascara
30,C30,Ouargla
31,C31,Oran
32,C32,El Bayadh
33,C33,Illizi
34,C34,Bordj Bou Arreridj
35,C35,Boumerdes
36,C36,El-Taref
37,C37,Tindouf
38,C38,Tissemsilt
39,C39,El Oued
40,C40,Khenchela
41,C41,Souk Ahras
42,C42,Tipaza
43,C43,Mila
44,C44,Ain Defla
45,C45,Naama
46,C46,Ain Temouchent
47,C47,Ghardaia
48,C48,Relizane";
    }
}
'@

# ---------------------------------------------------------------
# Core.cs
# ---------------------------------------------------------------
Write-Host "Writing Core.cs" -ForegroundColor Cyan
W 'Core.cs' @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace BuildCongestion {
    public class LinkCounter { public double BwPct; public double BwKbps; public double Drop; }
    public class LinkInfo {
        public string SourceNe=""; public string SinkNe="";
        public string SourceSite=""; public string SinkSite="";
        public string SitePairId=""; public string LinkId="";
        public string LinkName=""; public bool IsSEpla;
    }
    public class CongestionRow {
        public string Wilaya=""; public string LinkName="";
        public object BwPct; public object BwKbps; public object Drop;
        public string Range="";
        public string Rsl=""; public string CurrentModulation=""; public string UsedFrequency=""; public string UsedEquipment="";
        public string UsedBoard=""; public string CurrentCapacity="";
        public bool IsPossibleSwUpgrade;
    }
    public class CsvHint {
        public Encoding Enc; public char Sep; public int Skip;
        public CsvHint(Encoding e, char s, int k){Enc=e;Sep=s;Skip=k;}
        public bool SameAs(CsvHint o){ return o!=null && Enc.WebName==o.Enc.WebName && Sep==o.Sep && Skip==o.Skip; }
    }
    public class MlrTable {
        public string[] Headers = new string[0];
        public List<string[]> Rows = new List<string[]>();
    }
    public class WilayaIndex {
        public Dictionary<char,List<KeyValuePair<string,string>>> Site = new Dictionary<char,List<KeyValuePair<string,string>>>();
        public Dictionary<char,List<KeyValuePair<string,string>>> Code = new Dictionary<char,List<KeyValuePair<string,string>>>();
    }

    public static class Core {
        public const int LinkNameMinLen = 7;
        public static readonly string[] Ranges = { "[70%-80%]","[80%-90%]","[90%-100%]" };
        public static readonly string[] AllRanges = { "[00%-70%]","[70%-80%]","[80%-90%]","[90%-100%]" };
        public const string NaLabel = "NA";
        public const string NotRecordedLabel = "(not recorded)";
        public const double ThrKbpsThreshold = 2000000;
        public const double DropThreshold = 2;

        static readonly Regex SiteRe   = new Regex(@"^(O\d+[A-Z]\d+)", RegexOptions.IgnoreCase);
        static readonly Regex SEplaRe  = new Regex(@"S[\-_]?EPLA", RegexOptions.IgnoreCase);
        static readonly Regex NormRe   = new Regex(@"[^a-z0-9_]");

        public static string Normalize(string s){
            if (s == null) return "";
            return NormRe.Replace(s.Trim().ToLowerInvariant(), "");
        }
        public static string NormalizeSite(string ne){
            if (string.IsNullOrEmpty(ne)) return "";
            Match m = SiteRe.Match(ne.Trim());
            return m.Success ? m.Groups[1].Value.ToUpperInvariant() : "";
        }
        public static string MakeSitePairId(string a, string b){
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return "";
            return (string.CompareOrdinal(a,b) <= 0) ? (a+"|"+b) : (b+"|"+a);
        }
        public static int GetWeekStartingSunday(DateTime d){
            return CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(
                d, CalendarWeekRule.FirstDay, DayOfWeek.Sunday);
        }
        public static string DefaultFileName(int weekNum){
            return "Congestion Huawei Week " + weekNum + " (" + DateTime.Now.ToString("yyyy-MM-dd") + ")";
        }
        public static string SanitizeFileName(string name){
            if (string.IsNullOrEmpty(name)) return "";
            char[] bad = Path.GetInvalidFileNameChars();
            foreach (char c in bad) name = name.Replace(c, '_');
            return name.Trim();
        }
        public static string DetectSep(string line){
            if (line.IndexOf('\t') >= 0) return "\t";
            if (line.IndexOf(';')  >= 0) return ";";
            return ",";
        }
        public static string[] SplitCsvLine(string line, char sep){
            List<string> res = new List<string>();
            bool inQ = false; StringBuilder sb = new StringBuilder();
            for (int i=0;i<line.Length;i++){
                char c = line[i];
                if (c == '"') {
                    if (inQ && i+1 < line.Length && line[i+1]=='"'){ sb.Append('"'); i++; }
                    else inQ = !inQ;
                } else if (c == sep && !inQ){ res.Add(sb.ToString()); sb.Length=0; }
                else sb.Append(c);
            }
            res.Add(sb.ToString()); return res.ToArray();
        }
        public static Encoding[] Encodings(){
            return new Encoding[]{
                new UTF8Encoding(true), new UTF8Encoding(false),
                Encoding.Unicode, Encoding.BigEndianUnicode,
                Encoding.GetEncoding("iso-8859-1")
            };
        }
        public static readonly char[] Separators = { '\t',';',',' };
        public static readonly int[] SkipRowsOptions = { 1,0,2,3,4,5 };

        public static double? ToNumOrNull(string s){
            double v; if (string.IsNullOrEmpty(s)) return null;
            s = s.Trim().Replace("%","").Replace(" ","");
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out v)) return v;
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, out v)) return v;
            return null;
        }

        public static bool IsBelow1024QamLight(string modulation){
            string n = Normalize(modulation);
            if (n == "" || n.IndexOf("1024qamlight", StringComparison.Ordinal) >= 0) return false;
            if (n.IndexOf("bpsk", StringComparison.Ordinal) >= 0 || n.IndexOf("qpsk", StringComparison.Ordinal) >= 0) return true;
            Match m = Regex.Match(n, @"(\d+)qam");
            int qam;
            return m.Success && int.TryParse(m.Groups[1].Value, out qam) && qam < 1024;
        }

        public static string FirstAvailable(params string[] values){
            if (values == null) return "";
            foreach (string value in values) if (!string.IsNullOrWhiteSpace(value)) return value.Trim();
            return "";
        }
        public static string MaxNumericValue(string a, string b){
            double? av = ToNumOrNull(a), bv = ToNumOrNull(b);
            if (av.HasValue && bv.HasValue) return av.Value >= bv.Value ? a.Trim() : b.Trim();
            return FirstAvailable(a, b);
        }
        static int ModulationRank(string modulation){
            string n = Normalize(modulation);
            if (n.IndexOf("bpsk", StringComparison.Ordinal) >= 0) return 2;
            if (n.IndexOf("qpsk", StringComparison.Ordinal) >= 0) return 4;
            Match m = Regex.Match(n, @"(\d+)qam");
            int qam;
            return m.Success && int.TryParse(m.Groups[1].Value, out qam) ? qam : -1;
        }
        public static string MaxModulation(string a, string b){
            if (string.IsNullOrWhiteSpace(a)) return FirstAvailable(b);
            if (string.IsNullOrWhiteSpace(b)) return a.Trim();
            return ModulationRank(a) >= ModulationRank(b) ? a.Trim() : b.Trim();
        }

        static List<Dictionary<string,string>> TryRead(string path, CsvHint t, string reqNorm, out bool ok){
            ok = false;
            try {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (StreamReader sr = new StreamReader(fs, t.Enc)) {
                    List<string> lines = new List<string>(); string line; int c = 0;
                    while ((line = sr.ReadLine()) != null){ if (c++ < t.Skip) continue; lines.Add(line); }
                    if (lines.Count < 1) return null;
                    string[] hc = SplitCsvLine(lines[0], t.Sep);
                    string[] hcols = new string[hc.Length];
                    for (int i=0;i<hc.Length;i++) hcols[i] = Normalize(hc[i]);
                    bool found = false;
                    for (int i=0;i<hcols.Length;i++) if (hcols[i]==reqNorm){ found=true; break; }
                    if (!found) return null;
                    List<Dictionary<string,string>> rows = new List<Dictionary<string,string>>();
                    for (int i=1;i<lines.Count;i++){
                        if (string.IsNullOrEmpty(lines[i]) || lines[i].Trim().Length==0) continue;
                        string[] cells = SplitCsvLine(lines[i], t.Sep);
                        Dictionary<string,string> d = new Dictionary<string,string>();
                        for (int k=0;k<hcols.Length && k<cells.Length;k++) if (!d.ContainsKey(hcols[k])) d[hcols[k]] = cells[k];
                        rows.Add(d);
                    }
                    ok = true; return rows;
                }
            } catch { return null; }
        }
        public static List<Dictionary<string,string>> ReadHuaweiCsv(string path, string requiredCol, out string status, ref CsvHint hint){
            status = ""; string reqNorm = Normalize(requiredCol);
            List<CsvHint> tries = new List<CsvHint>();
            if (hint != null) tries.Add(hint);
            foreach (Encoding e in Encodings()) foreach (char s in Separators) foreach (int k in SkipRowsOptions){
                CsvHint cand = new CsvHint(e,s,k);
                if (hint != null && cand.SameAs(hint)) continue;
                tries.Add(cand);
            }
            foreach (CsvHint t in tries){
                bool ok; var rows = TryRead(path, t, reqNorm, out ok);
                if (!ok) continue;
                string sd = (t.Sep=='\t') ? "\\t" : t.Sep.ToString();
                status = "enc=" + t.Enc.WebName + ", sep='" + sd + "', skiprows=" + t.Skip + ", rows=" + rows.Count;
                hint = t; return rows;
            }
            status = "no (encoding, separator, header-line) combination matched";
            return null;
        }

        public static Dictionary<string,LinkCounter> ProcessLinkFolder(
            string label, string folder, string[] inputCols, string rxDropCol,
            Action<string> log,
            Action<int, string> progress,
            int pctStart, int pctEnd)
        {
            var empty = new Dictionary<string,LinkCounter>();
            if (!Directory.Exists(folder)){
                if (log != null) log(label + ": folder not found.");
                if (progress != null) progress(pctEnd, label + ": folder not found");
                return empty;
            }
            string[] allowed = new string[]{ "", ".csv", ".txt", ".tsv", ".dat" };
            List<string> files = new List<string>();
            string[] all = Directory.GetFiles(folder);
            Array.Sort(all, StringComparer.OrdinalIgnoreCase);
            foreach (string f in all){
                string ext = Path.GetExtension(f).ToLowerInvariant();
                for (int i=0;i<allowed.Length;i++) if (allowed[i]==ext){ files.Add(f); break; }
            }
            if (files.Count == 0){
                if (log != null) log(label + ": no data files.");
                if (progress != null) progress(pctEnd, label + ": no data files");
                return empty;
            }
            if (log != null) log(label + ": " + files.Count + " file(s) to process");
            if (progress != null) progress(pctStart, "Reading " + label + " data (0/" + files.Count + ")");

            string rn = Normalize("ResourceName");
            string txBw = Normalize("PORT_TX_BW_UTILIZATION_MAX");
            string rxBw = Normalize("PORT_RX_BW_UTILIZATION_MAX");
            string txThr = Normalize("ETH_TX_THROUGHPUT_MAX");
            string rxThr = Normalize("ETH_RX_THROUGHPUT_MAX");
            string txDrop = Normalize("TX_DROP_RATIO");
            string rxDrop = (rxDropCol != null) ? Normalize(rxDropCol) : null;

            var map = new Dictionary<string,LinkCounter>();
            CsvHint hint = null; int idx = 0;
            foreach (string path in files){
                idx++; string status;
                var rows = ReadHuaweiCsv(path, "ResourceName", out status, ref hint);
                if (rows != null){
                    foreach (var r in rows){
                        string rnVal;
                        if (!r.TryGetValue(rn, out rnVal)) continue;
                        if (string.IsNullOrEmpty(rnVal) || rnVal=="nan" || rnVal=="None") continue;
                        string s1,s2,s3,s4,s5,s6;
                        double? txBwV  = r.TryGetValue(txBw,   out s1) ? ToNumOrNull(s1) : null;
                        double? rxBwV  = r.TryGetValue(rxBw,   out s2) ? ToNumOrNull(s2) : null;
                        double? txThrV = r.TryGetValue(txThr,  out s3) ? ToNumOrNull(s3) : null;
                        double? rxThrV = r.TryGetValue(rxThr,  out s4) ? ToNumOrNull(s4) : null;
                        double? txDrV  = r.TryGetValue(txDrop, out s5) ? ToNumOrNull(s5) : null;
                        double? rxDrV  = (rxDrop != null && r.TryGetValue(rxDrop, out s6)) ? ToNumOrNull(s6) : null;
                        if (txBwV == null && rxBwV == null) continue;
                        double bwPct  = Math.Max(txBwV.HasValue ? txBwV.Value : 0, rxBwV.HasValue ? rxBwV.Value : 0);
                        double bwKbps = Math.Max(txThrV.HasValue ? txThrV.Value : 0, rxThrV.HasValue ? rxThrV.Value : 0);
                        double drop = (rxDrop == null)
                            ? (txDrV.HasValue ? txDrV.Value : 0)
                            : Math.Max(txDrV.HasValue ? txDrV.Value : 0, rxDrV.HasValue ? rxDrV.Value : 0);
                        rnVal = rnVal.Trim();
                        LinkCounter ex;
                        if (!map.TryGetValue(rnVal, out ex) || bwPct > ex.BwPct){
                            LinkCounter lc = new LinkCounter(); lc.BwPct=bwPct; lc.BwKbps=bwKbps; lc.Drop=drop;
                            map[rnVal] = lc;
                        }
                    }
                }
                if (log != null) log(label + " " + idx + "/" + files.Count + "  (" + Path.GetFileName(path) + ")");
                if (progress != null){
                    int pct = pctStart + (pctEnd - pctStart) * idx / files.Count;
                    progress(pct, "Reading " + label + " data (" + idx + "/" + files.Count + ")");
                }
            }
            if (log != null) log(label + " done: " + map.Count + " unique ResourceName(s)");
            return map;
        }

        public static MlrTable LoadMlr(string path, Action<string> log){
            if (!File.Exists(path)){ if (log != null) log("MLR not found"); return null; }
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var sr = new StreamReader(fs, Encoding.UTF8)){
                string header = null;
                for (int i=0;i<11;i++) sr.ReadLine();
                header = sr.ReadLine();
                if (header == null){ if (log != null) log("MLR has no header row"); return null; }
                char sep = DetectSep(header)[0];
                string[] hc = SplitCsvLine(header, sep);
                string[] headers = new string[hc.Length];
                for (int i=0;i<hc.Length;i++) headers[i] = hc[i].Trim();
                MlrTable t = new MlrTable(); t.Headers = headers;
                string line;
                while ((line = sr.ReadLine()) != null){
                    if (string.IsNullOrEmpty(line) || line.Trim().Length==0) continue;
                    t.Rows.Add(SplitCsvLine(line, sep));
                }
                if (log != null) log("MLR loaded: " + t.Rows.Count + " rows");
                return t;
            }
        }
        public static int FindCol(MlrTable t, params string[] cands){
            foreach (string c in cands) for (int i=0;i<t.Headers.Length;i++)
                if (string.Equals(t.Headers[i], c, StringComparison.OrdinalIgnoreCase)) return i;
            return -1;
        }
        public static string Cell(MlrTable t, int row, int col){
            if (col < 0 || row < 0 || row >= t.Rows.Count) return "";
            var r = t.Rows[row]; if (col >= r.Length) return "";
            return r[col] == null ? "" : r[col].Trim();
        }
        public static bool IsSEplaCell(string v){ return v != null && SEplaRe.IsMatch(v); }

        static void AddBucket(Dictionary<char,List<KeyValuePair<string,string>>> b, string p, string w){
            if (string.IsNullOrEmpty(p)) return;
            char k = p[0];
            if (!b.ContainsKey(k)) b[k] = new List<KeyValuePair<string,string>>();
            b[k].Add(new KeyValuePair<string,string>(p,w));
        }
        public static WilayaIndex LoadWilayasFromEmbedded(){
            WilayaIndex idx = new WilayaIndex();
            string[] lines = WilayaData.Csv.Replace("\r\n","\n").Split('\n');
            if (lines.Length < 2) return idx;
            char sep = DetectSep(lines[0])[0];
            string[] header = SplitCsvLine(lines[0], sep);
            int iCode=-1,iSite=-1,iWil=-1;
            for (int i=0;i<header.Length;i++){
                string h = header[i].Trim().ToLowerInvariant();
                if (h=="code") iCode=i; else if (h=="site code") iSite=i; else if (h=="wilaya") iWil=i;
            }
            for (int i=1;i<lines.Length;i++){
                if (string.IsNullOrEmpty(lines[i]) || lines[i].Trim().Length==0) continue;
                string[] c = SplitCsvLine(lines[i], sep);
                string w  = (iWil >=0 && iWil <c.Length) ? c[iWil].Trim()  : "";
                string sc = (iSite>=0 && iSite<c.Length) ? c[iSite].Trim() : "";
                string cc = (iCode>=0 && iCode<c.Length) ? c[iCode].Trim() : "";
                if (string.IsNullOrEmpty(w)) continue;
                AddBucket(idx.Site, sc, w); AddBucket(idx.Code, cc, w);
            }
            foreach (char k in new List<char>(idx.Site.Keys))
                idx.Site[k].Sort(delegate(KeyValuePair<string,string> a, KeyValuePair<string,string> b){ return b.Key.Length.CompareTo(a.Key.Length); });
            foreach (char k in new List<char>(idx.Code.Keys))
                idx.Code[k].Sort(delegate(KeyValuePair<string,string> a, KeyValuePair<string,string> b){ return b.Key.Length.CompareTo(a.Key.Length); });
            return idx;
        }
        public static string FindWilaya(string link, WilayaIndex idx){
            if (string.IsNullOrEmpty(link)) return "";
            char first = link[0];
            List<KeyValuePair<string,string>> sb;
            if (idx.Site.TryGetValue(first, out sb))
                foreach (var kv in sb) if (link.StartsWith(kv.Key, StringComparison.OrdinalIgnoreCase)) return kv.Value;
            List<KeyValuePair<string,string>> cb;
            if (idx.Code.TryGetValue(first, out cb))
                foreach (var kv in cb) if (link.StartsWith(kv.Key, StringComparison.OrdinalIgnoreCase)) return kv.Value;
            foreach (var bucket in idx.Site.Values) foreach (var kv in bucket) if (link.IndexOf(kv.Key, StringComparison.OrdinalIgnoreCase) >= 0) return kv.Value;
            foreach (var bucket in idx.Code.Values) foreach (var kv in bucket) if (link.IndexOf(kv.Key, StringComparison.OrdinalIgnoreCase) >= 0) return kv.Value;
            return "";
        }
        public static string RangeLabel(object v){
            if (v == null) return "";
            if (!(v is double)) return "";
            double d = (double)v; if (double.IsNaN(d)) return "";
            if (d < 70) return "[00%-70%]";
            if (d < 80) return "[70%-80%]";
            if (d < 90) return "[80%-90%]";
            return "[90%-100%]";
        }
    }
}
'@

# ---------------------------------------------------------------
# ExcelWriter.cs
# ---------------------------------------------------------------
Write-Host "Writing ExcelWriter.cs" -ForegroundColor Cyan
W 'ExcelWriter.cs' @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;

namespace BuildCongestion {
    public static class ExcelWriter {
        public static string Write(string outPath, List<CongestionRow> rows, int weekNum, Action<string> log){
            Type xlT = Type.GetTypeFromProgID("Excel.Application");
            if (xlT == null) throw new InvalidOperationException("Microsoft Excel is not installed.");
            object appObj = null, wbObj = null;
            try {
                appObj = Activator.CreateInstance(xlT);
                dynamic app = appObj;
                app.Visible = false; app.DisplayAlerts = false; app.ScreenUpdating = false;
                wbObj = app.Workbooks.Add();
                dynamic wb = wbObj;

                dynamic wsSum = wb.Worksheets.Item(1); wsSum.Name = "Summary";
                dynamic ws70  = wb.Worksheets.Add(Type.Missing, wsSum); ws70.Name = ">70%";
                dynamic wsAll = wb.Worksheets.Add(Type.Missing, ws70);  wsAll.Name = "ALL_W" + weekNum;
                dynamic wsThr = wb.Worksheets.Add(Type.Missing, wsAll); wsThr.Name = "Throughput Statistics";
                dynamic wsUpgrade = wb.Worksheets.Add(Type.Missing, wsThr); wsUpgrade.Name = "Possible SW upgradable links";

                string[] cols = { "Wilaya","Link Name","BW Utilization (%)","BW Utilization (kbps)","Drop (%)","Range (%)" };
                int nData = rows.Count;

                for (int c=0;c<cols.Length;c++) wsAll.Cells[1,c+1].Value2 = cols[c];
                dynamic hAll = wsAll.Range(wsAll.Cells[1,1], wsAll.Cells[1,6]);
                hAll.Font.Bold=true; hAll.Interior.Color=Rgb(0x37,0x56,0x23); hAll.Font.Color=Rgb(0xFF,0xFF,0xFF);

                for (int i=0;i<nData;i++){
                    CongestionRow r = rows[i]; int xl = i+2;
                    wsAll.Cells[xl,1].Value2 = r.Wilaya == null ? "" : r.Wilaya;
                    wsAll.Cells[xl,2].Value2 = r.LinkName == null ? "" : r.LinkName;
                    wsAll.Cells[xl,3].Value2 = (r.BwPct  is double) ? r.BwPct  : (object)Core.NaLabel;
                    wsAll.Cells[xl,4].Value2 = (r.BwKbps is double) ? r.BwKbps : (object)Core.NaLabel;
                    wsAll.Cells[xl,5].Value2 = (r.Drop   is double) ? r.Drop   : (object)Core.NaLabel;
                    wsAll.Cells[xl,6].Value2 = r.Range == null ? "" : r.Range;
                }
                wsAll.Cells[1,8].Value2 = "_rank_gt70";
                wsAll.Cells[1,9].Value2 = "_rank_thr";
                wsAll.Cells[1,10].Value2 = "_rank_drop";
                for (int i=0;i<nData;i++){
                    int xl = i+2;
                    string fH = (xl==2)
                        ? "=IF(OR($F2=\"[70%-80%]\",$F2=\"[80%-90%]\",$F2=\"[90%-100%]\"),1,0)"
                        : "=IF(OR($F"+xl+"=\"[70%-80%]\",$F"+xl+"=\"[80%-90%]\",$F"+xl+"=\"[90%-100%]\"),N($H"+(xl-1)+")+1,N($H"+(xl-1)+"))";
                    string fI = (xl==2) ? "=IF(N($D2)>"+Core.ThrKbpsThreshold+",1,0)"
                        : "=IF(N($D"+xl+")>"+Core.ThrKbpsThreshold+",N($I"+(xl-1)+")+1,N($I"+(xl-1)+"))";
                    string fJ = (xl==2) ? "=IF(N($E2)>"+Core.DropThreshold+",1,0)"
                        : "=IF(N($E"+xl+")>"+Core.DropThreshold+",N($J"+(xl-1)+")+1,N($J"+(xl-1)+"))";
                    wsAll.Cells[xl,8].Formula = fH;
                    wsAll.Cells[xl,9].Formula = fI;
                    wsAll.Cells[xl,10].Formula = fJ;
                }
                wsAll.Columns["H:J"].Hidden = true;
                wsAll.Columns[1].ColumnWidth = 22; wsAll.Columns[2].ColumnWidth = 48;
                wsAll.Columns[3].ColumnWidth = 18; wsAll.Columns[4].ColumnWidth = 22;
                wsAll.Columns[5].ColumnWidth = 12; wsAll.Columns[6].ColumnWidth = 14;

                List<string> wilayas = new List<string>();
                foreach (CongestionRow r in rows){
                    string w = string.IsNullOrEmpty(r.Wilaya) ? Core.NotRecordedLabel : r.Wilaya;
                    if (!wilayas.Contains(w)) wilayas.Add(w);
                }
                var cNA = new Dictionary<string,int>(); var c70 = new Dictionary<string,int>();
                var c00 = new Dictionary<string,int>(); var c80 = new Dictionary<string,int>();
                var c90 = new Dictionary<string,int>();
                foreach (string w in wilayas){ cNA[w]=0; c70[w]=0; c00[w]=0; c80[w]=0; c90[w]=0; }
                foreach (CongestionRow r in rows){
                    string w = string.IsNullOrEmpty(r.Wilaya) ? Core.NotRecordedLabel : r.Wilaya;
                    string rng = r.Range == null ? "" : r.Range;
                    if (rng == Core.NaLabel) cNA[w]++;
                    else if (rng == "[00%-70%]") c00[w]++;
                    else if (rng == "[70%-80%]") c70[w]++;
                    else if (rng == "[80%-90%]") c80[w]++;
                    else if (rng == "[90%-100%]") c90[w]++;
                }
                wilayas.Sort(delegate(string a, string b){
                    return (c70[b]+c80[b]+c90[b]).CompareTo(c70[a]+c80[a]+c90[a]);
                });

                wsSum.Cells[1,1].Value2 = "Range BW Utilization % W" + weekNum;
                wsSum.Range(wsSum.Cells[1,1], wsSum.Cells[1,5]).Merge();
                wsSum.Cells[1,1].Font.Bold = true; wsSum.Cells[1,1].Font.Size = 12;
                wsSum.Cells[1,1].Font.Color = Rgb(0xFF,0xFF,0xFF); wsSum.Cells[1,1].Interior.Color = Rgb(0x1F,0x4E,0x78);
                wsSum.Range(wsSum.Cells[1,1], wsSum.Cells[1,5]).HorizontalAlignment = -4108;

                string[] sumH = { "Wilaya","[70%-80%]","[80%-90%]","[90%-100%]","Total" };
                for (int c=0;c<sumH.Length;c++){
                    wsSum.Cells[2,c+1].Value2 = sumH[c];
                    wsSum.Cells[2,c+1].HorizontalAlignment = -4108;
                }
                dynamic hSum = wsSum.Range(wsSum.Cells[2,1], wsSum.Cells[2,5]);
                hSum.Font.Bold=true; hSum.Interior.Color=Rgb(0x1F,0x4E,0x78); hSum.Font.Color=Rgb(0xFF,0xFF,0xFF);

                for (int i=0;i<wilayas.Count;i++){
                    string w = wilayas[i]; int xl = i+3;
                    wsSum.Cells[xl,1].Value2 = w;
                    wsSum.Cells[xl,2].Value2 = c70[w];
                    wsSum.Cells[xl,3].Value2 = c80[w];
                    wsSum.Cells[xl,4].Value2 = c90[w];
                    wsSum.Cells[xl,5].Formula = "=SUM(B"+xl+":D"+xl+")";
                }
                int totRow = wilayas.Count + 3;
                wsSum.Cells[totRow,1].Value2 = "Total";
                for (int c=2;c<=5;c++){
                    char cl = (char)('A' + c - 1);
                    wsSum.Cells[totRow,c].Formula = "=SUM("+cl+"3:"+cl+(totRow-1)+")";
                }
                wsSum.Range(wsSum.Cells[totRow,1], wsSum.Cells[totRow,5]).Font.Bold = true;
                wsSum.Range(wsSum.Cells[totRow,1], wsSum.Cells[totRow,5]).Interior.Color = Rgb(0xD9,0xE1,0xF2);
                int ratioRow = totRow + 1;
                wsSum.Cells[ratioRow,1].Value2 = "Congestion Ratio %"; wsSum.Cells[ratioRow,1].Font.Bold = true;
                for (int c=2;c<=5;c++){
                    char cl = (char)('A' + c - 1);
                    wsSum.Cells[ratioRow,c].Formula =
                        "=IFERROR("+cl+totRow+"/(COUNTA('ALL_W"+weekNum+"'!$B:$B)-COUNTIF('ALL_W"+weekNum+"'!$F:$F,\"NA\")-1)*100,0)";
                    wsSum.Cells[ratioRow,c].NumberFormat = "0.000000000";
                    wsSum.Cells[ratioRow,c].Font.Bold = true;
                }
                int creditRow = ratioRow + 2;
                string[] devCredit = {
                    "\u00A9 2026 Abderrahmane BENHALIMA - All rights reserved",
                    "BH & Core Transport Planning Engineer",
                    "M: +213 770 900 129  |  E: Abderrahmane.BENHALI@DJEZZY.DZ"
                };
                for (int i=0;i<devCredit.Length;i++){
                    int row = creditRow + i;
                    wsSum.Cells[row,1].Value2 = devCredit[i];
                    wsSum.Range(wsSum.Cells[row,1], wsSum.Cells[row,5]).Merge();
                    wsSum.Range(wsSum.Cells[row,1], wsSum.Cells[row,5]).Font.Size = 9;
                    wsSum.Range(wsSum.Cells[row,1], wsSum.Cells[row,5]).Font.Color = Rgb(0x8A,0x8A,0x90);
                }
                wsSum.Cells[creditRow,1].Font.Bold = true;
                wsSum.Columns[1].ColumnWidth = 22;
                for (int c=2;c<=4;c++) wsSum.Columns[c].ColumnWidth = 14;
                wsSum.Columns[5].ColumnWidth = 16;

                int chartCol = 24;
                string[] chH = { "Wilaya","Non recorded","[00%-70%]","[70%-80%]","[80%-90%]","[90%-100%]" };
                for (int c=0;c<chH.Length;c++) wsSum.Cells[1,chartCol+c].Value2 = chH[c];
                List<string> chartWil = new List<string>(wilayas);
                chartWil.Sort(delegate(string a,string b){
                    int ta = cNA[a]+c00[a]+c70[a]+c80[a]+c90[a];
                    int tb = cNA[b]+c00[b]+c70[b]+c80[b]+c90[b];
                    return tb.CompareTo(ta);
                });
                for (int i=0;i<chartWil.Count;i++){
                    string w = chartWil[i]; int xl = i+2;
                    wsSum.Cells[xl,chartCol].Value2 = w;
                    wsSum.Cells[xl,chartCol+1].Value2 = cNA[w];
                    wsSum.Cells[xl,chartCol+2].Value2 = c00[w];
                    wsSum.Cells[xl,chartCol+3].Value2 = c70[w];
                    wsSum.Cells[xl,chartCol+4].Value2 = c80[w];
                    wsSum.Cells[xl,chartCol+5].Value2 = c90[w];
                }
                wsSum.Range(wsSum.Cells[1,chartCol], wsSum.Cells[1,chartCol+5]).EntireColumn.Hidden = true;

                int n = chartWil.Count;
                dynamic chObj = wsSum.ChartObjects().Add(640, 10, 900, Math.Max(600, n*20+180));
                dynamic chart = chObj.Chart;
                try { chart.PlotVisibleOnly = false; } catch { }

                chart.ChartType = 58;
                try { chart.Axes(1).ReversePlotOrder = true; } catch { }
                try { chart.Axes(1).TickLabels.Orientation = -4105; } catch { }

                dynamic seriesColl = chart.SeriesCollection();
                while (((int)seriesColl.Count) > 0) seriesColl.Item(1).Delete();
                string[] sN = { "Non recorded","[00%-70%]","[70%-80%]","[80%-90%]","[90%-100%]" };
                string[] sC = { "#808080","#32DA0C","#F7F703","#F59F09","#F90713" };
                for (int i=0;i<sN.Length;i++){
                    dynamic s = seriesColl.NewSeries();
                    s.Name = sN[i];
                    s.Values  = wsSum.Range(wsSum.Cells[2,chartCol+1+i], wsSum.Cells[n+1,chartCol+1+i]);
                    s.XValues = wsSum.Range(wsSum.Cells[2,chartCol],     wsSum.Cells[n+1,chartCol]);
                    try { s.Format.Fill.ForeColor.RGB = ColorFromHex(sC[i]); } catch { }
                    s.HasDataLabels = true; s.DataLabels().Font.Size = 8;
                }
                chart.HasTitle = true; chart.ChartTitle.Text = "Range BW Utilization % W" + weekNum;
                chart.HasLegend = true; chart.Legend.Position = -4107;

                ws70.Cells[1,1].Value2 = "Links > 70% - W" + weekNum;
                ws70.Range(ws70.Cells[1,1], ws70.Cells[1,6]).Merge();
                ws70.Cells[1,1].Font.Bold = true; ws70.Cells[1,1].Font.Size = 12;
                ws70.Cells[1,1].Font.Color = Rgb(0xFF,0xFF,0xFF); ws70.Cells[1,1].Interior.Color = Rgb(0x1F,0x4E,0x78);
                ws70.Cells[1,1].HorizontalAlignment = -4108;
                ws70.Cells[1,1].VerticalAlignment   = -4108;
                for (int c=0;c<cols.Length;c++){
                    ws70.Cells[2,c+1].Value2 = cols[c];
                    ws70.Cells[2,c+1].Font.Bold = true;
                    ws70.Cells[2,c+1].Interior.Color = Rgb(0x1F,0x4E,0x78);
                    ws70.Cells[2,c+1].Font.Color = Rgb(0xFF,0xFF,0xFF);
                    ws70.Cells[2,c+1].HorizontalAlignment = -4108;
                }
                List<CongestionRow> r70 = new List<CongestionRow>();
                foreach (CongestionRow r in rows)
                    if (r.Range == "[70%-80%]" || r.Range == "[80%-90%]" || r.Range == "[90%-100%]") r70.Add(r);
                for (int k=0;k<r70.Count;k++){
                    int xl = k+3;
                    for (int c=0;c<6;c++){
                        char cl = (char)('A'+c);
                        ws70.Cells[xl,c+1].Formula =
                            "=IFERROR(INDEX('ALL_W"+weekNum+"'!$"+cl+":$"+cl+",MATCH("+(k+1)+",'ALL_W"+weekNum+"'!$H:$H,0)),\"\")";
                    }
                }
                ws70.Columns[1].ColumnWidth = 22; ws70.Columns[2].ColumnWidth = 48;
                ws70.Columns[3].ColumnWidth = 18; ws70.Columns[4].ColumnWidth = 22;
                ws70.Columns[5].ColumnWidth = 12; ws70.Columns[6].ColumnWidth = 14;

                wsThr.Cells[1,1].Value2 = "Max Link Throughput (>2Gbps)";
                wsThr.Range(wsThr.Cells[1,1], wsThr.Cells[1,6]).Merge();
                wsThr.Cells[1,1].Font.Bold = true; wsThr.Cells[1,1].Font.Color = Rgb(0xFF,0xFF,0xFF);
                wsThr.Cells[1,1].Interior.Color = Rgb(0x20,0x38,0x64);
                wsThr.Cells[1,1].HorizontalAlignment = -4108;
                wsThr.Cells[1,1].VerticalAlignment   = -4108;
                for (int c=0;c<cols.Length;c++){
                    wsThr.Cells[2,c+1].Value2 = cols[c];
                    wsThr.Cells[2,c+1].Font.Bold = true;
                    wsThr.Cells[2,c+1].Interior.Color = Rgb(0x20,0x38,0x64);
                    wsThr.Cells[2,c+1].Font.Color = Rgb(0xFF,0xFF,0xFF);
                    wsThr.Cells[2,c+1].HorizontalAlignment = -4108;
                }
                List<CongestionRow> rThr = new List<CongestionRow>();
                foreach (CongestionRow r in rows) if (r.BwKbps is double && (double)r.BwKbps > Core.ThrKbpsThreshold) rThr.Add(r);
                rThr.Sort(delegate(CongestionRow a, CongestionRow b){ return ((double)b.BwKbps).CompareTo((double)a.BwKbps); });
                for (int k=0;k<rThr.Count;k++){
                    int xl = k+3;
                    for (int c=0;c<6;c++){
                        char cl = (char)('A'+c);
                        wsThr.Cells[xl,c+1].Formula =
                            "=IFERROR(INDEX('ALL_W"+weekNum+"'!$"+cl+":$"+cl+",MATCH("+(k+1)+",'ALL_W"+weekNum+"'!$I:$I,0)),\"\")";
                    }
                }
                int gap = 8;
                wsThr.Cells[1,gap].Value2 = "Max Link with Drop (>2%)";
                wsThr.Range(wsThr.Cells[1,gap], wsThr.Cells[1,gap+5]).Merge();
                wsThr.Cells[1,gap].Font.Bold = true; wsThr.Cells[1,gap].Font.Color = Rgb(0xFF,0xFF,0xFF);
                wsThr.Cells[1,gap].Interior.Color = Rgb(0x84,0x3C,0x0C);
                wsThr.Cells[1,gap].HorizontalAlignment = -4108;
                wsThr.Cells[1,gap].VerticalAlignment   = -4108;
                for (int c=0;c<cols.Length;c++){
                    wsThr.Cells[2,gap+c].Value2 = cols[c];
                    wsThr.Cells[2,gap+c].Font.Bold = true;
                    wsThr.Cells[2,gap+c].Interior.Color = Rgb(0x84,0x3C,0x0C);
                    wsThr.Cells[2,gap+c].Font.Color = Rgb(0xFF,0xFF,0xFF);
                    wsThr.Cells[2,gap+c].HorizontalAlignment = -4108;
                }
                List<CongestionRow> rDrop = new List<CongestionRow>();
                foreach (CongestionRow r in rows) if (r.Drop is double && (double)r.Drop > Core.DropThreshold) rDrop.Add(r);
                rDrop.Sort(delegate(CongestionRow a, CongestionRow b){ return ((double)b.Drop).CompareTo((double)a.Drop); });
                for (int k=0;k<rDrop.Count;k++){
                    int xl = k+3;
                    for (int c=0;c<6;c++){
                        char cl = (char)('A'+c);
                        wsThr.Cells[xl,gap+c].Formula =
                            "=IFERROR(INDEX('ALL_W"+weekNum+"'!$"+cl+":$"+cl+",MATCH("+(k+1)+",'ALL_W"+weekNum+"'!$J:$J,0)),\"\")";
                    }
                }
                int[] widths = { 22,48,18,22,12,14 };
                for (int c=0;c<6;c++){ wsThr.Columns[c+1].ColumnWidth = widths[c]; wsThr.Columns[gap+c].ColumnWidth = widths[c]; }

                string[] upgradeCols = { "Wilaya", "Link Name", "BW Utilization (%)", "BW Utilization (kbps)", "Drop (%)", "Range (%)", "RSL", "Current Modulation", "Used Frequency", "Used Equipment", "Used Board", "Current Capacity" };
                for (int c=0;c<upgradeCols.Length;c++){ wsUpgrade.Cells[1,c+1].Value2 = upgradeCols[c]; wsUpgrade.Cells[1,c+1].Font.Bold=true; wsUpgrade.Cells[1,c+1].Interior.Color=Rgb(0x54,0x82,0x35); wsUpgrade.Cells[1,c+1].Font.Color=Rgb(0xFF,0xFF,0xFF); }
                int upRow = 2;
                foreach (CongestionRow r in rows){
                    if (!r.IsPossibleSwUpgrade) continue;
                    object[] vals = { r.Wilaya, r.LinkName, r.BwPct, r.BwKbps, r.Drop, r.Range, r.Rsl, r.CurrentModulation, r.UsedFrequency, r.UsedEquipment, r.UsedBoard, r.CurrentCapacity };
                    for (int c=0;c<vals.Length;c++) wsUpgrade.Cells[upRow,c+1].Value2 = vals[c];
                    upRow++;
                }
                int[] upWidths = { 22,48,18,22,12,14,18,32,18,40,40,28 };
                for (int c=0;c<upWidths.Length;c++) wsUpgrade.Columns[c+1].ColumnWidth = upWidths[c];
                wsUpgrade.Rows[1].AutoFilter();

                wsSum.Activate();
                if (File.Exists(outPath)) File.Delete(outPath);
                wb.SaveAs(outPath, 51);
                wb.Close(false);
                app.Quit();
                if (log != null) log("Excel report: " + Path.GetFileName(outPath));
                return outPath;
            } finally {
                try { if (wbObj != null) Marshal.ReleaseComObject(wbObj); } catch {}
                try { if (appObj != null) Marshal.ReleaseComObject(appObj); } catch {}
                GC.Collect(); GC.WaitForPendingFinalizers();
            }
        }
        static int Rgb(int r, int g, int b){ return r | (g << 8) | (b << 16); }
        static int ColorFromHex(string hex){
            hex = hex.TrimStart('#');
            int r = Convert.ToInt32(hex.Substring(0,2),16);
            int g = Convert.ToInt32(hex.Substring(2,2),16);
            int b = Convert.ToInt32(hex.Substring(4,2),16);
            return Rgb(r,g,b);
        }
    }
}
'@

# ---------------------------------------------------------------
# MainForm.cs -- version 1.0.6
# ---------------------------------------------------------------
Write-Host "Writing MainForm.cs" -ForegroundColor Cyan
W 'MainForm.cs' @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace BuildCongestion {
    public class MainForm : Form {

        static readonly Color Red        = Color.FromArgb(0xE3, 0x06, 0x13);
        static readonly Color RedHover   = Color.FromArgb(0xBF, 0x05, 0x10);
        static readonly Color RedSoft    = Color.FromArgb(0xFD, 0xEC, 0xED);
        static readonly Color Bg         = Color.FromArgb(0xF7, 0xF7, 0xF9);
        static readonly Color CardBg     = Color.White;
        static readonly Color LineGrey   = Color.FromArgb(0xE8, 0xE8, 0xEC);
        static readonly Color TextDark   = Color.FromArgb(0x1A, 0x1A, 0x1A);
        static readonly Color TextMuted  = Color.FromArgb(0x8A, 0x8A, 0x90);
        static readonly Color OkGreen    = Color.FromArgb(0x2E, 0x7D, 0x32);
        static readonly Color DisabledFg = Color.FromArgb(0xC0, 0xC0, 0xC6);
        static readonly Color DisabledBg = Color.FromArgb(0xF0, 0xF0, 0xF2);

        TextBox txtMlr, txtPort, txtPla, txtOutput, txtFileName;
        Button  btnMlrBrowse, btnPortBrowse, btnPlaBrowse, btnOutBrowse;
        NumericUpDown numWeek;
        Button  btnGenerate;
        Button  btnCheckUpdate;
        Panel   pbProgress;
        Label   lblStatus;
        int progressPct = 0;
        bool fileNameEditedByUser = false;

        public MainForm(){
            Text = "Huawei Congestion Report  -  v1.0.6";
            ClientSize = new Size(660, 700);
            MinimumSize = new Size(620, 680);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Bg;
            Font = new Font("Segoe UI", 9F);
            DoubleBuffered = true;

            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            BuildUi();
            UpdateChain();
        }

        void BuildUi(){
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 66;
            header.BackColor = Color.White;
            header.Paint += delegate(object s, PaintEventArgs e){
                Rectangle r = header.ClientRectangle;
                using (SolidBrush b = new SolidBrush(Red))
                    e.Graphics.FillRectangle(b, 0, 0, r.Width, 3);
                using (Pen p = new Pen(LineGrey))
                    e.Graphics.DrawLine(p, 0, r.Height - 1, r.Width, r.Height - 1);
            };

            Label lblTitle = new Label();
            lblTitle.Text = "Huawei Congestion Report";
            lblTitle.ForeColor = TextDark;
            lblTitle.Font = new Font("Segoe UI Semibold", 13.5F, FontStyle.Bold);
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(20, 16);
            header.Controls.Add(lblTitle);

            Label lblSub = new Label();
            lblSub.Text = "Port / PLA / MLR  \u2192  one-click Excel workbook   \u00B7   v1.0.6";
            lblSub.ForeColor = TextMuted;
            lblSub.Font = new Font("Segoe UI", 8.25F);
            lblSub.AutoSize = true;
            lblSub.Location = new Point(22, 42);
            header.Controls.Add(lblSub);

            btnCheckUpdate = new Button();
            btnCheckUpdate.Text = "Check for Updates";
            btnCheckUpdate.Size = new Size(130, 24);
            btnCheckUpdate.FlatStyle = FlatStyle.Flat;
            btnCheckUpdate.BackColor = Color.White;
            btnCheckUpdate.ForeColor = Red;
            btnCheckUpdate.Font = new Font("Segoe UI Semibold", 8F, FontStyle.Bold);
            btnCheckUpdate.Cursor = Cursors.Hand;
            btnCheckUpdate.FlatAppearance.BorderColor = Red;
            btnCheckUpdate.FlatAppearance.BorderSize = 1;
            btnCheckUpdate.FlatAppearance.MouseOverBackColor = RedSoft;
            btnCheckUpdate.Location = new Point(header.Width - btnCheckUpdate.Width - 18, 22);
            btnCheckUpdate.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnCheckUpdate.Click += delegate {
                Task.Run(delegate { Program.CheckForUpdatesInteractive(); });
            };
            header.Controls.Add(btnCheckUpdate);

            header.Resize += delegate {
                btnCheckUpdate.Location = new Point(header.Width - btnCheckUpdate.Width - 18, 22);
            };

            Controls.Add(header);

            Panel card = new Panel();
            card.Location = new Point(18, 84);
            card.Width = ClientSize.Width - 36;
            card.Height = 440;
            card.BackColor = CardBg;
            card.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            card.Paint += delegate(object s, PaintEventArgs e){
                using (Pen p = new Pen(LineGrey))
                    e.Graphics.DrawRectangle(p, 0, 0, card.Width - 1, card.Height - 1);
            };
            Controls.Add(card);

            int y = 14;
            btnMlrBrowse  = AddField(card, "1.  HUAWEI'S MLR FILE", ref y, out txtMlr, false,
                "CSV files (*.csv)|*.csv|All files (*.*)|*.*",
                "Select the Huawei MLR .csv export");
            btnPortBrowse = AddField(card, "2.  PORT DATA FOLDER", ref y, out txtPort, true, null,
                "Folder with Port PM counters");
            btnPlaBrowse  = AddField(card, "3.  PLA DATA FOLDER", ref y, out txtPla, true, null,
                "Folder with PLA PM counters");
            btnOutBrowse  = AddField(card, "4.  OUTPUT FOLDER  (optional)", ref y, out txtOutput, true, null,
                "Leave empty to use the exe folder");

            Label lw = new Label();
            lw.Text = "WEEK NUMBER";
            lw.ForeColor = TextMuted;
            lw.Location = new Point(18, y + 4);
            lw.AutoSize = true;
            lw.Font = new Font("Segoe UI", 7.75F, FontStyle.Bold);
            card.Controls.Add(lw);

            numWeek = new NumericUpDown();
            numWeek.Location = new Point(130, y + 1);
            numWeek.Width = 68;
            numWeek.Minimum = 1;
            numWeek.Maximum = 53;
            numWeek.Value = Core.GetWeekStartingSunday(DateTime.Now);
            numWeek.Font = new Font("Segoe UI", 10F);
            numWeek.BorderStyle = BorderStyle.FixedSingle;
            numWeek.ValueChanged += delegate { UpdateDefaultFileName(); };
            card.Controls.Add(numWeek);

            Label lh = new Label();
            lh.Text = "(default: current Sunday-start week)";
            lh.ForeColor = TextMuted;
            lh.Location = new Point(208, y + 5);
            lh.AutoSize = true;
            lh.Font = new Font("Segoe UI", 8.5F);
            card.Controls.Add(lh);

            y += 44;

            Label lf = new Label();
            lf.Text = "5.  OUTPUT FILE NAME";
            lf.ForeColor = TextMuted;
            lf.Location = new Point(18, y);
            lf.AutoSize = true;
            lf.Font = new Font("Segoe UI", 7.75F, FontStyle.Bold);
            card.Controls.Add(lf);

            txtFileName = new TextBox();
            txtFileName.Location = new Point(18, y + 18);
            txtFileName.Width = card.Width - 36;
            txtFileName.Font = new Font("Segoe UI", 9.5F);
            txtFileName.BorderStyle = BorderStyle.FixedSingle;
            txtFileName.BackColor = Color.White;
            txtFileName.ForeColor = TextDark;
            txtFileName.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            txtFileName.TextChanged += delegate { fileNameEditedByUser = true; };
            card.Controls.Add(txtFileName);

            y += 52;

            btnGenerate = new Button();
            btnGenerate.Text = "Generate Congestion Report";
            btnGenerate.Location = new Point(18, y);
            btnGenerate.Size = new Size(card.Width - 36, 42);
            btnGenerate.FlatStyle = FlatStyle.Flat;
            btnGenerate.Font = new Font("Segoe UI Semibold", 10.5F, FontStyle.Bold);
            btnGenerate.Cursor = Cursors.Hand;
            btnGenerate.FlatAppearance.BorderSize = 0;
            btnGenerate.FlatAppearance.MouseOverBackColor = RedHover;
            btnGenerate.FlatAppearance.MouseDownBackColor = RedHover;
            btnGenerate.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            btnGenerate.Click += OnGenerateClick;
            SetButtonEnabled(btnGenerate, false);
            card.Controls.Add(btnGenerate);

            UpdateDefaultFileName();

            pbProgress = new Panel();
            pbProgress.Location = new Point(18, 540);
            pbProgress.Width = ClientSize.Width - 36;
            pbProgress.Height = 10;
            pbProgress.BackColor = LineGrey;
            pbProgress.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            pbProgress.Paint += delegate(object s, PaintEventArgs e){
                int w = pbProgress.Width;
                int h = pbProgress.Height;
                int fillW = (int)(w * (double)progressPct / 100.0);
                if (fillW > 0){
                    using (SolidBrush b = new SolidBrush(Red))
                        e.Graphics.FillRectangle(b, 0, 0, fillW, h);
                }
                using (Pen p = new Pen(LineGrey))
                    e.Graphics.DrawRectangle(p, 0, 0, w - 1, h - 1);
            };
            Controls.Add(pbProgress);

            lblStatus = new Label();
            lblStatus.Text = "Ready.  Select the MLR file to begin.";
            lblStatus.ForeColor = TextMuted;
            lblStatus.Location = new Point(18, 556);
            lblStatus.Size = new Size(ClientSize.Width - 36, 42);
            lblStatus.TextAlign = ContentAlignment.MiddleCenter;
            lblStatus.Font = new Font("Segoe UI", 8.75F);
            lblStatus.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            Controls.Add(lblStatus);

            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 38;
            footer.BackColor = Color.White;
            footer.Paint += delegate(object s, PaintEventArgs e){
                Rectangle r = footer.ClientRectangle;
                using (Pen p = new Pen(LineGrey))
                    e.Graphics.DrawLine(p, 0, 0, r.Width, 0);
                using (SolidBrush b = new SolidBrush(Red))
                    e.Graphics.FillRectangle(b, 0, r.Height - 3, r.Width, 3);
            };

            Label lblCredit = new Label();
            lblCredit.Text = "Developed by Abderrahmane BENHALIMA  \u00B7  BH & Core Transport Planning Engineer  \u00B7  +213 770 900 129  \u00B7  Abderrahmane.BENHALI@DJEZZY.DZ";
            lblCredit.ForeColor = TextMuted;
            lblCredit.Dock = DockStyle.Fill;
            lblCredit.TextAlign = ContentAlignment.MiddleCenter;
            lblCredit.Font = new Font("Segoe UI", 7.5F);
            lblCredit.UseMnemonic = false;
            footer.Controls.Add(lblCredit);

            Controls.Add(footer);

            txtMlr.TextChanged    += delegate { UpdateChain(); };
            txtPort.TextChanged   += delegate { UpdateChain(); };
            txtPla.TextChanged    += delegate { UpdateChain(); };
            txtOutput.TextChanged += delegate { UpdateChain(); };
        }

        void UpdateDefaultFileName(){
            if (fileNameEditedByUser) return;
            if (txtFileName == null) return;
            int w = (int)numWeek.Value;
            string def = Core.DefaultFileName(w);
            bool cur = fileNameEditedByUser;
            fileNameEditedByUser = false;
            txtFileName.Text = def;
            fileNameEditedByUser = cur;
        }

        Button AddField(Panel parent, string label, ref int y, out TextBox tb,
                        bool isFolder, string filter, string placeholder)
        {
            Label lbl = new Label();
            lbl.Text = label;
            lbl.ForeColor = TextMuted;
            lbl.Location = new Point(18, y);
            lbl.AutoSize = true;
            lbl.Font = new Font("Segoe UI", 7.75F, FontStyle.Bold);
            parent.Controls.Add(lbl);

            int btnW = 82;
            int tbW = parent.Width - 36 - btnW - 8;

            tb = new TextBox();
            tb.Location = new Point(18, y + 18);
            tb.Width = tbW;
            tb.Font = new Font("Segoe UI", 9.5F);
            tb.BorderStyle = BorderStyle.FixedSingle;
            tb.BackColor = Color.White;
            tb.ForeColor = TextDark;
            tb.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            parent.Controls.Add(tb);

            Button btn = new Button();
            btn.Text = "Browse";
            btn.Location = new Point(parent.Width - 18 - btnW, y + 17);
            btn.Size = new Size(btnW, 24);
            btn.BackColor = Color.White;
            btn.ForeColor = Red;
            btn.FlatStyle = FlatStyle.Flat;
            btn.Font = new Font("Segoe UI Semibold", 8.5F, FontStyle.Bold);
            btn.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btn.Cursor = Cursors.Hand;
            btn.FlatAppearance.BorderColor = Red;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.MouseOverBackColor = RedSoft;
            btn.FlatAppearance.MouseDownBackColor = RedSoft;
            parent.Controls.Add(btn);

            TextBox capTb = tb;
            bool capF = isFolder;
            string capFilter = filter;
            string capPh = placeholder;
            btn.Click += delegate {
                if (capF){
                    using (FolderBrowserDialog dlg = new FolderBrowserDialog()){
                        dlg.Description = capPh;
                        dlg.ShowNewFolderButton = true;
                        if (dlg.ShowDialog(this) == DialogResult.OK){
                            capTb.Text = dlg.SelectedPath;
                            capTb.SelectionStart = capTb.Text.Length;
                        }
                    }
                } else {
                    using (OpenFileDialog dlg = new OpenFileDialog()){
                        dlg.Filter = capFilter;
                        dlg.Title = capPh;
                        if (dlg.ShowDialog(this) == DialogResult.OK){
                            capTb.Text = dlg.FileName;
                            capTb.SelectionStart = capTb.Text.Length;
                        }
                    }
                }
            };
            y += 52;
            return btn;
        }

        void SetBrowseEnabled(Button btn, bool enabled){
            btn.Enabled = enabled;
            if (enabled){
                btn.ForeColor = Red;
                btn.FlatAppearance.BorderColor = Red;
                btn.FlatAppearance.MouseOverBackColor = RedSoft;
                btn.Cursor = Cursors.Hand;
            } else {
                btn.ForeColor = DisabledFg;
                btn.FlatAppearance.BorderColor = DisabledFg;
                btn.FlatAppearance.MouseOverBackColor = Color.Transparent;
                btn.Cursor = Cursors.Default;
            }
        }

        void SetButtonEnabled(Button btn, bool enabled){
            btn.Enabled = enabled;
            if (enabled){
                btn.BackColor = Red;
                btn.ForeColor = Color.White;
                btn.Cursor = Cursors.Hand;
            } else {
                btn.BackColor = DisabledBg;
                btn.ForeColor = DisabledFg;
                btn.Cursor = Cursors.Default;
            }
        }

        void UpdateChain(){
            bool mlrOk  = txtMlr != null  && File.Exists(txtMlr.Text.Trim());
            bool portOk = txtPort != null && Directory.Exists(txtPort.Text.Trim());
            bool plaOk  = txtPla != null  && Directory.Exists(txtPla.Text.Trim());

            SetBrowseEnabled(btnMlrBrowse, true);
            SetBrowseEnabled(btnPortBrowse, mlrOk);
            txtPort.Enabled = mlrOk || portOk;
            txtPort.BackColor = txtPort.Enabled ? Color.White : DisabledBg;

            SetBrowseEnabled(btnPlaBrowse, mlrOk && portOk);
            txtPla.Enabled = (mlrOk && portOk) || plaOk;
            txtPla.BackColor = txtPla.Enabled ? Color.White : DisabledBg;

            SetBrowseEnabled(btnOutBrowse, true);
            SetButtonEnabled(btnGenerate, mlrOk && portOk && plaOk);
        }

        void SetProgress(int pct){
            if (pbProgress.InvokeRequired){ pbProgress.Invoke(new Action<int>(SetProgress), pct); return; }
            if (pct < 0) pct = 0;
            if (pct > 100) pct = 100;
            progressPct = pct;
            pbProgress.Invalidate();
        }

        void SetStatusText(string s, Color c){
            if (lblStatus.InvokeRequired){ lblStatus.Invoke(new Action<string, Color>(SetStatusText), s, c); return; }
            lblStatus.Text = s;
            lblStatus.ForeColor = c;
        }

        async void OnGenerateClick(object sender, EventArgs e){
            string mlr = txtMlr.Text.Trim();
            string port = txtPort.Text.Trim();
            string pla = txtPla.Text.Trim();
            string outDir = txtOutput.Text.Trim();
            if (string.IsNullOrEmpty(outDir)) outDir = AppDomain.CurrentDomain.BaseDirectory;

            if (!File.Exists(mlr)){ MessageBox.Show(this, "Please select a valid MLR file.", "Missing input", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (!Directory.Exists(port)){ MessageBox.Show(this, "Please select a valid Port data folder.", "Missing input", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (!Directory.Exists(pla)){ MessageBox.Show(this, "Please select a valid PLA data folder.", "Missing input", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

            string rawName = txtFileName.Text.Trim();
            if (string.IsNullOrEmpty(rawName)) rawName = Core.DefaultFileName((int)numWeek.Value);
            rawName = Core.SanitizeFileName(rawName);
            if (!rawName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                rawName += ".xlsx";

            int week = (int)numWeek.Value;
            SetButtonEnabled(btnGenerate, false);
            btnGenerate.Text = "Working...";
            SetProgress(0);
            SetStatusText("Starting...", TextMuted);

            string mlrL = mlr, portL = port, plaL = pla, outL = outDir, nameL = rawName;

            Action<int, string> progress = delegate(int pct, string msg){
                SetProgress(pct);
                if (msg != null && msg.Length > 0) SetStatusText(msg, TextMuted);
            };
            Action<string> statusLog = delegate(string s){
                string t = s == null ? "" : s.Trim();
                if (t.Length == 0) return;
                SetStatusText(t, TextMuted);
            };

            try {
                await Task.Run(delegate { Run(mlrL, portL, plaL, outL, nameL, week, progress, statusLog); });
                SetProgress(100);
                SetStatusText("Done.  Report written successfully.", OkGreen);
                MessageBox.Show(this,
                    "Congestion report generation completed successfully.\n\nSaved to:\n" + Path.Combine(outL, nameL),
                    "Generation complete", MessageBoxButtons.OK, MessageBoxIcon.Information);
            } catch (Exception ex){
                SetStatusText("Error: " + ex.Message, Red);
                SetProgress(0);
                MessageBox.Show(this, ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            } finally {
                btnGenerate.Text = "Generate Congestion Report";
                UpdateChain();
            }
        }

        void Run(string mlrPath, string portDir, string plaDir, string outDir,
                 string fileName, int week,
                 Action<int, string> progress, Action<string> log)
        {
            string[] portCols = {
                "ResourceName","ETH_TX_THROUGHPUT_MAX","ETH_RX_THROUGHPUT_MAX",
                "PORT_TX_BW_UTILIZATION_MAX","PORT_RX_BW_UTILIZATION_MAX",
                "TX_DROP_RATIO","RX_DROP_RATIO"
            };
            string[] plaCols = {
                "ResourceName","ETH_TX_THROUGHPUT_MAX","ETH_RX_THROUGHPUT_MAX",
                "PORT_TX_BW_UTILIZATION_MAX","PORT_RX_BW_UTILIZATION_MAX","TX_DROP_RATIO"
            };

            if (progress != null) progress(1, "Starting...");

            Dictionary<string, LinkCounter> portMap =
                Core.ProcessLinkFolder("Port", portDir, portCols, "RX_DROP_RATIO",
                                       log, progress, 3, 30);

            Dictionary<string, LinkCounter> plaMap =
                Core.ProcessLinkFolder("PLA", plaDir, plaCols, null,
                                       log, progress, 30, 55);

            if (progress != null) progress(55, "Loading MLR file...");
            MlrTable mlr = Core.LoadMlr(mlrPath, log);
            if (mlr == null) throw new Exception("Could not read the MLR file.");
            if (progress != null) progress(58, "MLR loaded: " + mlr.Rows.Count + " rows");

            int cNeSrc  = Core.FindCol(mlr, "Source NE Name", "Source NE", "SourceNE");
            int cNeSnk  = Core.FindCol(mlr, "Sink NE Name", "Sink NE", "SinkNE");
            int cLink   = Core.FindCol(mlr, "Link Name", "LinkName", "Link");
            int cLinkId = Core.FindCol(mlr, "Link ID", "LinkID", "Link Id");
            int cPlaSrc = Core.FindCol(mlr, "Source PLA ID", "Source PLA", "Source PLA-ID", "Source PLAID");
            int cPlaSnk = Core.FindCol(mlr, "Sink PLA ID", "Sink PLA", "Sink PLA-ID", "Sink PLAID");
            int cBrdSrc = Core.FindCol(mlr, "Source Board", "SourceBoard", "Source Board ID");
            int cBrdSnk = Core.FindCol(mlr, "Sink Board", "SinkBoard", "Sink Board ID");
            int cPrtSrc = Core.FindCol(mlr, "Source Port", "SourcePort", "Source Port ID");
            int cPrtSnk = Core.FindCol(mlr, "Sink Port", "SinkPort", "Sink Port ID");
            int cSrcFreq = Core.FindCol(mlr, "Source Frequency(GHz)", "Source Frequency (GHz)");
            int cSnkFreq = Core.FindCol(mlr, "Sink Frequency(GHz)", "Sink Frequency (GHz)");
            int cModSrc = Core.FindCol(mlr, "Source AM Full Capacity Modulation Format");
            int cModSnk = Core.FindCol(mlr, "Sink AM Full Capacity Modulation Format");
            int cRslSrc = Core.FindCol(mlr, "Source NE Max Value of Receive Power of 24-Hour PM");
            int cRslSnk = Core.FindCol(mlr, "Sink NE Max Value of Receive Power of 24-Hour PM");
            int cEqSrc = Core.FindCol(mlr, "Source Equipment Information");
            int cEqSnk = Core.FindCol(mlr, "Sink Equipment Information");
            int cEthSrc = Core.FindCol(mlr, "Source NE Ethernet Capacity (Mbit/s)");
            int cEthSnk = Core.FindCol(mlr, "Sink NE Ethernet Capacity (Mbit/s)");

            if (cNeSrc < 0 || cNeSnk < 0 || cLink < 0)
                throw new Exception("MLR file is missing required columns (Source NE / Sink NE / Link Name).");

            if (progress != null) progress(58, "Building S-EPLA index...");
            Dictionary<string, LinkInfo> linkInfoByName =
                new Dictionary<string, LinkInfo>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, List<LinkInfo>> sEplaByPair =
                new Dictionary<string, List<LinkInfo>>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < mlr.Rows.Count; i++){
                string srcNe = Core.Cell(mlr, i, cNeSrc);
                string snkNe = Core.Cell(mlr, i, cNeSnk);
                string link = Core.Cell(mlr, i, cLink);
                string linkId = cLinkId >= 0 ? Core.Cell(mlr, i, cLinkId) : "";

                string srcSite = Core.NormalizeSite(srcNe);
                string snkSite = Core.NormalizeSite(snkNe);
                string spid = Core.MakeSitePairId(srcSite, snkSite);

                bool isSEpla = false;
                if (cPlaSrc >= 0 && Core.IsSEplaCell(Core.Cell(mlr, i, cPlaSrc))) isSEpla = true;
                if (cPlaSnk >= 0 && Core.IsSEplaCell(Core.Cell(mlr, i, cPlaSnk))) isSEpla = true;

                LinkInfo info = new LinkInfo();
                info.SourceNe = srcNe; info.SinkNe = snkNe;
                info.SourceSite = srcSite; info.SinkSite = snkSite;
                info.SitePairId = spid; info.LinkId = linkId;
                info.LinkName = link; info.IsSEpla = isSEpla;

                if (!string.IsNullOrEmpty(link)){
                    LinkInfo ex;
                    if (!linkInfoByName.TryGetValue(link, out ex) || (isSEpla && !ex.IsSEpla))
                        linkInfoByName[link] = info;
                }
                if (isSEpla && !string.IsNullOrEmpty(spid)){
                    List<LinkInfo> lst;
                    if (!sEplaByPair.TryGetValue(spid, out lst)){
                        lst = new List<LinkInfo>(); sEplaByPair[spid] = lst;
                    }
                    lst.Add(info);
                }
                if ((i & 0x3FF) == 0 && progress != null){
                    int pct = 58 + (12 * i) / Math.Max(1, mlr.Rows.Count);
                    progress(pct, "Building S-EPLA index (" + i + "/" + mlr.Rows.Count + ")");
                }
            }

            Dictionary<string, List<int>> rowsByLink =
                new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < mlr.Rows.Count; i++){
                string rawLink = Core.Cell(mlr, i, cLink);
                string effLink = rawLink;
                if (effLink.Length < Core.LinkNameMinLen)
                    effLink = Core.Cell(mlr, i, cNeSrc) + "-" + Core.Cell(mlr, i, cNeSnk);
                if (string.IsNullOrEmpty(effLink)) continue;
                string groupKey = effLink + "\u001f" + Core.Cell(mlr, i, cSrcFreq) + "\u001f" + Core.Cell(mlr, i, cSnkFreq);
                List<int> lst;
                if (!rowsByLink.TryGetValue(groupKey, out lst)){
                    lst = new List<int>(); rowsByLink[groupKey] = lst;
                }
                lst.Add(i);
            }

            WilayaIndex wilayas = Core.LoadWilayasFromEmbedded();

            if (progress != null) progress(70, "Matching counters to MLR links...");
            List<CongestionRow> rowsOut = new List<CongestionRow>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, LinkInfo> linkInfoByCong =
                new Dictionary<string, LinkInfo>(StringComparer.OrdinalIgnoreCase);

            int rowCount = mlr.Rows.Count;
            int chunk = Math.Max(1, rowCount / 50);

            for (int i = 0; i < rowCount; i++){
                string rawLink = Core.Cell(mlr, i, cLink);
                string link = rawLink;
                if (link.Length < Core.LinkNameMinLen)
                    link = Core.Cell(mlr, i, cNeSrc) + "-" + Core.Cell(mlr, i, cNeSnk);

                string groupKey = link + "\u001f" + Core.Cell(mlr, i, cSrcFreq) + "\u001f" + Core.Cell(mlr, i, cSnkFreq);
                if (!seen.Contains(groupKey)){
                    List<int> group;
                    if (rowsByLink.TryGetValue(groupKey, out group) && group.Count > 0 && i == group[0]){
                        seen.Add(groupKey);

                        LinkCounter bestPla = null, bestPort = null;
                        foreach (int ri in group){
                            string rnSrcNe = Core.Cell(mlr, ri, cNeSrc);
                            string rnSnkNe = Core.Cell(mlr, ri, cNeSnk);
                            string rnPlaSrc = cPlaSrc >= 0 ? Core.Cell(mlr, ri, cPlaSrc) : "";
                            string rnPlaSnk = cPlaSnk >= 0 ? Core.Cell(mlr, ri, cPlaSnk) : "";
                            string rnBrdSrc = cBrdSrc >= 0 ? Core.Cell(mlr, ri, cBrdSrc) : "";
                            string rnBrdSnk = cBrdSnk >= 0 ? Core.Cell(mlr, ri, cBrdSnk) : "";
                            string rnPrtSrc = cPrtSrc >= 0 ? Core.Cell(mlr, ri, cPrtSrc) : "";
                            string rnPrtSnk = cPrtSnk >= 0 ? Core.Cell(mlr, ri, cPrtSnk) : "";

                            string[] plaKeys = {
                                !string.IsNullOrEmpty(rnPlaSrc) ? rnSrcNe + "-" + rnPlaSrc + "(PLA-" + rnPlaSrc + ")" : "",
                                !string.IsNullOrEmpty(rnPlaSnk) ? rnSnkNe + "-" + rnPlaSnk + "(PLA-" + rnPlaSnk + ")" : ""
                            };
                            string[] portKeys = {
                                (!string.IsNullOrEmpty(rnBrdSrc) || !string.IsNullOrEmpty(rnPrtSrc))
                                    ? rnSrcNe + "-" + rnBrdSrc + "-" + rnPrtSrc : "",
                                (!string.IsNullOrEmpty(rnBrdSnk) || !string.IsNullOrEmpty(rnPrtSnk))
                                    ? rnSnkNe + "-" + rnBrdSnk + "-" + rnPrtSnk : ""
                            };

                            LinkCounter pv = PickBest(plaKeys, plaMap);
                            if (pv != null && (bestPla == null || pv.BwPct > bestPla.BwPct)) bestPla = pv;
                            LinkCounter tv = PickBest(portKeys, portMap);
                            if (tv != null && (bestPort == null || tv.BwPct > bestPort.BwPct)) bestPort = tv;
                        }

                        LinkCounter best = bestPla != null ? bestPla : bestPort;

                        CongestionRow crow = new CongestionRow();
                        crow.Wilaya = Core.FindWilaya(link, wilayas);
                        crow.LinkName = link;
                        int metadataRow = i; bool hasEligibleMlrRecord = false;
                        foreach (int ri in group){
                            if (!string.Equals(Core.Cell(mlr, ri, cLink), rawLink, StringComparison.OrdinalIgnoreCase)
                                || !string.Equals(Core.Cell(mlr, ri, cSrcFreq), Core.Cell(mlr, i, cSrcFreq), StringComparison.OrdinalIgnoreCase)
                                || !string.Equals(Core.Cell(mlr, ri, cSnkFreq), Core.Cell(mlr, i, cSnkFreq), StringComparison.OrdinalIgnoreCase)) continue;
                            string ms = Core.Cell(mlr, ri, cModSrc), mt = Core.Cell(mlr, ri, cModSnk);
                            double? rs = Core.ToNumOrNull(Core.Cell(mlr, ri, cRslSrc)), rt = Core.ToNumOrNull(Core.Cell(mlr, ri, cRslSnk));
                            if (Core.IsBelow1024QamLight(ms) && Core.IsBelow1024QamLight(mt) && rs.HasValue && rt.HasValue
                                && rs.Value >= -40 && rs.Value <= -26 && rt.Value >= -40 && rt.Value <= -26){
                                metadataRow = ri; hasEligibleMlrRecord = true; break;
                            }
                        }
                        string rslSrc = Core.Cell(mlr, metadataRow, cRslSrc), rslSnk = Core.Cell(mlr, metadataRow, cRslSnk);
                        string modSrc = Core.Cell(mlr, metadataRow, cModSrc), modSnk = Core.Cell(mlr, metadataRow, cModSnk);
                        crow.Rsl = Core.MaxNumericValue(rslSrc, rslSnk);
                        crow.CurrentModulation = Core.MaxModulation(modSrc, modSnk);
                        crow.UsedFrequency = Core.FirstAvailable(Core.Cell(mlr, metadataRow, cSrcFreq), Core.Cell(mlr, metadataRow, cSnkFreq));
                        crow.UsedEquipment = Core.FirstAvailable(Core.Cell(mlr, metadataRow, cEqSrc), Core.Cell(mlr, metadataRow, cEqSnk));
                        crow.UsedBoard = Core.FirstAvailable(Core.Cell(mlr, metadataRow, cBrdSrc), Core.Cell(mlr, metadataRow, cPrtSrc),
                            Core.Cell(mlr, metadataRow, Core.FindCol(mlr, "Sink Physical Location")), Core.Cell(mlr, metadataRow, cNeSnk),
                            Core.Cell(mlr, metadataRow, Core.FindCol(mlr, "Sink NE ID")), Core.Cell(mlr, metadataRow, cBrdSnk));
                        crow.CurrentCapacity = Core.FirstAvailable(Core.Cell(mlr, metadataRow, cEthSrc), Core.Cell(mlr, metadataRow, cEthSnk));
                        double? rsVal = Core.ToNumOrNull(rslSrc), rtVal = Core.ToNumOrNull(rslSnk);
                        if (best != null){
                            crow.BwPct = best.BwPct;
                            crow.BwKbps = best.BwKbps;
                            crow.Drop = best.Drop;
                            crow.Range = Core.RangeLabel(best.BwPct);
                            crow.IsPossibleSwUpgrade = best.BwPct > 70 && hasEligibleMlrRecord
                                && Core.IsBelow1024QamLight(modSrc) && Core.IsBelow1024QamLight(modSnk)
                                && rsVal.HasValue && rtVal.HasValue && rsVal.Value >= -40 && rsVal.Value <= -26
                                && rtVal.Value >= -40 && rtVal.Value <= -26;
                        } else {
                            crow.BwPct = Core.NaLabel;
                            crow.BwKbps = Core.NaLabel;
                            crow.Drop = Core.NaLabel;
                            crow.Range = Core.NaLabel;
                        }
                        rowsOut.Add(crow);

                        LinkInfo info;
                        if (!linkInfoByName.TryGetValue(rawLink, out info)){
                            string srcS = Core.NormalizeSite(Core.Cell(mlr, i, cNeSrc));
                            string snkS = Core.NormalizeSite(Core.Cell(mlr, i, cNeSnk));
                            info = new LinkInfo();
                            info.SourceNe = Core.Cell(mlr, i, cNeSrc);
                            info.SinkNe = Core.Cell(mlr, i, cNeSnk);
                            info.SourceSite = srcS; info.SinkSite = snkS;
                            info.SitePairId = Core.MakeSitePairId(srcS, snkS);
                            info.LinkId = ""; info.LinkName = rawLink; info.IsSEpla = false;
                        }
                        linkInfoByCong[link] = info;
                    }
                }

                if (progress != null && (i % chunk == 0)){
                    int pct = 70 + (20 * i) / Math.Max(1, rowCount);
                    progress(pct, "Matching counters (" + i + "/" + rowCount + ")");
                }
            }

            rowsOut.Sort(delegate(CongestionRow a, CongestionRow b){
                double av = (a.BwPct is double) ? (double)a.BwPct : double.NegativeInfinity;
                double bv = (b.BwPct is double) ? (double)b.BwPct : double.NegativeInfinity;
                return bv.CompareTo(av);
            });

            if (progress != null) progress(90, "Filtering NA links related to S-EPLA...");
            List<CongestionRow> kept = new List<CongestionRow>();
            foreach (CongestionRow r in rowsOut){
                bool isNa = r.BwPct is string && (string)r.BwPct == Core.NaLabel;
                if (isNa){
                    LinkInfo info;
                    if (linkInfoByCong.TryGetValue(r.LinkName, out info) && !string.IsNullOrEmpty(info.SitePairId)){
                        List<LinkInfo> lst;
                        if (sEplaByPair.TryGetValue(info.SitePairId, out lst)){
                            bool related = false;
                            foreach (LinkInfo c in lst)
                                if (!string.Equals(c.LinkName, info.LinkName, StringComparison.OrdinalIgnoreCase)){
                                    related = true; break;
                                }
                            if (related){ continue; }
                        }
                    }
                }
                kept.Add(r);
            }
            rowsOut = kept;

            if (progress != null) progress(95, "Writing Excel workbook...");
            string outPath = Path.Combine(outDir, fileName);
            ExcelWriter.Write(outPath, rowsOut, week, log);
            if (progress != null) progress(100, "Excel report saved");
        }

        static LinkCounter PickBest(IEnumerable<string> cands, Dictionary<string, LinkCounter> map){
            LinkCounter best = null;
            foreach (string k in cands){
                if (string.IsNullOrEmpty(k)) continue;
                LinkCounter v;
                if (!map.TryGetValue(k, out v)) continue;
                if (best == null || v.BwPct > best.BwPct) best = v;
            }
            return best;
        }
    }
}
'@

# ---------------------------------------------------------------
# Compile
# ---------------------------------------------------------------
Write-Host "Compiling v1.0.6..." -ForegroundColor Yellow
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
if (-not (Test-Path $csc)) { Write-Host "csc.exe not found." -ForegroundColor Red; exit 1 }

$iconArg = @()
if (Test-Path (Join-Path $PWD 'app.ico')) {
    $iconArg = @('/win32icon:app.ico')
    Write-Host "  Using embedded icon: app.ico" -ForegroundColor Green
} else {
    Write-Host "  No icon file, exe will use default icon" -ForegroundColor Yellow
}

& $csc /nologo /target:winexe /optimize+ /out:BuildCongestion.exe @iconArg `
    /r:System.dll /r:System.Core.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll `
    Program.cs MainForm.cs Core.cs ExcelWriter.cs WilayaData.cs Updater.cs

if ($LASTEXITCODE -ne 0) { Write-Host "Build FAILED." -ForegroundColor Red; exit 1 }

Write-Host ""
Write-Host "OK -> $root\BuildCongestion.exe  (v1.0.6)" -ForegroundColor Green
Write-Host "Copy that single .exe anywhere and run it." -ForegroundColor Green
