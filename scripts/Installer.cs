using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace FormulaEditorSetup {
    internal static class Program {
#if ARCH_ARM64
        private const string ArchTag = "arm64";
        private const string ArchLabel = "Windows ARM64";
#else
        private const string ArchTag = "x64";
        private const string ArchLabel = "Windows x64";
#endif
        private static string AppVersion {
            get {
                var v = Assembly.GetExecutingAssembly().GetName().Version;
                return v.Major + "." + v.Minor + "." + v.Build;
            }
        }

        [STAThread]
        private static int Main(string[] args) {
            bool silent = false;
            bool skipRibbon = false;
            bool desktopShortcut = true;
            string targetDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Programs", "Formula Editor");

            foreach (string raw in args) {
                string a = (raw ?? "").Trim();
                if (a.Equals("/S", StringComparison.OrdinalIgnoreCase) || a.Equals("--silent", StringComparison.OrdinalIgnoreCase))
                    silent = true;
                else if (a.Equals("/SkipRibbon", StringComparison.OrdinalIgnoreCase) || a.Equals("--skip-ribbon", StringComparison.OrdinalIgnoreCase))
                    skipRibbon = true;
                else if (a.Equals("/NoDesktop", StringComparison.OrdinalIgnoreCase))
                    desktopShortcut = false;
                else if (a.StartsWith("/DIR=", StringComparison.OrdinalIgnoreCase))
                    targetDir = a.Substring(5).Trim('"');
            }

            if (silent) {
                try {
                    RunInstall(targetDir, skipRibbon, desktopShortcut, delegate { });
                    return 0;
                } catch (Exception ex) {
                    Console.Error.WriteLine(ex.Message);
                    return 1;
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm(targetDir, skipRibbon, desktopShortcut));
            return 0;
        }

        internal static void RunInstall(string installDir, bool skipRibbon, bool desktopShortcut, Action<string> log) {
            if (string.IsNullOrWhiteSpace(installDir))
                throw new InvalidOperationException("请先选择有效的安装目录。");
            installDir = Path.GetFullPath(installDir);
            Directory.CreateDirectory(installDir);

            log("[1/4] 正在解压原生 Rust 版 Formula Editor v" + AppVersion + " (" + ArchLabel + ") 到：" + installDir);
            ExtractEmbeddedPayload(installDir);

            log("[2/4] 正在安装配套数学字体并注册 Word / PowerPoint 功能区插件（无需 Python）...");
            string installScript = Path.Combine(installDir, "scripts", "install.ps1");
            var psArgs = new StringBuilder("-NoProfile -ExecutionPolicy Bypass -File \"");
            psArgs.Append(installScript).Append("\"");
            if (skipRibbon) psArgs.Append(" -SkipRibbon");

            var psi = new ProcessStartInfo("powershell.exe", psArgs.ToString()) {
                WorkingDirectory = installDir,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
            };
            using (var proc = Process.Start(psi)) {
                proc.OutputDataReceived += delegate(object s, DataReceivedEventArgs e) {
                    if (!string.IsNullOrEmpty(e.Data)) log(e.Data);
                };
                proc.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) {
                    if (!string.IsNullOrEmpty(e.Data)) log("[stderr] " + e.Data);
                };
                proc.BeginOutputReadLine();
                proc.BeginErrorReadLine();
                proc.WaitForExit();
                if (proc.ExitCode != 0)
                    throw new InvalidOperationException("Office 功能区插件注册失败（退出码 " + proc.ExitCode + "）。请确认已安装 Microsoft Office (Word / PowerPoint)。");
            }

            log("[3/4] 正在创建开始菜单快捷方式与卸载信息...");
            string exePath = Path.Combine(installDir, "formula-editor.exe");
            string iconPath = Path.Combine(installDir, "assets", "static", "app-icon.ico");
            if (!File.Exists(iconPath)) iconPath = exePath;
            string startMenuLnk = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Programs), "Formula Editor.lnk");
            CreateShortcut(startMenuLnk, exePath, "ui", installDir, iconPath, "Formula Editor 原生公式编辑器");
            if (desktopShortcut) {
                string desktopLnk = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "Formula Editor.lnk");
                CreateShortcut(desktopLnk, exePath, "ui", installDir, iconPath, "Formula Editor 原生公式编辑器");
            }
            RegisterUninstaller(installDir, iconPath);
            RegisterAppPathAndNotifyShell(installDir, startMenuLnk);

            log("[4/4] 安装完成！可在 Word / PowerPoint 功能区或开始菜单中启动 Formula Editor。");
        }

        private static void ExtractEmbeddedPayload(string installDir) {
            var asm = Assembly.GetExecutingAssembly();
            using (var stream = asm.GetManifestResourceStream("FormulaEditor.payload.zip")) {
                if (stream == null)
                    throw new InvalidOperationException("安装包内部缺少 payload 资源，请重新下载完整安装包。");
                string fullRoot = Path.GetFullPath(installDir);
                if (!fullRoot.EndsWith(Path.DirectorySeparatorChar.ToString()))
                    fullRoot += Path.DirectorySeparatorChar;
                using (var archive = new ZipArchive(stream, ZipArchiveMode.Read)) {
                    foreach (var entry in archive.Entries) {
                        if (string.IsNullOrEmpty(entry.Name)) continue;
                        string dest = Path.GetFullPath(Path.Combine(fullRoot, entry.FullName));
                        if (!dest.StartsWith(fullRoot, StringComparison.OrdinalIgnoreCase)) continue;
                        Directory.CreateDirectory(Path.GetDirectoryName(dest));
                        try {
                            entry.ExtractToFile(dest, true);
                        } catch (IOException) {
                            if (!dest.EndsWith("formula-editor.exe", StringComparison.OrdinalIgnoreCase)) throw;
                            // If a previous formula-editor.exe daemon is still running, rename it out of the way.
                            string oldPath = dest + ".old";
                            try { if (File.Exists(oldPath)) File.Delete(oldPath); } catch { }
                            File.Move(dest, oldPath);
                            entry.ExtractToFile(dest, true);
                        }
                    }
                }
            }
        }

        private static void CreateShortcut(string lnkPath, string targetPath, string arguments, string workDir, string iconPath, string desc) {
            try {
                Type shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null) return;
                object shell = Activator.CreateInstance(shellType);
                object shortcut = shellType.InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { lnkPath });
                Type scType = shortcut.GetType();
                scType.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath });
                scType.InvokeMember("Arguments", BindingFlags.SetProperty, null, shortcut, new object[] { arguments });
                scType.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { workDir });
                scType.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { desc });
                if (File.Exists(iconPath))
                    scType.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { iconPath + ",0" });
                scType.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
            } catch { }
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern void SHChangeNotify(int wEventId, uint uFlags, string dwItem1, string dwItem2);

        private static void RegisterAppPathAndNotifyShell(string installDir, string startMenuLnk) {
            try {
                using (var key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\formula-editor.exe")) {
                    if (key != null) {
                        key.SetValue("", Path.Combine(installDir, "formula-editor.exe"));
                        key.SetValue("Path", installDir);
                    }
                }
            } catch { }
            try {
                SHChangeNotify(0x00001000, 0x0005, Path.GetDirectoryName(startMenuLnk), null);
                SHChangeNotify(0x00000002, 0x0005, startMenuLnk, null);
                SHChangeNotify(0x08000000, 0x0000, null, null);
            } catch { }
        }

        private static void RegisterUninstaller(string installDir, string iconPath) {
            try {
                string uninstPs1 = Path.Combine(installDir, "scripts", "uninstall.ps1");
                using (var key = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\FormulaEditor")) {
                    if (key == null) return;
                    key.SetValue("DisplayName", "Formula Editor (" + ArchLabel + ")");
                    key.SetValue("DisplayVersion", AppVersion);
                    key.SetValue("Publisher", "Formula Editor");
                    key.SetValue("InstallLocation", installDir);
                    key.SetValue("DisplayIcon", File.Exists(iconPath) ? iconPath : "");
                    key.SetValue("UninstallString", "powershell.exe -NoProfile -ExecutionPolicy Bypass -File \"" + uninstPs1 + "\"");
                    key.SetValue("QuietUninstallString", "powershell.exe -NoProfile -ExecutionPolicy Bypass -File \"" + uninstPs1 + "\" -Silent");
                    key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                }
            } catch { }
        }

        private sealed class SetupForm : Form {
            private readonly TextBox txtDir;
            private readonly CheckBox chkRibbon;
            private readonly CheckBox chkDesktop;
            private readonly TextBox txtLog;
            private readonly ProgressBar bar;
            private readonly Button btnInstall;
            private readonly Button btnClose;
            private bool installing;
            private bool completed;

            internal SetupForm(string initialDir, bool skipRibbon, bool desktopShortcut) {
                Text = "Formula Editor v" + AppVersion + " (" + ArchLabel + ") 安装程序";
                Width = 580;
                Height = 445;
                StartPosition = FormStartPosition.CenterScreen;
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                Font = new Font("Microsoft YaHei UI", 9.5f);
                BackColor = Color.FromArgb(248, 250, 252);
                try { Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location); } catch { }

                var header = new Panel { Dock = DockStyle.Top, Height = 68, BackColor = Color.FromArgb(19, 32, 51) };
                header.Controls.Add(new Label {
                    Text = "Formula Editor  v" + AppVersion + "  (Rust 原生版)",
                    ForeColor = Color.White,
                    Font = new Font("Microsoft YaHei UI", 13.5f, FontStyle.Bold),
                    Left = 18, Top = 11, AutoSize = true,
                });
                header.Controls.Add(new Label {
                    Text = "原生 Office 数学与化学公式编辑器 · " + ArchLabel + " 零依赖高速安装（支持在线自动更新）",
                    ForeColor = Color.FromArgb(191, 219, 254),
                    Font = new Font("Microsoft YaHei UI", 8.8f),
                    Left = 18, Top = 40, AutoSize = true,
                });

                var lblDir = new Label { Text = "安装目录：", Left = 18, Top = 82, AutoSize = true };
                txtDir = new TextBox { Left = 18, Top = 104, Width = 446, Text = initialDir };
                var btnBrowse = new Button { Text = "浏览...", Left = 472, Top = 102, Width = 78, Height = 26 };
                btnBrowse.Click += delegate {
                    using (var dlg = new FolderBrowserDialog { SelectedPath = txtDir.Text, Description = "选择 Formula Editor 安装目录" }) {
                        if (dlg.ShowDialog() == DialogResult.OK) txtDir.Text = dlg.SelectedPath;
                    }
                };

                chkRibbon = new CheckBox { Text = "安装并注册 Word / PowerPoint 功能区插件（推荐）", Left = 18, Top = 138, Width = 520, Checked = !skipRibbon };
                chkDesktop = new CheckBox { Text = "创建桌面快捷方式（同时创建开始菜单项与卸载入口）", Left = 18, Top = 164, Width = 520, Checked = desktopShortcut };

                txtLog = new TextBox {
                    Left = 18, Top = 196, Width = 532, Height = 148,
                    Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                    BackColor = Color.White, Font = new Font("Consolas", 8.8f),
                    Text = "准备就绪。点击「开始安装」将解压单文件原生引擎并注册 Office 功能区插件（无需 Python 环境）。\r\n",
                };
                bar = new ProgressBar { Left = 18, Top = 352, Width = 532, Height = 12, Style = ProgressBarStyle.Continuous };

                btnInstall = new Button {
                    Text = "开始安装", Left = 354, Top = 374, Width = 102, Height = 30,
                    BackColor = Color.FromArgb(37, 99, 235), ForeColor = Color.White, FlatStyle = FlatStyle.Flat,
                };
                btnInstall.FlatAppearance.BorderSize = 0;
                btnClose = new Button { Text = "取消", Left = 464, Top = 374, Width = 86, Height = 30 };

                btnInstall.Click += delegate { StartInstall(); };
                btnClose.Click += delegate { if (!installing) Close(); };

                Controls.AddRange(new Control[] { header, lblDir, txtDir, btnBrowse, chkRibbon, chkDesktop, txtLog, bar, btnInstall, btnClose });
                AcceptButton = btnInstall;
            }

            private void AppendLog(string line) {
                if (IsDisposed) return;
                if (InvokeRequired) {
                    BeginInvoke((Action<string>)AppendLog, line);
                    return;
                }
                txtLog.AppendText(line + Environment.NewLine);
            }

            private void StartInstall() {
                if (installing) return;
                if (completed) { Close(); return; }
                installing = true;
                btnInstall.Enabled = false;
                btnClose.Enabled = false;
                txtDir.Enabled = false;
                chkRibbon.Enabled = false;
                chkDesktop.Enabled = false;
                bar.Style = ProgressBarStyle.Marquee;
                txtLog.Clear();

                string dir = txtDir.Text.Trim();
                bool skipRib = !chkRibbon.Checked;
                bool desk = chkDesktop.Checked;

                ThreadPool.QueueUserWorkItem(delegate {
                    Exception err = null;
                    try {
                        RunInstall(dir, skipRib, desk, AppendLog);
                    } catch (Exception ex) {
                        err = ex;
                    }
                    BeginInvoke((Action)delegate {
                        installing = false;
                        bar.Style = ProgressBarStyle.Continuous;
                        if (err == null) {
                            completed = true;
                            bar.Value = 100;
                            btnInstall.Text = "完成";
                            btnInstall.Enabled = true;
                            btnClose.Text = "关闭";
                            btnClose.Enabled = true;
                            MessageBox.Show(
                                "Formula Editor v" + AppVersion + " (" + ArchLabel + ") 安装成功！\n\n请重启 Word / PowerPoint 即可在顶部「Formula Editor」选项卡中使用。",
                                "安装完成 · Formula Editor", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        } else {
                            bar.Value = 0;
                            AppendLog("[ERROR] " + err.Message);
                            btnInstall.Enabled = true;
                            btnClose.Enabled = true;
                            txtDir.Enabled = true;
                            chkRibbon.Enabled = true;
                            chkDesktop.Enabled = true;
                            MessageBox.Show("安装失败：\n" + err.Message, "安装错误 · Formula Editor", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    });
                });
            }
        }
    }
}
