using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OpenLPChurchKitInstaller
{
    static class Program
    {
        public const string AppName = "OpenLPChurchKit";
        public const string AppDisplayName = "OpenLP Church Kit (교회 예배 방송 키트)";
        public const string AppVersion = "1.1.0";
        public const string Publisher = "delight0517-art";
        public const string UninstallRegKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OpenLPChurchKit";
        public const string PayloadResourceName = "OpenLPChurchKit.payload.zip";

        public static string InstallDir
        {
            get
            {
                return Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "Programs",
                    AppName
                );
            }
        }

        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            bool isUninstall = args.Length > 0 &&
                string.Equals(args[0], "--uninstall", StringComparison.OrdinalIgnoreCase);

            Application.Run(new SetupForm(isUninstall));
        }
    }

    public class SetupForm : Form
    {
        private Label _titleLabel;
        private Label _descLabel;
        private Button _primaryBtn;
        private Button _secondaryBtn;
        private bool _uninstallMode;

        public SetupForm(bool startInUninstall)
        {
            _uninstallMode = startInUninstall ||
                (Directory.Exists(Program.InstallDir) && File.Exists(Path.Combine(Program.InstallDir, "install.ps1")));
            InitializeUI(startInUninstall);
        }

        private void InitializeUI(bool explicitUninstall)
        {
            Text = Program.AppDisplayName + " v" + Program.AppVersion;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(460, 240);
            BackColor = Color.FromArgb(24, 26, 32);
            ForeColor = Color.FromArgb(238, 240, 245);
            Font = new Font("Malgun Gothic", 9.5f);

            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            _titleLabel = new Label
            {
                Location = new Point(24, 22),
                Size = new Size(412, 32),
                Font = new Font("Malgun Gothic", 13f, FontStyle.Bold),
                Text = explicitUninstall
                    ? "OpenLP Church Kit 제거"
                    : (_uninstallMode ? "OpenLP Church Kit이(가) 이미 설치됨" : "OpenLP Church Kit v1.1.0 설치")
            };

            _descLabel = new Label
            {
                Location = new Point(24, 64),
                Size = new Size(412, 82),
                ForeColor = Color.FromArgb(185, 192, 208),
                Text = explicitUninstall
                    ? "원본 display.js / display.css / 테마 및 레지스트리 백업을 복원하고,\nOpenLP.lnk 바로가기와 보조 스크립트를 깔끔하게 원상 복구합니다."
                    : (_uninstallMode
                        ? "현재 PC에 설치되어 있습니다.\n최신 설정으로 다시 설치(업데이트)하거나 원래 상태로 제거할 수 있습니다."
                        : "OpenLP 3.1.x 교회 방송 최적화 키트:\n· 시작 로고 차단 · 아이콘 PPT/폴더 드래그 실행 · 0.3초 페이드\n· 0.5초 헤매기 방지 디바운스 · 한국어 UI · COM 크래시 방지")
            };

            _primaryBtn = new Button
            {
                Location = new Point(24, 166),
                Size = new Size(200, 44),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Malgun Gothic", 10.5f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _primaryBtn.FlatAppearance.BorderSize = 0;

            _secondaryBtn = new Button
            {
                Location = new Point(236, 166),
                Size = new Size(200, 44),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(46, 51, 64),
                ForeColor = Color.FromArgb(225, 230, 240),
                Font = new Font("Malgun Gothic", 10f),
                Cursor = Cursors.Hand
            };
            _secondaryBtn.FlatAppearance.BorderSize = 0;

            if (explicitUninstall)
            {
                _primaryBtn.Text = "제거하기 (Uninstall)";
                _primaryBtn.BackColor = Color.FromArgb(214, 79, 79);
                _primaryBtn.ForeColor = Color.White;
                _primaryBtn.Click += (s, e) => RunUninstall();

                _secondaryBtn.Text = "취소";
                _secondaryBtn.Click += (s, e) => Close();
            }
            else if (_uninstallMode)
            {
                _primaryBtn.Text = "재설치 / 업데이트";
                _primaryBtn.BackColor = Color.FromArgb(46, 160, 108);
                _primaryBtn.ForeColor = Color.White;
                _primaryBtn.Click += (s, e) => RunInstall();

                _secondaryBtn.Text = "제거하기 (Uninstall)";
                _secondaryBtn.BackColor = Color.FromArgb(180, 62, 62);
                _secondaryBtn.ForeColor = Color.White;
                _secondaryBtn.Click += (s, e) => RunUninstall();
            }
            else
            {
                _primaryBtn.Text = "설치하기 (Install)";
                _primaryBtn.BackColor = Color.FromArgb(46, 160, 108);
                _primaryBtn.ForeColor = Color.White;
                _primaryBtn.Click += (s, e) => RunInstall();

                _secondaryBtn.Text = "닫기";
                _secondaryBtn.Click += (s, e) => Close();
            }

            Controls.Add(_titleLabel);
            Controls.Add(_descLabel);
            Controls.Add(_primaryBtn);
            Controls.Add(_secondaryBtn);
        }

        private string ResolveOpenLpDir()
        {
            string userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string[] candidates = new string[]
            {
                Path.Combine(userProfile, "OpenLP"),
                Path.Combine(localAppData, "Programs", "OpenLP"),
                @"C:\Program Files\OpenLP",
                @"C:\Program Files (x86)\OpenLP"
            };

            foreach (string c in candidates)
            {
                if (File.Exists(Path.Combine(c, "OpenLP.exe")))
                {
                    return c;
                }
            }

            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = "OpenLP.exe가 설치된 폴더를 선택해 주세요.";
                if (dlg.ShowDialog(this) == DialogResult.OK &&
                    File.Exists(Path.Combine(dlg.SelectedPath, "OpenLP.exe")))
                {
                    return dlg.SelectedPath;
                }
            }

            return null;
        }

        private void SetBusy(bool busy)
        {
            _primaryBtn.Enabled = !busy;
            _secondaryBtn.Enabled = !busy;
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
            Application.DoEvents();
        }

        private void RunInstall()
        {
            try
            {
                string openLpDir = ResolveOpenLpDir();
                if (string.IsNullOrEmpty(openLpDir))
                {
                    MessageBox.Show(
                        "OpenLP.exe를 찾을 수 없어 설치를 중단했습니다.\nOpenLP 3.1.x를 먼저 설치해 주세요.",
                        "OpenLP 미발견",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );
                    return;
                }

                SetBusy(true);

                string dir = Program.InstallDir;
                if (Directory.Exists(dir))
                {
                    foreach (string sub in new[] { "src" })
                    {
                        string sp = Path.Combine(dir, sub);
                        if (Directory.Exists(sp)) Directory.Delete(sp, true);
                    }
                }
                Directory.CreateDirectory(dir);

                string tempZip = Path.Combine(Path.GetTempPath(), "OpenLPChurchKit_payload.zip");
                ExtractResource(Program.PayloadResourceName, tempZip);
                try
                {
                    using (ZipArchive archive = ZipFile.OpenRead(tempZip))
                    {
                        foreach (ZipArchiveEntry entry in archive.Entries)
                        {
                            string destPath = Path.GetFullPath(Path.Combine(dir, entry.FullName));
                            if (!destPath.StartsWith(Path.GetFullPath(dir), StringComparison.OrdinalIgnoreCase))
                                continue;
                            if (string.IsNullOrEmpty(entry.Name))
                            {
                                Directory.CreateDirectory(destPath);
                            }
                            else
                            {
                                Directory.CreateDirectory(Path.GetDirectoryName(destPath));
                                entry.ExtractToFile(destPath, true);
                            }
                        }
                    }
                }
                finally
                {
                    if (File.Exists(tempZip)) File.Delete(tempZip);
                }

                string selfExe = Application.ExecutablePath;
                string setupCopy = Path.Combine(dir, "OpenLP-Church-Kit-Setup.exe");
                if (!string.Equals(Path.GetFullPath(selfExe), Path.GetFullPath(setupCopy), StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(selfExe, setupCopy, true);
                }

                string installScript = Path.Combine(dir, "install.ps1");
                string output;
                int exitCode = RunPowerShell(installScript, openLpDir, out output);
                if (exitCode != 0)
                {
                    throw new Exception("설치 스크립트 실행 실패 (종료 코드 " + exitCode + "):\n" + output);
                }

                string icoPath = Path.Combine(openLpDir, "OpenLP.ico");
                using (var key = Registry.CurrentUser.CreateSubKey(Program.UninstallRegKey))
                {
                    key.SetValue("DisplayName", Program.AppDisplayName);
                    key.SetValue("DisplayVersion", Program.AppVersion);
                    key.SetValue("Publisher", Program.Publisher);
                    key.SetValue("InstallLocation", dir);
                    if (File.Exists(icoPath)) key.SetValue("DisplayIcon", icoPath);
                    key.SetValue("UninstallString", "\"" + setupCopy + "\" --uninstall");
                    key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                }

                SetBusy(false);
                MessageBox.Show(
                    "설치가 완료되었습니다!\n\n적용된 OpenLP 경로:\n" + openLpDir + "\n\n바탕화면의 [OpenLP] 아이콘을 실행하거나 PPT/폴더를 끌어다 놓아 보세요.",
                    "설치 완료",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
                Close();
            }
            catch (Exception ex)
            {
                SetBusy(false);
                MessageBox.Show("설치 중 오류가 발생했습니다:\n" + ex.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void RunUninstall()
        {
            try
            {
                string openLpDir = ResolveOpenLpDir();
                SetBusy(true);

                string dir = Program.InstallDir;
                string uninstallScript = Path.Combine(dir, "uninstall.ps1");
                if (File.Exists(uninstallScript))
                {
                    string output;
                    int exitCode = RunPowerShell(uninstallScript, openLpDir, out output);
                    if (exitCode != 0)
                    {
                        throw new Exception("제거 스크립트 실행 실패 (종료 코드 " + exitCode + "):\n" + output);
                    }
                }

                Registry.CurrentUser.DeleteSubKeyTree(Program.UninstallRegKey, false);

                if (Directory.Exists(dir))
                {
                    string selfExe = Path.GetFullPath(Application.ExecutablePath);
                    bool runningFromInstallDir = selfExe.StartsWith(Path.GetFullPath(dir), StringComparison.OrdinalIgnoreCase);
                    if (runningFromInstallDir)
                    {
                        var psi = new ProcessStartInfo("cmd.exe", "/c ping 127.0.0.1 -n 2 > nul & rmdir /s /q \"" + dir + "\"")
                        {
                            CreateNoWindow = true,
                            UseShellExecute = false,
                            WindowStyle = ProcessWindowStyle.Hidden
                        };
                        Process.Start(psi);
                    }
                    else
                    {
                        Directory.Delete(dir, true);
                    }
                }

                SetBusy(false);
                MessageBox.Show(
                    "OpenLP Church Kit이(가) 완전히 제거되고 원본 상태로 복구되었습니다.",
                    "제거 완료",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
                Close();
            }
            catch (Exception ex)
            {
                SetBusy(false);
                MessageBox.Show("제거 중 오류가 발생했습니다:\n" + ex.Message, "오류", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static int RunPowerShell(string scriptPath, string openLpDir, out string output)
        {
            string args = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + scriptPath + "\"";
            if (!string.IsNullOrEmpty(openLpDir))
            {
                args += " -OpenLpDir \"" + openLpDir + "\"";
            }

            var psi = new ProcessStartInfo("powershell.exe", args)
            {
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true,
                WorkingDirectory = Path.GetDirectoryName(scriptPath)
            };

            using (var proc = Process.Start(psi))
            {
                string stdout = proc.StandardOutput.ReadToEnd();
                string stderr = proc.StandardError.ReadToEnd();
                proc.WaitForExit();
                output = (stdout + "\n" + stderr).Trim();
                return proc.ExitCode;
            }
        }

        private static void ExtractResource(string resourceName, string outputPath)
        {
            var asm = Assembly.GetExecutingAssembly();
            using (var stream = asm.GetManifestResourceStream(resourceName))
            {
                if (stream == null) throw new FileNotFoundException("Embedded resource not found: " + resourceName);
                using (var fs = File.Create(outputPath))
                {
                    stream.CopyTo(fs);
                }
            }
        }
    }
}
