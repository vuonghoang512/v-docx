using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Services;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại Kiểm tra &amp; Cập nhật phiên bản mới của Add-in V-docx.
    /// Hỗ trợ kiểm tra từ đường dẫn mạng (update.json / GitHub Releases), thư mục dùng chung nội bộ (LAN/USB),
    /// hoặc chọn trực tiếp tệp V-docx_Setup.exe để nâng cấp an toàn mà vẫn giữ nguyên toàn bộ dữ liệu Đơn vị &amp; Người ký.
    /// </summary>
    public sealed class UpdateForm : Form
    {
        private readonly AgencySettings _settings;
        private readonly Action _saveSettingsAction;
        private readonly Action _requestCloseWordAction;

        private TextBox _txtUpdateSource;
        private Button _btnBrowseFolder;
        private Button _btnCheckNow;
        private Button _btnSelectExe;
        private CheckBox _chkAutoCheck;
        private Label _lblStatus;
        private TextBox _txtReleaseNotes;
        private ProgressBar _progressBar;
        private Button _btnInstallUpdate;

        private UpdateCheckResult _latestResult;
        private bool _isBusy;

        public UpdateForm(
            AgencySettings settings,
            Action saveSettingsAction,
            Action requestCloseWordAction = null,
            UpdateCheckResult preloadedResult = null)
        {
            _settings = settings ?? new AgencySettings();
            _saveSettingsAction = saveSettingsAction;
            _requestCloseWordAction = requestCloseWordAction;
            _latestResult = preloadedResult;

            InitializeUi();
            LoadSavedSource();

            if (_latestResult != null)
            {
                DisplayCheckResult(_latestResult);
            }
        }

        private void InitializeUi()
        {
            Text = $"{AppMetadata.AppName} - Kiểm tra & Cập nhật phiên bản mới";
            ClientSize = new Size(585, 445);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Segoe UI", 9.2F);
            BackColor = Color.White;

            // Header
            var headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 68,
                BackColor = Color.FromArgb(13, 71, 161),
                Padding = new Padding(16, 10, 16, 8)
            };

            var lblTitle = new Label
            {
                Text = $"Cập nhật {AppMetadata.AppName}",
                Font = new Font("Segoe UI", 13.5F, FontStyle.Bold),
                ForeColor = Color.White,
                AutoSize = true,
                Location = new Point(16, 10)
            };

            var lblCurrentVer = new Label
            {
                Text = $"Phiên bản đang cài đặt: v{AppMetadata.AppVersion}  •  Dữ liệu Đơn vị, Người ký & Từ điển riêng được giữ nguyên khi nâng cấp.",
                Font = new Font("Segoe UI", 8.6F),
                ForeColor = Color.FromArgb(220, 235, 255),
                AutoSize = true,
                Location = new Point(16, 40)
            };

            headerPanel.Controls.Add(lblTitle);
            headerPanel.Controls.Add(lblCurrentVer);

            // Body
            var bodyPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(16, 12, 16, 8)
            };

            var lblSource = new Label
            {
                Text = "Nguồn kiểm tra cập nhật (dán link update.json / GitHub Releases hoặc chọn thư mục LAN/USB):",
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Location = new Point(16, 12)
            };

            _txtUpdateSource = new TextBox
            {
                Location = new Point(16, 35),
                Size = new Size(348, 25)
            };

            _btnBrowseFolder = new Button
            {
                Text = "Thư mục...",
                Location = new Point(370, 34),
                Size = new Size(88, 27)
            };
            _btnBrowseFolder.Click += OnBrowseFolderClicked;

            _btnCheckNow = new Button
            {
                Text = "Kiểm tra ngay",
                Location = new Point(464, 34),
                Size = new Size(104, 27),
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold)
            };
            _btnCheckNow.Click += OnCheckNowClicked;

            _chkAutoCheck = new CheckBox
            {
                Text = "Tự động kiểm tra phiên bản mới khi mở Microsoft Word (chạy nền, không làm chậm Word)",
                AutoSize = true,
                Location = new Point(16, 68),
                ForeColor = Color.FromArgb(55, 65, 81)
            };
            _chkAutoCheck.CheckedChanged += (s, e) => SaveSourceSettings();

            var grpResult = new GroupBox
            {
                Text = "Kết quả kiểm tra & Nội dung phiên bản mới",
                Location = new Point(16, 98),
                Size = new Size(552, 212)
            };

            _lblStatus = new Label
            {
                Text = "Nhập link/thư mục rồi bấm \"Kiểm tra ngay\", hoặc bấm \"Chọn file Setup.exe...\" để cập nhật trực tiếp từ máy.",
                AutoSize = false,
                Location = new Point(12, 22),
                Size = new Size(528, 36),
                Font = new Font("Segoe UI", 9.2F, FontStyle.Bold),
                ForeColor = Color.FromArgb(55, 65, 81)
            };

            _txtReleaseNotes = new TextBox
            {
                Location = new Point(12, 62),
                Size = new Size(528, 110),
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(248, 250, 252),
                Text = "Mẹo nhanh:\r\n• Nếu bạn đã tải sẵn bộ cài V-docx_Setup.exe phiên bản mới về máy hoặc USB, bấm nút \"Chọn file Setup.exe...\" ở góc dưới bên trái để cập nhật ngay.\r\n• Nếu cơ quan có thư mục dùng chung (LAN) hoặc link update.json, lưu đường dẫn ở trên để lần sau chỉ cần 1 bấm kiểm tra."
            };

            _progressBar = new ProgressBar
            {
                Location = new Point(12, 180),
                Size = new Size(528, 18),
                Minimum = 0,
                Maximum = 100,
                Value = 0,
                Visible = false
            };

            grpResult.Controls.Add(_lblStatus);
            grpResult.Controls.Add(_txtReleaseNotes);
            grpResult.Controls.Add(_progressBar);

            bodyPanel.Controls.Add(lblSource);
            bodyPanel.Controls.Add(_txtUpdateSource);
            bodyPanel.Controls.Add(_btnBrowseFolder);
            bodyPanel.Controls.Add(_btnCheckNow);
            bodyPanel.Controls.Add(_chkAutoCheck);
            bodyPanel.Controls.Add(grpResult);

            // Footer
            var footerPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 56,
                Padding = new Padding(16, 8, 16, 12),
                BackColor = Color.FromArgb(248, 249, 250)
            };

            _btnSelectExe = new Button
            {
                Text = "Chọn file Setup.exe...",
                Location = new Point(16, 12),
                Size = new Size(156, 32)
            };
            _btnSelectExe.Click += OnSelectExeClicked;

            _btnInstallUpdate = new Button
            {
                Text = "Tải & Cập nhật ngay",
                Location = new Point(312, 12),
                Size = new Size(162, 32),
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.2F, FontStyle.Bold),
                Enabled = false
            };
            _btnInstallUpdate.Click += OnInstallUpdateClicked;

            var btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(482, 12),
                Size = new Size(86, 32),
                DialogResult = DialogResult.Cancel
            };

            footerPanel.Controls.Add(_btnSelectExe);
            footerPanel.Controls.Add(_btnInstallUpdate);
            footerPanel.Controls.Add(btnClose);

            Controls.Add(bodyPanel);
            Controls.Add(footerPanel);
            Controls.Add(headerPanel);
            CancelButton = btnClose;
        }

        private void LoadSavedSource()
        {
            if (!string.IsNullOrWhiteSpace(_settings.UpdateManifestUrl))
            {
                _txtUpdateSource.Text = _settings.UpdateManifestUrl;
            }
            else if (!string.IsNullOrWhiteSpace(_settings.UpdateLocalFolder))
            {
                _txtUpdateSource.Text = _settings.UpdateLocalFolder;
            }
            _chkAutoCheck.Checked = _settings.AutoCheckUpdateOnStartup;
        }

        private void SaveSourceSettings()
        {
            string source = (_txtUpdateSource.Text ?? string.Empty).Trim();
            if (source.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                source.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                _settings.UpdateManifestUrl = source;
                _settings.UpdateLocalFolder = string.Empty;
            }
            else if (!string.IsNullOrEmpty(source))
            {
                _settings.UpdateLocalFolder = source;
                _settings.UpdateManifestUrl = string.Empty;
            }

            _settings.AutoCheckUpdateOnStartup = _chkAutoCheck.Checked;
            _saveSettingsAction?.Invoke();
        }

        private void OnBrowseFolderClicked(object sender, EventArgs e)
        {
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = "Chọn thư mục chứa tệp update.json hoặc V-docx_Setup.exe (có thể chọn thư mục mạng LAN hoặc USB)";
                if (!string.IsNullOrWhiteSpace(_txtUpdateSource.Text) && Directory.Exists(_txtUpdateSource.Text))
                {
                    dlg.SelectedPath = _txtUpdateSource.Text;
                }

                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    _txtUpdateSource.Text = dlg.SelectedPath;
                    SaveSourceSettings();
                    RunCheckAsync();
                }
            }
        }

        private void OnCheckNowClicked(object sender, EventArgs e)
        {
            if (_isBusy) return;
            SaveSourceSettings();
            RunCheckAsync();
        }

        private void OnSelectExeClicked(object sender, EventArgs e)
        {
            if (_isBusy) return;

            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "Chọn tệp cài đặt V-docx_Setup.exe phiên bản mới";
                dlg.Filter = "Bộ cài V-docx (*.exe)|*.exe";
                dlg.CheckFileExists = true;

                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    _latestResult = UpdateChecker.CheckFromInstallerFile(
                        AppMetadata.AppVersion,
                        dlg.FileName,
                        ReadExeFileVersion);
                    DisplayCheckResult(_latestResult);
                }
            }
        }

        private async void RunCheckAsync()
        {
            string source = (_txtUpdateSource.Text ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(source))
            {
                MessageBox.Show(
                    "Vui lòng nhập đường dẫn cập nhật (URL update.json / GitHub Releases) hoặc chọn thư mục chứa bộ cài.\nHoặc bấm \"Chọn file Setup.exe...\" để cập nhật trực tiếp từ máy.",
                    AppMetadata.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            SetBusy(true, "Đang kiểm tra phiên bản mới...");
            try
            {
                UpdateCheckResult res = await Task.Run(() =>
                {
                    if (source.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                        source.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                    {
                        return UpdateChecker.CheckFromUrl(AppMetadata.AppVersion, source);
                    }

                    if (File.Exists(source) && source.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                    {
                        return UpdateChecker.CheckFromInstallerFile(AppMetadata.AppVersion, source, ReadExeFileVersion);
                    }

                    return UpdateChecker.CheckFromFolder(AppMetadata.AppVersion, source, ReadExeFileVersion);
                });

                _latestResult = res;
                DisplayCheckResult(res);
            }
            catch (Exception ex)
            {
                _lblStatus.Text = "Không thể kiểm tra cập nhật: " + ex.Message;
                _lblStatus.ForeColor = Color.FromArgb(180, 35, 24);
            }
            finally
            {
                SetBusy(false, null);
            }
        }

        private void DisplayCheckResult(UpdateCheckResult res)
        {
            if (res == null) return;

            if (!res.Success)
            {
                _lblStatus.Text = res.ErrorMessage;
                _lblStatus.ForeColor = Color.FromArgb(180, 35, 24);
                _btnInstallUpdate.Enabled = false;
                return;
            }

            bool hasInstaller = !string.IsNullOrWhiteSpace(res.LocalInstallerPath) ||
                                !string.IsNullOrWhiteSpace(res.DownloadUrl);

            if (res.IsUpdateAvailable)
            {
                string dateSuffix = string.IsNullOrWhiteSpace(res.ReleaseDate) ? string.Empty : $" ({res.ReleaseDate})";
                _lblStatus.Text = $"Đã có phiên bản mới: v{res.LatestVersion}{dateSuffix}! (Đang dùng: v{res.CurrentVersion})";
                _lblStatus.ForeColor = Color.FromArgb(20, 118, 63);
                _txtReleaseNotes.Text = string.IsNullOrWhiteSpace(res.ReleaseNotes)
                    ? "Sẵn sàng tải và cài đặt nâng cấp phiên bản mới."
                    : res.ReleaseNotes.Replace("\r\n", "\n").Replace("\n", "\r\n");

                _btnInstallUpdate.Enabled = hasInstaller;
                _btnInstallUpdate.Text = !string.IsNullOrWhiteSpace(res.LocalInstallerPath)
                    ? "Cập nhật ngay"
                    : "Tải & Cập nhật ngay";
            }
            else
            {
                _lblStatus.Text = $"Bạn đang sử dụng phiên bản mới nhất (v{res.CurrentVersion}).";
                _lblStatus.ForeColor = Color.FromArgb(13, 71, 161);
                _txtReleaseNotes.Text = string.IsNullOrWhiteSpace(res.ReleaseNotes)
                    ? $"Phiên bản tại nguồn kiểm tra: v{res.LatestVersion} (không mới hơn bản đang cài v{res.CurrentVersion})."
                    : $"Phiên bản tại nguồn: v{res.LatestVersion}\r\n\r\n" + res.ReleaseNotes.Replace("\r\n", "\n").Replace("\n", "\r\n");

                // Vẫn cho phép cài lại nếu người dùng chủ động chọn file .exe
                _btnInstallUpdate.Enabled = !string.IsNullOrWhiteSpace(res.LocalInstallerPath);
                _btnInstallUpdate.Text = "Cài đặt lại bản này";
            }
        }

        private async void OnInstallUpdateClicked(object sender, EventArgs e)
        {
            if (_isBusy || _latestResult == null) return;

            string exeToRun = _latestResult.LocalInstallerPath;

            // Nếu là bản trực tuyến -> tải về thư mục tạm trước
            if (string.IsNullOrWhiteSpace(exeToRun) || !File.Exists(exeToRun))
            {
                if (string.IsNullOrWhiteSpace(_latestResult.DownloadUrl))
                {
                    MessageBox.Show(
                        "Nguồn cập nhật chưa khai báo đường dẫn tải tệp cài đặt (downloadUrl).",
                        AppMetadata.AppName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                string tempDir = Path.Combine(Path.GetTempPath(), "Vdocx_Updates");
                string targetExe = Path.Combine(tempDir, $"V-docx_Setup_{_latestResult.LatestVersion}.exe");

                SetBusy(true, $"Đang tải bộ cài V-docx v{_latestResult.LatestVersion}...");
                _progressBar.Visible = true;
                _progressBar.Value = 0;

                try
                {
                    await Task.Run(() =>
                    {
                        UpdateChecker.DownloadInstaller(_latestResult.DownloadUrl, targetExe, pct =>
                        {
                            if (!IsDisposed && IsHandleCreated)
                            {
                                BeginInvoke(new Action(() =>
                                {
                                    _progressBar.Value = Math.Max(0, Math.Min(100, pct));
                                    _lblStatus.Text = $"Đang tải bộ cài V-docx v{_latestResult.LatestVersion}... ({pct}%)";
                                }));
                            }
                        });
                    });

                    exeToRun = targetExe;
                }
                catch (Exception ex)
                {
                    _progressBar.Visible = false;
                    SetBusy(false, null);
                    MessageBox.Show(
                        "Không tải được tệp cài đặt mới: " + ex.Message,
                        AppMetadata.AppName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return;
                }
                finally
                {
                    _progressBar.Visible = false;
                    SetBusy(false, null);
                }
            }

            DialogResult confirm = MessageBox.Show(
                $"Bộ cài đặt đã sẵn sàng:\n{exeToRun}\n\n" +
                "Để cập nhật thành công, Microsoft Word cần được đóng lại trước khi cài đè.\n" +
                "• Bấm YES: Khởi chạy trình cập nhật (tự chờ Word đóng) và yêu cầu đóng Word ngay.\n" +
                "• Bấm NO: Để sau.",
                $"{AppMetadata.AppName} - Xác nhận cập nhật",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes)
            {
                return;
            }

            try
            {
                string launcherCmd = UpdateChecker.CreateSafeUpdateLauncherScript(exeToRun, Path.GetTempPath());
                Process.Start(new ProcessStartInfo
                {
                    FileName = "cmd.exe",
                    Arguments = $"/c \"{launcherCmd}\"",
                    UseShellExecute = false,
                    CreateNoWindow = false
                });

                DialogResult = DialogResult.OK;
                Close();

                // Đề nghị Word đóng (Word sẽ tự hỏi lưu tài liệu nếu chưa lưu)
                _requestCloseWordAction?.Invoke();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Không thể khởi chạy bộ cài cập nhật: " + ex.Message + "\nBạn có thể mở trực tiếp tệp:\n" + exeToRun,
                    AppMetadata.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private void SetBusy(bool busy, string statusMessage)
        {
            _isBusy = busy;
            _btnCheckNow.Enabled = !busy;
            _btnBrowseFolder.Enabled = !busy;
            _btnSelectExe.Enabled = !busy;
            if (busy)
            {
                _btnInstallUpdate.Enabled = false;
                if (!string.IsNullOrEmpty(statusMessage))
                {
                    _lblStatus.Text = statusMessage;
                    _lblStatus.ForeColor = Color.FromArgb(13, 71, 161);
                }
            }
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
        }

        public static string ReadExeFileVersion(string exePath)
        {
            if (string.IsNullOrWhiteSpace(exePath) || !File.Exists(exePath))
            {
                return string.Empty;
            }

            try
            {
                FileVersionInfo info = FileVersionInfo.GetVersionInfo(exePath);
                if (!string.IsNullOrWhiteSpace(info.ProductVersion))
                {
                    return info.ProductVersion.Trim();
                }
                if (!string.IsNullOrWhiteSpace(info.FileVersion))
                {
                    return info.FileVersion.Trim();
                }
            }
            catch
            {
                // Bỏ qua nếu file không có version resource
            }
            return string.Empty;
        }
    }
}
