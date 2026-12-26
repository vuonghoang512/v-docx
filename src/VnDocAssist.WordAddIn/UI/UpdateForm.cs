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
            float scale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, scale);

            Text = $"{AppMetadata.AppName} - Kiểm tra & Cập nhật phiên bản mới";
            Font = new Font("Segoe UI", 9.2F);
            BackColor = Color.White;

            // Header (AutoSize + tự xuống dòng)
            var headerPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = Color.FromArgb(13, 71, 161),
                Padding = DpiUiHelper.ScalePadding(16, 10, 16, 10, scale)
            };
            headerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var lblTitle = new Label
            {
                Text = $"Cập nhật {AppMetadata.AppName}",
                Font = new Font("Segoe UI", 13.5F, FontStyle.Bold),
                ForeColor = Color.White,
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(3))
            };

            var lblCurrentVer = new Label
            {
                Text = $"Phiên bản đang cài đặt: v{AppMetadata.AppVersion}  •  Dữ liệu Đơn vị, Người ký & Từ điển riêng được giữ nguyên khi nâng cấp.",
                Font = new Font("Segoe UI", 8.6F),
                ForeColor = Color.FromArgb(220, 235, 255),
                AutoSize = true,
                Margin = Padding.Empty
            };

            headerPanel.Controls.Add(lblTitle, 0, 0);
            headerPanel.Controls.Add(lblCurrentVer, 0, 1);
            DpiUiHelper.BindWrappingWidth(lblCurrentVer, headerPanel, S(36));

            // Body (TableLayoutPanel fill, phần kết quả co giãn theo chiều cao cửa sổ)
            var bodyPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = DpiUiHelper.ScalePadding(16, 12, 16, 8, scale)
            };
            bodyPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            bodyPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            bodyPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            bodyPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            bodyPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            var lblSource = new Label
            {
                Text = "Nguồn kiểm tra cập nhật (dán link update.json / GitHub Releases hoặc chọn thư mục LAN/USB):",
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 41, 59),
                Margin = new Padding(0, 0, 0, S(4))
            };
            DpiUiHelper.BindWrappingWidth(lblSource, bodyPanel, S(36));
            bodyPanel.Controls.Add(lblSource, 0, 0);

            var sourceRow = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 3,
                Margin = new Padding(0, 0, 0, S(6))
            };
            sourceRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            sourceRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            sourceRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _txtUpdateSource = new TextBox
            {
                Dock = DockStyle.Fill,
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Margin = new Padding(0, S(3), S(6), S(2))
            };

            _btnBrowseFolder = DpiUiHelper.StyleButton(new Button
            {
                Text = "Thư mục...",
                Margin = new Padding(0, 0, S(6), 0)
            }, scale, minWidth96: 86, minHeight96: 28, padH96: 8, padV96: 2);
            _btnBrowseFolder.Click += OnBrowseFolderClicked;

            _btnCheckNow = DpiUiHelper.StyleButton(new Button
            {
                Text = "Kiểm tra ngay",
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Margin = Padding.Empty
            }, scale, minWidth96: 108, minHeight96: 28, padH96: 10, padV96: 2);
            _btnCheckNow.Click += OnCheckNowClicked;

            sourceRow.Controls.Add(_txtUpdateSource, 0, 0);
            sourceRow.Controls.Add(_btnBrowseFolder, 1, 0);
            sourceRow.Controls.Add(_btnCheckNow, 2, 0);
            bodyPanel.Controls.Add(sourceRow, 0, 1);

            _chkAutoCheck = new CheckBox
            {
                Text = "Tự động kiểm tra phiên bản mới khi mở Microsoft Word (chạy nền, không làm chậm Word)",
                AutoSize = true,
                ForeColor = Color.FromArgb(55, 65, 81),
                Margin = new Padding(0, 0, 0, S(8))
            };
            _chkAutoCheck.CheckedChanged += (s, e) => SaveSourceSettings();
            DpiUiHelper.BindWrappingWidth(_chkAutoCheck, bodyPanel, S(36));
            bodyPanel.Controls.Add(_chkAutoCheck, 0, 2);

            var grpResult = new GroupBox
            {
                Text = "Kết quả kiểm tra & Nội dung phiên bản mới",
                Dock = DockStyle.Fill,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = Padding.Empty
            };

            var resultGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3
            };
            resultGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            resultGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            resultGrid.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            resultGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _lblStatus = new Label
            {
                Text = "Nhập link/thư mục rồi bấm \"Kiểm tra ngay\", hoặc bấm \"Chọn file Setup.exe...\" để cập nhật trực tiếp từ máy.",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.2F, FontStyle.Bold),
                ForeColor = Color.FromArgb(55, 65, 81),
                Margin = new Padding(0, 0, 0, S(6))
            };
            DpiUiHelper.BindWrappingWidth(_lblStatus, grpResult, S(34));

            _txtReleaseNotes = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(248, 250, 252),
                Text = "Mẹo nhanh:\r\n• Nếu bạn đã tải sẵn bộ cài V-docx_Setup.exe phiên bản mới về máy hoặc USB, bấm nút \"Chọn file Setup.exe...\" ở góc dưới bên trái để cập nhật ngay.\r\n• Nếu cơ quan có thư mục dùng chung (LAN) hoặc link update.json, lưu đường dẫn ở trên để lần sau chỉ cần 1 bấm kiểm tra.",
                Margin = new Padding(0, 0, 0, S(6))
            };

            _progressBar = new ProgressBar
            {
                Dock = DockStyle.Fill,
                Height = S(18),
                Minimum = 0,
                Maximum = 100,
                Value = 0,
                Visible = false,
                Margin = Padding.Empty
            };

            resultGrid.Controls.Add(_lblStatus, 0, 0);
            resultGrid.Controls.Add(_txtReleaseNotes, 0, 1);
            resultGrid.Controls.Add(_progressBar, 0, 2);
            grpResult.Controls.Add(resultGrid);
            bodyPanel.Controls.Add(grpResult, 0, 3);

            // Footer cố định dưới đáy, tự xuống dòng khi màn hình rất hẹp
            var footerPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Padding = DpiUiHelper.ScalePadding(14, 8, 14, 10, scale),
                BackColor = Color.FromArgb(248, 249, 250)
            };
            footerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));
            footerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));

            var leftFooter = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = Padding.Empty
            };

            _btnSelectExe = DpiUiHelper.StyleButton(new Button
            {
                Text = "Chọn file Setup.exe...",
                Margin = new Padding(0, S(2), S(6), S(2))
            }, scale, minWidth96: 150, minHeight96: 32);
            _btnSelectExe.Click += OnSelectExeClicked;
            leftFooter.Controls.Add(_btnSelectExe);

            var rightFooter = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = true,
                Margin = Padding.Empty
            };

            var btnClose = DpiUiHelper.StyleButton(new Button
            {
                Text = "Đóng",
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(S(6), S(2), 0, S(2))
            }, scale, minWidth96: 84, minHeight96: 32);

            _btnInstallUpdate = DpiUiHelper.StyleButton(new Button
            {
                Text = "Tải & Cập nhật ngay",
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.2F, FontStyle.Bold),
                Enabled = false,
                Margin = new Padding(S(6), S(2), 0, S(2))
            }, scale, minWidth96: 158, minHeight96: 32);
            _btnInstallUpdate.Click += OnInstallUpdateClicked;

            rightFooter.Controls.Add(btnClose);
            rightFooter.Controls.Add(_btnInstallUpdate);

            footerPanel.Controls.Add(leftFooter, 0, 0);
            footerPanel.Controls.Add(rightFooter, 1, 0);

            Controls.Add(bodyPanel);
            Controls.Add(footerPanel);
            Controls.Add(headerPanel);
            CancelButton = btnClose;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 640, idealHeight96: 480, minWidth96: 480, minHeight96: 360, dpiScale: scale);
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
