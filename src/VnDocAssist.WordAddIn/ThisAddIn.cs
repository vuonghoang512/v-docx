using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Office.Core;
using Microsoft.Office.Tools;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Proofing;
using VnDocAssist.Core.Services;
using VnDocAssist.Core.Standards;
using VnDocAssist.Core.Storage;
using VnDocAssist.WordAddIn.Ribbon;
using VnDocAssist.WordAddIn.Services;
using VnDocAssist.WordAddIn.UI;
using Word = Microsoft.Office.Interop.Word;

namespace VnDocAssist.WordAddIn
{
    public partial class ThisAddIn
    {
        private bool _settingsLoaded;
        private DocumentProofingEngine _proofingEngine;
        private WordDocumentScanner _documentScanner;
        private WordFormatApplier _formatApplier;
        private WordTemplateBuilder _templateBuilder;

        public LocalSettingsStore SettingsStore { get; private set; }
        public AgencySettings CurrentSettings { get; private set; }

        // Khởi tạo lười (Lazy) để không làm chậm lúc mở Microsoft Word
        public DocumentProofingEngine ProofingEngine => _proofingEngine ?? (_proofingEngine = new DocumentProofingEngine());
        public WordDocumentScanner DocumentScanner => _documentScanner ?? (_documentScanner = new WordDocumentScanner());
        public WordFormatApplier FormatApplier => _formatApplier ?? (_formatApplier = new WordFormatApplier());
        public WordTemplateBuilder TemplateBuilder => _templateBuilder ?? (_templateBuilder = new WordTemplateBuilder(FormatApplier));

        public DocumentStandard ActiveStandard { get; set; } = DocumentStandard.NghiDinh30;
        public PrintDuplexMode ActiveDuplexMode { get; set; } = PrintDuplexMode.SingleSided;

        private readonly Dictionary<Word.Window, Microsoft.Office.Tools.CustomTaskPane> _proofingPanes =
            new Dictionary<Word.Window, Microsoft.Office.Tools.CustomTaskPane>();

        private VnDocRibbon _ribbon;

        /// <summary>
        /// Chỉ nạp tệp cấu hình nhẹ khi khởi động; các bộ xử lý nặng được khởi tạo lười khi người dùng bấm nút.
        /// </summary>
        internal void EnsureServicesInitialized()
        {
            if (_settingsLoaded)
            {
                return;
            }

            SettingsStore = new LocalSettingsStore();
            CurrentSettings = SettingsStore.Load();
            CurrentSettings.EnsureDefaults();

            ActiveStandard = CurrentSettings.DefaultStandard;
            ActiveDuplexMode = CurrentSettings.DefaultDuplexMode;
            _settingsLoaded = true;
        }

        protected override IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            EnsureServicesInitialized();
            _ribbon = new VnDocRibbon(this);
            return _ribbon;
        }

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            EnsureServicesInitialized();
            StartBackgroundUpdateCheckIfEnabled();
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            try
            {
                if (SettingsStore != null && CurrentSettings != null)
                {
                    SettingsStore.Save(CurrentSettings);
                }
            }
            catch
            {
                // Tránh làm treo tiến trình đóng Word
            }
        }

        public void SaveSettings()
        {
            if (SettingsStore != null && CurrentSettings != null)
            {
                SettingsStore.Save(CurrentSettings);
            }
        }

        public void OpenUpdateDialog(UpdateCheckResult preloadedResult = null)
        {
            EnsureServicesInitialized();
            using (var dlg = new UpdateForm(
                CurrentSettings,
                SaveSettings,
                RequestCloseWordForUpdate,
                preloadedResult))
            {
                IWin32Window owner = DpiUiHelper.GetWordOwnerWindow(Application);
                if (owner != null)
                {
                    dlg.ShowDialog(owner);
                }
                else
                {
                    dlg.ShowDialog();
                }
            }
        }

        private void RequestCloseWordForUpdate()
        {
            try
            {
                object saveChanges = Word.WdSaveOptions.wdPromptToSaveChanges;
                object missing = Type.Missing;
                Application.Quit(ref saveChanges, ref missing, ref missing);
            }
            catch
            {
                // Người dùng có thể tự đóng Word thủ công nếu Word từ chối lệnh Quit
            }
        }

        private void StartBackgroundUpdateCheckIfEnabled()
        {
            if (CurrentSettings == null || !CurrentSettings.AutoCheckUpdateOnStartup)
            {
                return;
            }

            string url = (CurrentSettings.UpdateManifestUrl ?? string.Empty).Trim();
            string folder = (CurrentSettings.UpdateLocalFolder ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(url) && string.IsNullOrEmpty(folder))
            {
                return;
            }

            Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(4500).ConfigureAwait(false);
                    UpdateCheckResult res = !string.IsNullOrEmpty(url)
                        ? UpdateChecker.CheckFromUrl(AppMetadata.AppVersion, url, timeoutMs: 6000)
                        : UpdateChecker.CheckFromFolder(AppMetadata.AppVersion, folder, UpdateForm.ReadExeFileVersion);

                    if (res != null && res.Success && res.IsUpdateAvailable)
                    {
                        DialogResult ask = MessageBox.Show(
                            $"Đã có phiên bản mới của {AppMetadata.AppName}: v{res.LatestVersion} (hiện tại: v{res.CurrentVersion}).\n\nBạn có muốn mở cửa sổ Cập nhật ngay bây giờ không?",
                            $"{AppMetadata.AppName} - Có phiên bản mới",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Information);

                        if (ask == DialogResult.Yes)
                        {
                            OpenUpdateDialog(res);
                        }
                    }
                }
                catch
                {
                    // Kiểm tra nền hoàn toàn im lặng nếu máy không có mạng hoặc không truy cập được thư mục LAN
                }
            });
        }

        public Microsoft.Office.Tools.CustomTaskPane GetOrCreateProofingPane(
            bool showAndScan,
            ProofingMode? mode = null)
        {
            EnsureServicesInitialized();

            Word.Window activeWindow = Application?.ActiveWindow;
            if (activeWindow == null)
            {
                return null;
            }

            if (!_proofingPanes.TryGetValue(activeWindow, out Microsoft.Office.Tools.CustomTaskPane pane) || pane == null)
            {
                var control = new ProofingTaskPaneControl(this);
                pane = CustomTaskPanes.Add(control, "V-docx - Soát lỗi & Thể thức", activeWindow);
                pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;

                int preferredWidth = DpiUiHelper.GetPreferredTaskPaneWidth(control, Application);
                try
                {
                    pane.Width = preferredWidth;
                }
                catch
                {
                    // Office giới hạn chiều rộng tối đa bằng 1/2 cửa sổ Word nếu cửa sổ đang thu nhỏ
                    try { pane.Width = Math.Min(380, preferredWidth); } catch { }
                }

                _proofingPanes[activeWindow] = pane;
            }

            if (showAndScan)
            {
                pane.Visible = true;
                if (pane.Control is ProofingTaskPaneControl proofingControl)
                {
                    proofingControl.SyncStandardSelection();
                    if (mode.HasValue)
                    {
                        proofingControl.SetProofingMode(mode.Value, rescan: false);
                    }
                    proofingControl.RunScan();
                }
            }

            return pane;
        }

        private void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }
    }
}
