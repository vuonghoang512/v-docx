using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Standards;
using VnDocAssist.Core.Storage;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại "Đơn vị & Người ký": quản lý nhiều hồ sơ cơ quan/đơn vị, danh sách người ký,
    /// có nút lưu rõ ràng từng mục, xem trước trực tiếp Quốc hiệu/Tiêu đề & Chữ ký,
    /// và tùy chọn cập nhật ngay tiêu đề & chữ ký của văn bản Word đang mở.
    /// </summary>
    public sealed class AgencySettingsForm : Form
    {
        private readonly AgencySettings _liveSettings;
        private readonly AgencySettings _working;
        private readonly LocalSettingsStore _settingsStore;
        private readonly bool _hasOpenDocument;
        private readonly bool _hasHeaderOrSigInDoc;

        private bool _suppressEvents;
        private bool _isDirty;
        private string _editingProfileId;

        // Tab 1: Hồ sơ Cơ quan, Đơn vị & Người ký
        private ComboBox _cboProfiles;
        private Button _btnSaveProfileNow;
        private Button _btnAddProfile;
        private Button _btnDeleteProfile;

        private TextBox _txtProfileName;
        private ComboBox _cboProfileStandard;
        private TextBox _txtParentAgency;
        private TextBox _txtIssuingAgency;
        private TextBox _txtAgencyCode;
        private TextBox _txtLocation;

        private ComboBox _cboSavedSigners;
        private Button _btnUpdateSignerPreset;
        private Button _btnAddSignerPreset;
        private Button _btnDeleteSignerPreset;
        private TextBox _txtSignerAuthority;
        private TextBox _txtSignerTitle;
        private TextBox _txtSignerName;

        private Label _lblStatus;
        private RichTextBox _rtbPreview;
        private CheckBox _chkUpdateOpenDoc;

        // Tab 2: Thể thức & Từ điển riêng
        private ComboBox _cboToneStyle;
        private CheckBox _chkDefaultDuplex;
        private NumericUpDown _numNd30Size;
        private NumericUpDown _numHd05Size;
        private NumericUpDown _numHd05LineSpacing;
        private TextBox _txtCustomDict;

        /// <summary>
        /// True nếu người dùng đã lưu ít nhất 1 lần (dù bấm Lưu đơn vị hay Lưu thông tin & Áp dụng).
        /// </summary>
        public bool HasSavedChanges { get; private set; }

        /// <summary>
        /// True nếu người dùng muốn cập nhật ngay Tiêu đề (Quốc hiệu/Cơ quan) & Chữ ký vào văn bản đang mở.
        /// </summary>
        public bool ApplyToOpenDocument => _chkUpdateOpenDoc != null && _chkUpdateOpenDoc.Enabled && _chkUpdateOpenDoc.Checked;

        public AgencySettingsForm(
            AgencySettings settings,
            LocalSettingsStore settingsStore = null,
            bool hasOpenDocument = false,
            bool hasHeaderOrSigInDoc = false)
        {
            _liveSettings = settings ?? throw new ArgumentNullException(nameof(settings));
            _liveSettings.EnsureDefaults();
            _working = _liveSettings.Clone();
            _settingsStore = settingsStore ?? new LocalSettingsStore();
            _hasOpenDocument = hasOpenDocument;
            _hasHeaderOrSigInDoc = hasHeaderOrSigInDoc;

            InitializeUi();
            BindAllControls();
        }

        private void InitializeUi()
        {
            float scale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, scale);

            Text = "V-docx - Quản lý Đơn vị & Người ký";
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.White;

            var tabs = new TabControl { Dock = DockStyle.Fill };

            // === TAB 1: CƠ QUAN, ĐƠN VỊ & NGƯỜI KÝ ===
            var tabAgency = new TabPage("Đơn vị & Người ký")
            {
                BackColor = Color.White,
                AutoScroll = true
            };

            var agencyRoot = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                Padding = DpiUiHelper.ScalePadding(10, 8, 10, 8, scale)
            };
            agencyRoot.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            // Thanh chọn hồ sơ đơn vị + nút Lưu đơn vị rõ ràng
            var profileBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = new Padding(0, 0, 0, S(6))
            };
            profileBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            profileBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            profileBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            profileBar.Controls.Add(new Label
            {
                Text = "Hồ sơ đơn vị:",
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(4), S(6), S(2))
            }, 0, 0);

            _cboProfiles = new ComboBox
            {
                Dock = DockStyle.Fill,
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, S(2), S(6), S(2))
            };
            _cboProfiles.SelectedIndexChanged += OnSelectedProfileChanged;
            profileBar.Controls.Add(_cboProfiles, 1, 0);

            var profileBtns = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = Padding.Empty
            };

            _btnSaveProfileNow = DpiUiHelper.StyleButton(new Button
            {
                Text = "Lưu đơn vị",
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, S(4), S(2))
            }, scale, minWidth96: 84, minHeight96: 27, padH96: 8, padV96: 2);
            _btnSaveProfileNow.Click += OnSaveCurrentProfileClick;

            _btnAddProfile = DpiUiHelper.StyleButton(new Button
            {
                Text = "+ Thêm mới",
                Margin = new Padding(0, 0, S(4), S(2))
            }, scale, minWidth96: 82, minHeight96: 27, padH96: 8, padV96: 2);
            _btnAddProfile.Click += OnAddProfile;

            _btnDeleteProfile = DpiUiHelper.StyleButton(new Button
            {
                Text = "Xóa",
                Margin = new Padding(0, 0, 0, S(2))
            }, scale, minWidth96: 50, minHeight96: 27, padH96: 8, padV96: 2);
            _btnDeleteProfile.Click += OnDeleteProfile;

            profileBtns.Controls.Add(_btnSaveProfileNow);
            profileBtns.Controls.Add(_btnAddProfile);
            profileBtns.Controls.Add(_btnDeleteProfile);
            profileBar.Controls.Add(profileBtns, 2, 0);

            agencyRoot.Controls.Add(profileBar, 0, 0);

            // Nhóm thông tin cơ quan / đơn vị
            var grpAgencyInfo = new GroupBox
            {
                Text = "1. Thông tin Cơ quan / Đơn vị (hiển thị trên Tiêu đề góc trái & Địa danh góc phải)",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(8, 6, 8, 8, scale),
                Margin = new Padding(0, 0, 0, S(6))
            };
            var agencyGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink
            };
            agencyGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            agencyGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));
            agencyGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            agencyGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));

            agencyGrid.Controls.Add(new Label { Text = "Tên hồ sơ:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(6), S(4)) }, 0, 0);
            _txtProfileName = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), S(6), S(4)) };
            _txtProfileName.TextChanged += OnAnyEditorFieldChanged;
            agencyGrid.Controls.Add(_txtProfileName, 1, 0);

            agencyGrid.Controls.Add(new Label { Text = "Quy chuẩn:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(6), S(4), S(6), S(4)) }, 2, 0);
            _cboProfileStandard = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, S(2), 0, S(4)) };
            _cboProfileStandard.Items.Add("Nghị định 30/2020/NĐ-CP");
            _cboProfileStandard.Items.Add("Hướng dẫn 05-HD/VPTW (Đảng)");
            _cboProfileStandard.SelectedIndexChanged += OnAnyEditorFieldChanged;
            agencyGrid.Controls.Add(_cboProfileStandard, 3, 0);

            agencyGrid.Controls.Add(new Label { Text = "Cơ quan cấp trên:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(6), S(4)) }, 0, 1);
            _txtParentAgency = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), S(6), S(4)) };
            _txtParentAgency.TextChanged += OnAnyEditorFieldChanged;
            agencyGrid.Controls.Add(_txtParentAgency, 1, 1);

            agencyGrid.Controls.Add(new Label { Text = "Ký hiệu đơn vị:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(6), S(4), S(6), S(4)) }, 2, 1);
            _txtAgencyCode = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), 0, S(4)) };
            _txtAgencyCode.TextChanged += OnAnyEditorFieldChanged;
            agencyGrid.Controls.Add(_txtAgencyCode, 3, 1);

            agencyGrid.Controls.Add(new Label { Text = "Cơ quan ban hành:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(6), S(2)) }, 0, 2);
            _txtIssuingAgency = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), S(6), S(2)) };
            _txtIssuingAgency.TextChanged += OnAnyEditorFieldChanged;
            agencyGrid.Controls.Add(_txtIssuingAgency, 1, 2);

            agencyGrid.Controls.Add(new Label { Text = "Địa danh:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(6), S(4), S(6), S(2)) }, 2, 2);
            _txtLocation = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), 0, S(2)) };
            _txtLocation.TextChanged += OnAnyEditorFieldChanged;
            agencyGrid.Controls.Add(_txtLocation, 3, 2);

            grpAgencyInfo.Controls.Add(agencyGrid);
            agencyRoot.Controls.Add(grpAgencyInfo, 0, 1);

            // Nhóm thông tin Người ký
            var grpSigner = new GroupBox
            {
                Text = "2. Thông tin Người ký (chọn sẵn để sửa hoặc thêm mới nhiều người ký)",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(8, 6, 8, 8, scale),
                Margin = new Padding(0, 0, 0, S(6))
            };
            var signerGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 4,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink
            };
            signerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            signerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));
            signerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            signerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));

            signerGrid.Controls.Add(new Label { Text = "Người ký đã lưu:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(6), S(4)) }, 0, 0);
            _cboSavedSigners = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, S(2), S(6), S(4)) };
            _cboSavedSigners.SelectedIndexChanged += OnSavedSignerPicked;
            signerGrid.Controls.Add(_cboSavedSigners, 1, 0);

            var signerBtns = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = new Padding(S(4), 0, 0, S(4)),
                WrapContents = true
            };

            _btnUpdateSignerPreset = DpiUiHelper.StyleButton(new Button
            {
                Text = "Lưu người ký",
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, S(4), S(2))
            }, scale, minWidth96: 90, minHeight96: 26, padH96: 8, padV96: 2);
            _btnUpdateSignerPreset.Click += OnUpdateOrSaveSignerPreset;

            _btnAddSignerPreset = DpiUiHelper.StyleButton(new Button
            {
                Text = "+ Thêm mới",
                Margin = new Padding(0, 0, S(4), S(2))
            }, scale, minWidth96: 82, minHeight96: 26, padH96: 8, padV96: 2);
            _btnAddSignerPreset.Click += OnAddNewSignerPreset;

            _btnDeleteSignerPreset = DpiUiHelper.StyleButton(new Button
            {
                Text = "Xóa",
                Margin = new Padding(0, 0, 0, S(2))
            }, scale, minWidth96: 48, minHeight96: 26, padH96: 8, padV96: 2);
            _btnDeleteSignerPreset.Click += OnDeleteSignerPreset;

            signerBtns.Controls.Add(_btnUpdateSignerPreset);
            signerBtns.Controls.Add(_btnAddSignerPreset);
            signerBtns.Controls.Add(_btnDeleteSignerPreset);
            signerGrid.Controls.Add(signerBtns, 2, 0);
            signerGrid.SetColumnSpan(signerBtns, 2);

            signerGrid.Controls.Add(new Label { Text = "Quyền hạn ký:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(6), S(4)) }, 0, 1);
            _txtSignerAuthority = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), S(6), S(4)) };
            _txtSignerAuthority.TextChanged += OnAnyEditorFieldChanged;
            signerGrid.Controls.Add(_txtSignerAuthority, 1, 1);

            signerGrid.Controls.Add(new Label { Text = "Chức vụ ký:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(6), S(4), S(6), S(4)) }, 2, 1);
            _txtSignerTitle = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), 0, S(4)) };
            _txtSignerTitle.TextChanged += OnAnyEditorFieldChanged;
            signerGrid.Controls.Add(_txtSignerTitle, 3, 1);

            signerGrid.Controls.Add(new Label { Text = "Họ tên người ký:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(6), S(2)) }, 0, 2);
            _txtSignerName = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), S(6), S(2)) };
            _txtSignerName.TextChanged += OnAnyEditorFieldChanged;
            signerGrid.Controls.Add(_txtSignerName, 1, 2);

            grpSigner.Controls.Add(signerGrid);
            agencyRoot.Controls.Add(grpSigner, 0, 2);

            // Dòng trạng thái lưu trực quan
            _lblStatus = new Label
            {
                AutoSize = true,
                Padding = DpiUiHelper.ScalePadding(2, 4, 2, 4, scale),
                ForeColor = Color.FromArgb(25, 135, 84),
                Font = new Font("Segoe UI", 8.8F, FontStyle.Bold),
                Text = "✓ Dữ liệu đã đồng bộ. Sau khi chỉnh sửa, bấm 'Lưu đơn vị' hoặc 'Lưu thông tin & Áp dụng'."
            };
            DpiUiHelper.BindWrappingWidth(_lblStatus, tabAgency, S(44));
            agencyRoot.Controls.Add(_lblStatus, 0, 3);

            // Khung xem trước trực tiếp (Live Preview)
            var grpPreview = new GroupBox
            {
                Text = "Xem trước Tiêu đề Đầu trang & Khung Chữ ký sẽ áp dụng",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(6, 6, 6, 8, scale),
                Margin = Padding.Empty
            };
            _rtbPreview = new RichTextBox
            {
                Dock = DockStyle.Top,
                Height = S(130),
                ReadOnly = true,
                Font = new Font("Consolas", 9.2F),
                BackColor = Color.FromArgb(250, 250, 248),
                BorderStyle = BorderStyle.FixedSingle
            };
            grpPreview.Controls.Add(_rtbPreview);
            agencyRoot.Controls.Add(grpPreview, 0, 4);

            tabAgency.Controls.Add(agencyRoot);

            // === TAB 2: THỂ THỨC & TỪ ĐIỂN RIÊNG ===
            var tabProof = new TabPage("Thể thức & Từ điển cá nhân")
            {
                BackColor = Color.White,
                AutoScroll = true
            };
            var proofGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Padding = DpiUiHelper.ScalePadding(14, 12, 14, 12, scale)
            };
            proofGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            proofGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            proofGrid.Controls.Add(new Label { Text = "Quy tắc dấu thanh (oà/òa):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(10), S(6)) }, 0, 0);
            _cboToneStyle = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, S(2), 0, S(6)) };
            _cboToneStyle.Items.Add("Chỉ kiểm tra thống nhất trong văn bản");
            _cboToneStyle.Items.Add("Bắt buộc kiểu mới (hoà, uý, thuỷ)");
            _cboToneStyle.Items.Add("Bắt buộc kiểu cũ (hòa, úy, thủy)");
            proofGrid.Controls.Add(_cboToneStyle, 1, 0);

            proofGrid.Controls.Add(new Label { Text = "Chế độ in mặc định:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(10), S(6)) }, 0, 1);
            _chkDefaultDuplex = new CheckBox { Text = "Bật in 2 mặt đối xứng (Mirror Margins cho 05-HD/VPTW)", AutoSize = true, Margin = new Padding(0, S(2), 0, S(6)) };
            proofGrid.Controls.Add(_chkDefaultDuplex, 1, 1);

            proofGrid.Controls.Add(new Label { Text = "Cỡ chữ nội dung NĐ 30 (13-14pt):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(10), S(6)) }, 0, 2);
            _numNd30Size = new NumericUpDown { Minimum = 13, Maximum = 14, DecimalPlaces = 1, Increment = 0.5M, Width = S(85), Margin = new Padding(0, S(2), 0, S(6)) };
            proofGrid.Controls.Add(_numNd30Size, 1, 2);

            proofGrid.Controls.Add(new Label { Text = "Cỡ chữ nội dung 05-HD (14-15pt):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(10), S(6)) }, 0, 3);
            _numHd05Size = new NumericUpDown { Minimum = 14, Maximum = 15, DecimalPlaces = 1, Increment = 0.5M, Width = S(85), Margin = new Padding(0, S(2), 0, S(6)) };
            proofGrid.Controls.Add(_numHd05Size, 1, 3);

            proofGrid.Controls.Add(new Label { Text = "Giãn dòng Exactly 05-HD (18-22pt):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(10), S(6)) }, 0, 4);
            _numHd05LineSpacing = new NumericUpDown { Minimum = 18, Maximum = 22, DecimalPlaces = 1, Increment = 0.5M, Width = S(85), Margin = new Padding(0, S(2), 0, S(6)) };
            proofGrid.Controls.Add(_numHd05LineSpacing, 1, 4);

            proofGrid.Controls.Add(new Label { Text = "Từ điển cá nhân (mỗi dòng 1 từ):", AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Left, Padding = new Padding(0, S(6), S(10), 0) }, 0, 5);
            _txtCustomDict = new TextBox { Dock = DockStyle.Fill, Multiline = true, Height = S(200), ScrollBars = ScrollBars.Vertical, Margin = new Padding(0, S(2), 0, 0) };
            proofGrid.Controls.Add(_txtCustomDict, 1, 5);

            tabProof.Controls.Add(proofGrid);

            tabs.TabPages.Add(tabAgency);
            tabs.TabPages.Add(tabProof);

            // Khu vực footer cố định ở đáy (AutoSize — luôn thấy nút Lưu trên mọi màn hình)
            var footerContainer = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                Padding = DpiUiHelper.ScalePadding(12, 6, 12, 8, scale),
                BackColor = Color.FromArgb(248, 249, 250)
            };
            footerContainer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _chkUpdateOpenDoc = new CheckBox
            {
                AutoSize = true,
                Enabled = _hasOpenDocument,
                Checked = _hasOpenDocument && _hasHeaderOrSigInDoc,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                ForeColor = _hasOpenDocument ? Color.FromArgb(13, 71, 161) : Color.Gray,
                Margin = new Padding(0, 0, 0, S(6)),
                Text = _hasHeaderOrSigInDoc
                    ? "Cập nhật ngay Tiêu đề (Cơ quan/Quốc hiệu/Địa danh) & Khung Chữ ký của văn bản đang mở"
                    : "Cập nhật Tiêu đề & Khung Chữ ký nếu văn bản đang mở có sẵn bảng Quốc hiệu/Chữ ký"
            };
            DpiUiHelper.BindWrappingWidth(_chkUpdateOpenDoc, footerContainer, S(34));

            var btnRow = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Margin = Padding.Empty
            };
            btnRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));
            btnRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));

            var leftBtns = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = Padding.Empty
            };
            var btnImport = DpiUiHelper.StyleButton(new Button
            {
                Text = "Nhập (.json)",
                Margin = new Padding(0, S(2), S(6), S(2))
            }, scale, minWidth96: 96, minHeight96: 32);
            btnImport.Click += OnImportJson;

            var btnExport = DpiUiHelper.StyleButton(new Button
            {
                Text = "Xuất (.json)",
                Margin = new Padding(0, S(2), S(6), S(2))
            }, scale, minWidth96: 96, minHeight96: 32);
            btnExport.Click += OnExportJson;

            leftBtns.Controls.Add(btnImport);
            leftBtns.Controls.Add(btnExport);

            var rightBtns = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = true,
                Margin = Padding.Empty
            };
            var btnCancel = DpiUiHelper.StyleButton(new Button
            {
                Text = "Đóng",
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(S(6), S(2), 0, S(2))
            }, scale, minWidth96: 84, minHeight96: 32);

            var btnSave = DpiUiHelper.StyleButton(new Button
            {
                Text = "Lưu thông tin & Áp dụng",
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Margin = new Padding(S(6), S(2), 0, S(2))
            }, scale, minWidth96: 185, minHeight96: 32);
            btnSave.Click += OnSaveAllAndApplyClicked;

            rightBtns.Controls.Add(btnCancel);
            rightBtns.Controls.Add(btnSave);

            btnRow.Controls.Add(leftBtns, 0, 0);
            btnRow.Controls.Add(rightBtns, 1, 0);

            footerContainer.Controls.Add(_chkUpdateOpenDoc, 0, 0);
            footerContainer.Controls.Add(btnRow, 0, 1);

            Controls.Add(tabs);
            Controls.Add(footerContainer);
            AcceptButton = btnSave;
            CancelButton = btnCancel;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 840, idealHeight96: 680, minWidth96: 560, minHeight96: 420, dpiScale: scale);
        }

        private void BindAllControls()
        {
            _suppressEvents = true;
            try
            {
                AgencyProfile active = _working.GetActiveProfile();
                _editingProfileId = active.Id;

                RefreshProfilesCombo();
                LoadProfileIntoEditor(active);
                RefreshSignersComboAndSelectMatching(active);

                _cboToneStyle.SelectedIndex = Math.Max(0, Math.Min(2, (int)_working.ToneStyle));
                _chkDefaultDuplex.Checked = _working.DefaultDuplexMode == PrintDuplexMode.DoubleSidedMirror;
                _numNd30Size.Value = ClampDecimal(_working.NghiDinh30BodyFontSizePt, 13, 14);
                _numHd05Size.Value = ClampDecimal(_working.HuongDan05BodyFontSizePt, 14, 15);
                _numHd05LineSpacing.Value = ClampDecimal(_working.HuongDan05LineSpacingPt, 18, 22);
                _txtCustomDict.Text = string.Join(Environment.NewLine, _working.CustomDictionary ?? Enumerable.Empty<string>());
                _isDirty = false;
            }
            finally
            {
                _suppressEvents = false;
            }

            UpdateLivePreview();
        }

        private void RefreshProfilesCombo()
        {
            _cboProfiles.BeginUpdate();
            _cboProfiles.Items.Clear();
            foreach (AgencyProfile p in _working.SavedProfiles)
            {
                string tag = p.Standard == DocumentStandard.HuongDan05Vptw ? "[Đảng] " : "[NĐ30] ";
                _cboProfiles.Items.Add(tag + p.ProfileName);
            }

            int activeIdx = _working.SavedProfiles.FindIndex(
                p => string.Equals(p.Id, _editingProfileId, StringComparison.OrdinalIgnoreCase));
            _cboProfiles.SelectedIndex = activeIdx >= 0 ? activeIdx : 0;
            _cboProfiles.EndUpdate();

            _btnDeleteProfile.Enabled = _working.SavedProfiles.Count > 1;
        }

        private void RefreshSignersComboAndSelectMatching(AgencyProfile profile)
        {
            _cboSavedSigners.BeginUpdate();
            _cboSavedSigners.Items.Clear();
            foreach (SignerPreset s in _working.SavedSigners)
            {
                string tag = s.Standard == DocumentStandard.HuongDan05Vptw ? "[Đảng] " : "[NĐ30] ";
                _cboSavedSigners.Items.Add(tag + s.DisplayLabel);
            }

            int matchIdx = -1;
            if (profile != null)
            {
                matchIdx = _working.SavedSigners.FindIndex(s =>
                    s.Standard == profile.Standard &&
                    string.Equals(s.FullName, profile.SignerName, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(s.Title, profile.SignerTitle, StringComparison.OrdinalIgnoreCase));
            }
            _cboSavedSigners.SelectedIndex = matchIdx;
            _cboSavedSigners.EndUpdate();

            _btnDeleteSignerPreset.Enabled = _working.SavedSigners.Count > 0;
        }

        private AgencyProfile GetEditingProfile()
        {
            return _working.SavedProfiles.FirstOrDefault(
                       p => string.Equals(p.Id, _editingProfileId, StringComparison.OrdinalIgnoreCase))
                   ?? _working.GetActiveProfile();
        }

        private void LoadProfileIntoEditor(AgencyProfile profile)
        {
            if (profile == null) return;
            _txtProfileName.Text = profile.ProfileName ?? string.Empty;
            _cboProfileStandard.SelectedIndex = profile.Standard == DocumentStandard.HuongDan05Vptw ? 1 : 0;
            _txtParentAgency.Text = profile.ParentAgency ?? string.Empty;
            _txtIssuingAgency.Text = profile.IssuingAgency ?? string.Empty;
            _txtAgencyCode.Text = profile.AgencyCode ?? string.Empty;
            _txtLocation.Text = profile.Location ?? string.Empty;
            _txtSignerAuthority.Text = profile.SignerAuthority ?? string.Empty;
            _txtSignerTitle.Text = profile.SignerTitle ?? string.Empty;
            _txtSignerName.Text = profile.SignerName ?? string.Empty;
        }

        /// <summary>
        /// Ghi dữ liệu từ các ô nhập liệu vào hồ sơ đang chỉnh sửa trong _working.
        /// </summary>
        private AgencyProfile CommitEditorFieldsToWorkingProfile()
        {
            AgencyProfile p = GetEditingProfile();
            if (p == null) return null;

            string name = _txtProfileName.Text.Trim();
            if (string.IsNullOrWhiteSpace(name))
            {
                name = !string.IsNullOrWhiteSpace(_txtIssuingAgency.Text)
                    ? _txtIssuingAgency.Text.Trim()
                    : "Đơn vị mới";
            }

            p.ProfileName = name;
            p.Standard = _cboProfileStandard.SelectedIndex == 1 ? DocumentStandard.HuongDan05Vptw : DocumentStandard.NghiDinh30;
            p.ParentAgency = _txtParentAgency.Text.Trim();
            p.IssuingAgency = _txtIssuingAgency.Text.Trim();
            p.AgencyCode = _txtAgencyCode.Text.Trim();
            p.Location = _txtLocation.Text.Trim();
            p.SignerAuthority = _txtSignerAuthority.Text.Trim();
            p.SignerTitle = _txtSignerTitle.Text.Trim();
            p.SignerName = _txtSignerName.Text.Trim();

            return p;
        }

        private void OnSelectedProfileChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            int idx = _cboProfiles.SelectedIndex;
            if (idx < 0 || idx >= _working.SavedProfiles.Count) return;

            // Giữ lại các sửa đổi của hồ sơ vừa rời đi trước khi chuyển sang hồ sơ mới
            if (_isDirty)
            {
                CommitEditorFieldsToWorkingProfile();
            }

            AgencyProfile next = _working.SavedProfiles[idx];
            _editingProfileId = next.Id;
            _working.ActiveProfileId = next.Id;

            _suppressEvents = true;
            try
            {
                RefreshProfilesCombo();
                LoadProfileIntoEditor(next);
                RefreshSignersComboAndSelectMatching(next);
                _isDirty = false;
            }
            finally
            {
                _suppressEvents = false;
            }

            UpdateLivePreview();
        }

        private void OnAnyEditorFieldChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            _isDirty = true;
            SetStatus("● Có thay đổi chưa lưu — bấm 'Lưu đơn vị' hoặc 'Lưu thông tin & Áp dụng'.", isSaved: false);
            UpdateLivePreview();
        }

        private void OnSaveCurrentProfileClick(object sender, EventArgs e)
        {
            AgencyProfile p = CommitEditorFieldsToWorkingProfile();
            if (p == null) return;

            _working.ApplyProfile(p);
            _working.SyncSignerFromProfile(p);
            SyncWorkingToLiveAndPersistDisk();

            _suppressEvents = true;
            try
            {
                RefreshProfilesCombo();
                RefreshSignersComboAndSelectMatching(p);
                _isDirty = false;
            }
            finally
            {
                _suppressEvents = false;
            }

            SetStatus($"✓ Đã lưu hồ sơ '{p.ProfileName}' thành công!", isSaved: true);
            UpdateLivePreview();
        }

        private void OnAddProfile(object sender, EventArgs e)
        {
            if (_isDirty)
            {
                CommitEditorFieldsToWorkingProfile();
            }

            DocumentStandard std = _cboProfileStandard.SelectedIndex == 1
                ? DocumentStandard.HuongDan05Vptw
                : DocumentStandard.NghiDinh30;

            var newProfile = new AgencyProfile
            {
                Id = Guid.NewGuid().ToString("N"),
                ProfileName = $"Đơn vị mới ({_working.SavedProfiles.Count + 1})",
                Standard = std,
                ParentAgency = _txtParentAgency.Text.Trim(),
                IssuingAgency = "TÊN ĐƠN VỊ MỚI",
                AgencyCode = std == DocumentStandard.HuongDan05Vptw ? "ĐU" : "VP",
                Location = string.IsNullOrWhiteSpace(_txtLocation.Text) ? "Lâm Đồng" : _txtLocation.Text.Trim(),
                SignerAuthority = std == DocumentStandard.HuongDan05Vptw ? "T/M BAN THƯỜNG VỤ" : "TM. ...",
                SignerTitle = std == DocumentStandard.HuongDan05Vptw ? "BÍ THƯ" : "THỦ TRƯỞNG",
                SignerName = _txtSignerName.Text.Trim()
            };

            _working.SavedProfiles.Add(newProfile);
            _editingProfileId = newProfile.Id;
            _working.ActiveProfileId = newProfile.Id;

            _suppressEvents = true;
            try
            {
                RefreshProfilesCombo();
                LoadProfileIntoEditor(newProfile);
                RefreshSignersComboAndSelectMatching(newProfile);
                _isDirty = true;
            }
            finally
            {
                _suppressEvents = false;
            }

            SetStatus("● Đã tạo hồ sơ mới — hãy nhập tên đơn vị rồi bấm 'Lưu đơn vị'.", isSaved: false);
            UpdateLivePreview();
            _txtProfileName.Focus();
            _txtProfileName.SelectAll();
        }

        private void OnDeleteProfile(object sender, EventArgs e)
        {
            if (_working.SavedProfiles.Count <= 1) return;
            AgencyProfile p = GetEditingProfile();
            if (p == null) return;

            if (MessageBox.Show($"Xóa hồ sơ đơn vị '{p.ProfileName}'?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
            {
                return;
            }

            _working.SavedProfiles.Remove(p);
            AgencyProfile fallback = _working.SavedProfiles[0];
            _editingProfileId = fallback.Id;
            _working.ApplyProfile(fallback);
            SyncWorkingToLiveAndPersistDisk();

            _suppressEvents = true;
            try
            {
                RefreshProfilesCombo();
                LoadProfileIntoEditor(fallback);
                RefreshSignersComboAndSelectMatching(fallback);
                _isDirty = false;
            }
            finally
            {
                _suppressEvents = false;
            }

            SetStatus("✓ Đã xóa hồ sơ và lưu danh sách mới.", isSaved: true);
            UpdateLivePreview();
        }

        private void OnSavedSignerPicked(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            int idx = _cboSavedSigners.SelectedIndex;
            if (idx < 0 || idx >= _working.SavedSigners.Count) return;

            SignerPreset signer = _working.SavedSigners[idx];
            _suppressEvents = true;
            try
            {
                _txtSignerAuthority.Text = signer.Authority ?? string.Empty;
                _txtSignerTitle.Text = signer.Title ?? string.Empty;
                _txtSignerName.Text = signer.FullName ?? string.Empty;
            }
            finally
            {
                _suppressEvents = false;
            }

            _isDirty = true;
            SetStatus($"● Đã chọn người ký '{signer.DisplayLabel}' — bấm 'Lưu đơn vị' hoặc 'Lưu thông tin & Áp dụng'.", isSaved: false);
            UpdateLivePreview();
        }

        private void OnUpdateOrSaveSignerPreset(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_txtSignerName.Text) && string.IsNullOrWhiteSpace(_txtSignerTitle.Text))
            {
                MessageBox.Show("Vui lòng nhập ít nhất Chức vụ hoặc Họ tên người ký trước khi lưu.", "V-docx", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DocumentStandard std = _cboProfileStandard.SelectedIndex == 1
                ? DocumentStandard.HuongDan05Vptw
                : DocumentStandard.NghiDinh30;

            int idx = _cboSavedSigners.SelectedIndex;
            SignerPreset target;
            if (idx >= 0 && idx < _working.SavedSigners.Count)
            {
                // Cập nhật trực tiếp người ký đang chọn (không tạo bản trùng!)
                target = _working.SavedSigners[idx];
                target.Standard = std;
                target.Authority = _txtSignerAuthority.Text.Trim();
                target.Title = _txtSignerTitle.Text.Trim();
                target.FullName = _txtSignerName.Text.Trim();
            }
            else
            {
                target = new SignerPreset
                {
                    Id = Guid.NewGuid().ToString("N"),
                    Standard = std,
                    Authority = _txtSignerAuthority.Text.Trim(),
                    Title = _txtSignerTitle.Text.Trim(),
                    FullName = _txtSignerName.Text.Trim()
                };
                _working.SavedSigners.Add(target);
            }

            AgencyProfile active = CommitEditorFieldsToWorkingProfile();
            if (active != null)
            {
                _working.ApplyProfile(active);
            }
            SyncWorkingToLiveAndPersistDisk();

            _suppressEvents = true;
            try
            {
                RefreshSignersComboAndSelectMatching(active);
                _isDirty = false;
            }
            finally
            {
                _suppressEvents = false;
            }

            SetStatus($"✓ Đã lưu người ký '{target.DisplayLabel}' thành công!", isSaved: true);
            UpdateLivePreview();
        }

        private void OnAddNewSignerPreset(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_txtSignerName.Text) && string.IsNullOrWhiteSpace(_txtSignerTitle.Text))
            {
                MessageBox.Show("Hãy nhập Quyền hạn, Chức vụ và Họ tên người ký mới vào 3 ô bên dưới rồi bấm '+ Thêm mới'.", "V-docx", MessageBoxButtons.OK, MessageBoxIcon.Information);
                _txtSignerName.Focus();
                return;
            }

            DocumentStandard std = _cboProfileStandard.SelectedIndex == 1
                ? DocumentStandard.HuongDan05Vptw
                : DocumentStandard.NghiDinh30;

            var preset = new SignerPreset
            {
                Id = Guid.NewGuid().ToString("N"),
                Standard = std,
                Authority = _txtSignerAuthority.Text.Trim(),
                Title = _txtSignerTitle.Text.Trim(),
                FullName = _txtSignerName.Text.Trim()
            };

            _working.SavedSigners.Add(preset);
            AgencyProfile active = CommitEditorFieldsToWorkingProfile();
            if (active != null)
            {
                _working.ApplyProfile(active);
            }
            SyncWorkingToLiveAndPersistDisk();

            _suppressEvents = true;
            try
            {
                RefreshSignersComboAndSelectMatching(active);
                _isDirty = false;
            }
            finally
            {
                _suppressEvents = false;
            }

            SetStatus($"✓ Đã thêm mới người ký '{preset.DisplayLabel}'!", isSaved: true);
        }

        private void OnDeleteSignerPreset(object sender, EventArgs e)
        {
            int idx = _cboSavedSigners.SelectedIndex;
            if (idx < 0 || idx >= _working.SavedSigners.Count) return;

            string label = _working.SavedSigners[idx].DisplayLabel;
            _working.SavedSigners.RemoveAt(idx);
            SyncWorkingToLiveAndPersistDisk();

            _suppressEvents = true;
            try
            {
                RefreshSignersComboAndSelectMatching(null);
            }
            finally
            {
                _suppressEvents = false;
            }

            SetStatus($"✓ Đã xóa người ký '{label}'.", isSaved: true);
        }

        private void SetStatus(string text, bool isSaved)
        {
            _lblStatus.Text = text;
            _lblStatus.ForeColor = isSaved
                ? Color.FromArgb(25, 135, 84)
                : Color.FromArgb(180, 83, 9);
        }

        private void UpdateLivePreview()
        {
            bool isParty = _cboProfileStandard.SelectedIndex == 1;
            string parent = _txtParentAgency.Text.Trim().ToUpperInvariant();
            string agency = _txtIssuingAgency.Text.Trim().ToUpperInvariant();
            string code = string.IsNullOrWhiteSpace(_txtAgencyCode.Text) ? "..." : _txtAgencyCode.Text.Trim().ToUpperInvariant();
            string dateLine = FormatProfiles.FormatLocationAndDate(_txtLocation.Text, DateTime.Today);
            string numLine = FormatProfiles.FormatDocumentNumber(
                isParty ? DocumentStandard.HuongDan05Vptw : DocumentStandard.NghiDinh30,
                "01",
                isParty ? "CV" : "QĐ",
                code);

            string rightTitle = isParty
                ? "ĐẢNG CỘNG SẢN VIỆT NAM"
                : "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
            string rightSub = isParty
                ? "________________________"
                : "Độc lập - Tự do - Hạnh phúc";
            string leftSep = isParty ? "*" : "_________";
            string recipientsLabel = isParty ? "Nơi nhận: (gạch chân 14pt)" : "Nơi nhận: (nghiêng đậm 12pt)";
            string titleStyleNote = isParty ? "(đứng không đậm 14pt)" : "(đậm 13-14pt)";

            _rtbPreview.Text =
                $"[GÓC TRÁI]                                  [GÓC PHẢI]\r\n" +
                $"{parent,-42}  {rightTitle}\r\n" +
                $"{agency,-42}  {rightSub}\r\n" +
                $"{leftSep,-42}  {dateLine}\r\n" +
                $"{numLine}\r\n" +
                $"--------------------------------------------------------------------------------\r\n" +
                $"{recipientsLabel,-42}  {_txtSignerAuthority.Text.Trim().ToUpperInvariant()}\r\n" +
                $"{"- Như trên;",-42}  {_txtSignerTitle.Text.Trim().ToUpperInvariant()} {titleStyleNote}\r\n" +
                $"{"- Lưu: VT.",-42}  (Chữ ký & Dấu)\r\n" +
                $"{"",-42}  {_txtSignerName.Text.Trim()}";
        }

        private void OnExportJson(object sender, EventArgs e)
        {
            ApplyAllTabValuesToWorking();
            using (var sfd = new SaveFileDialog
            {
                Title = "Xuất cấu hình đơn vị & người ký",
                Filter = "Tệp cấu hình JSON (*.json)|*.json",
                FileName = "V-docx_CauHinhDonVi.json"
            })
            {
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    _settingsStore.SaveToFile(_working, sfd.FileName);
                    MessageBox.Show("Đã xuất cấu hình đơn vị thành công! Bạn có thể chia sẻ tệp này cho đồng nghiệp cùng cơ quan.", "Xuất cấu hình", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void OnImportJson(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog
            {
                Title = "Nhập cấu hình đơn vị & người ký",
                Filter = "Tệp cấu hình JSON (*.json)|*.json"
            })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    AgencySettings imported = _settingsStore.LoadFromFile(ofd.FileName);
                    _working.CopyFrom(imported);
                    BindAllControls();
                    SetStatus("● Đã nạp tệp cấu hình — bấm 'Lưu thông tin & Áp dụng' để lưu lâu dài.", isSaved: false);
                }
            }
        }

        private void ApplyAllTabValuesToWorking()
        {
            AgencyProfile active = CommitEditorFieldsToWorkingProfile();
            if (active != null)
            {
                _working.ApplyProfile(active);
                _working.SyncSignerFromProfile(active);
            }

            // Đồng bộ 1 hồ sơ đại diện đầu tiên của chuẩn còn lại (không ghi đè chuẩn đang hoạt động!)
            DocumentStandard otherStd = _working.DefaultStandard == DocumentStandard.HuongDan05Vptw
                ? DocumentStandard.NghiDinh30
                : DocumentStandard.HuongDan05Vptw;
            AgencyProfile otherProfile = _working.SavedProfiles.FirstOrDefault(p => p.Standard == otherStd);
            if (otherProfile != null)
            {
                if (otherStd == DocumentStandard.HuongDan05Vptw)
                {
                    _working.PartyParentAgency = otherProfile.ParentAgency ?? string.Empty;
                    _working.PartyIssuingAgency = otherProfile.IssuingAgency ?? string.Empty;
                    _working.PartyAgencyCode = otherProfile.AgencyCode ?? string.Empty;
                    _working.PartyLocation = otherProfile.Location ?? string.Empty;
                    _working.PartySignerAuthority = otherProfile.SignerAuthority ?? string.Empty;
                    _working.PartySignerTitle = otherProfile.SignerTitle ?? string.Empty;
                    _working.PartySignerName = otherProfile.SignerName ?? string.Empty;
                }
                else
                {
                    _working.StateParentAgency = otherProfile.ParentAgency ?? string.Empty;
                    _working.StateIssuingAgency = otherProfile.IssuingAgency ?? string.Empty;
                    _working.StateAgencyCode = otherProfile.AgencyCode ?? string.Empty;
                    _working.StateLocation = otherProfile.Location ?? string.Empty;
                    _working.StateSignerAuthority = otherProfile.SignerAuthority ?? string.Empty;
                    _working.StateSignerTitle = otherProfile.SignerTitle ?? string.Empty;
                    _working.StateSignerName = otherProfile.SignerName ?? string.Empty;
                }
            }

            _working.ToneStyle = (TonePlacementStyle)Math.Max(0, _cboToneStyle.SelectedIndex);
            _working.DefaultDuplexMode = _chkDefaultDuplex.Checked
                ? PrintDuplexMode.DoubleSidedMirror
                : PrintDuplexMode.SingleSided;
            _working.NghiDinh30BodyFontSizePt = (double)_numNd30Size.Value;
            _working.HuongDan05BodyFontSizePt = (double)_numHd05Size.Value;
            _working.HuongDan05LineSpacingPt = (double)_numHd05LineSpacing.Value;

            _working.CustomDictionary = _txtCustomDict.Text
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(w => w.Trim())
                .Where(w => w.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private void SyncWorkingToLiveAndPersistDisk()
        {
            ApplyAllTabValuesToWorking();
            _liveSettings.CopyFrom(_working);
            _settingsStore.Save(_liveSettings);
            HasSavedChanges = true;
        }

        private void OnSaveAllAndApplyClicked(object sender, EventArgs e)
        {
            SyncWorkingToLiveAndPersistDisk();
            _isDirty = false;
            DialogResult = DialogResult.OK;
            Close();
        }

        private static decimal ClampDecimal(double value, decimal min, decimal max)
        {
            decimal d = (decimal)value;
            if (d < min) return min;
            if (d > max) return max;
            return d;
        }
    }
}
