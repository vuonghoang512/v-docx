using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Templates;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại chọn mẫu từ kho 34 mẫu chuẩn (14 mẫu NĐ 30/2020/NĐ-CP + 20 mẫu 05-HD/VPTW gồm 5 mẫu chuyên đề UBKT)
    /// có ô tìm nhanh và tùy chỉnh thông tin trước khi dựng văn bản Word.
    /// </summary>
    public sealed class TemplateGalleryForm : Form
    {
        private readonly AgencySettings _settings;
        private List<TemplateMetadata> _allForStandard = new List<TemplateMetadata>();
        private List<TemplateMetadata> _currentList = new List<TemplateMetadata>();

        private RadioButton _rbNd30;
        private RadioButton _rbHd05;
        private TextBox _txtSearch;
        private ListBox _lstTemplates;
        private Label _lblDescription;

        private TextBox _txtParentAgency;
        private TextBox _txtIssuingAgency;
        private TextBox _txtDocNumber;
        private TextBox _txtAgencyCode;
        private TextBox _txtLocation;
        private DateTimePicker _dtpDate;
        private TextBox _txtSummary;
        private TextBox _txtRecipientsHeader;
        private TextBox _txtDistribution;
        private TextBox _txtSignerAuthority;
        private TextBox _txtSignerTitle;
        private TextBox _txtSignerName;
        private ComboBox _cboQuickSigner;
        private CheckBox _chkDuplexMirror;
        private CheckBox _chkNewDocument;

        public TemplateGenerationRequest ResultRequest { get; private set; }
        public bool CreateNewDocument => _chkNewDocument.Checked;

        public TemplateGalleryForm(AgencySettings settings, DocumentStandard initialStandard)
        {
            _settings = settings ?? new AgencySettings();
            InitializeUi(initialStandard);
            LoadTemplateList(initialStandard);
        }

        private void InitializeUi(DocumentStandard initialStandard)
        {
            float scale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, scale);

            Text = "V-docx - Kho 34 mẫu văn bản chuẩn (NĐ 30/2020/NĐ-CP & HD 05-HD/VPTW)";
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.White;

            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Padding = DpiUiHelper.ScalePadding(12, 10, 12, 6, scale)
            };
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 38F));
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 62F));
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            // Left panel: chọn chuẩn, tìm nhanh, danh sách mẫu & mô tả (co giãn theo DPI)
            var leftLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(0, 0, S(10), 0),
                Margin = Padding.Empty
            };
            leftLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            leftLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var grpStandard = new GroupBox
            {
                Text = "Chọn quy chuẩn",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(8, 4, 8, 6, scale),
                Margin = new Padding(0, 0, 0, S(6))
            };
            var stdStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            stdStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _rbNd30 = new RadioButton
            {
                Text = "Hành chính Nhà nước (NĐ 30 - 14 mẫu)",
                AutoSize = true,
                Checked = initialStandard == DocumentStandard.NghiDinh30,
                Margin = new Padding(0, S(2), 0, S(3))
            };
            _rbHd05 = new RadioButton
            {
                Text = "Văn bản của Đảng (05-HD/VPTW - 20 mẫu)",
                AutoSize = true,
                Checked = initialStandard == DocumentStandard.HuongDan05Vptw,
                Margin = new Padding(0, 0, 0, S(2))
            };
            _rbNd30.CheckedChanged += (s, e) => { if (_rbNd30.Checked) LoadTemplateList(DocumentStandard.NghiDinh30); };
            _rbHd05.CheckedChanged += (s, e) => { if (_rbHd05.Checked) LoadTemplateList(DocumentStandard.HuongDan05Vptw); };
            stdStack.Controls.Add(_rbNd30, 0, 0);
            stdStack.Controls.Add(_rbHd05, 0, 1);
            DpiUiHelper.BindWrappingWidth(_rbNd30, grpStandard, S(28));
            DpiUiHelper.BindWrappingWidth(_rbHd05, grpStandard, S(28));
            grpStandard.Controls.Add(stdStack);

            var searchPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Margin = new Padding(0, 0, 0, S(6))
            };
            searchPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            searchPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var lblSearch = new Label
            {
                Text = "Tìm:",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(4), S(6), S(2))
            };
            _txtSearch = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), 0, S(2)) };
            _txtSearch.TextChanged += (s, e) => ApplyTemplateFilter();
            searchPanel.Controls.Add(lblSearch, 0, 0);
            searchPanel.Controls.Add(_txtSearch, 1, 0);

            _lstTemplates = new ListBox
            {
                Dock = DockStyle.Fill,
                IntegralHeight = false,
                ItemHeight = DpiUiHelper.ComputeListItemHeight(Font, scale, 6),
                Margin = new Padding(0, 0, 0, S(6))
            };
            _lstTemplates.SelectedIndexChanged += OnTemplateSelectionChanged;

            var descBox = new Panel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(0, S(66)),
                BackColor = Color.FromArgb(245, 247, 250),
                BorderStyle = BorderStyle.FixedSingle,
                Padding = DpiUiHelper.ScalePadding(6, 6, 6, 6, scale),
                Margin = Padding.Empty
            };
            _lblDescription = new Label
            {
                AutoSize = true,
                Text = "Chọn một mẫu văn bản ở danh sách trên."
            };
            descBox.Controls.Add(_lblDescription);
            DpiUiHelper.BindWrappingWidth(_lblDescription, descBox, S(18));

            leftLayout.Controls.Add(grpStandard, 0, 0);
            leftLayout.Controls.Add(searchPanel, 0, 1);
            leftLayout.Controls.Add(_lstTemplates, 0, 2);
            leftLayout.Controls.Add(descBox, 0, 3);

            // Right panel: biểu mẫu điền thông tin văn bản có thanh cuộn dọc an toàn
            var grpFields = new GroupBox
            {
                Text = "Thông tin văn bản (tự điền từ cấu hình đơn vị)",
                Dock = DockStyle.Fill,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = Padding.Empty
            };

            var fieldsScroll = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true
            };

            var fields = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Padding = new Padding(0, 0, S(6), 0)
            };
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _txtParentAgency = AddRow(fields, "Cơ quan cấp trên:", 0, scale);
            _txtIssuingAgency = AddRow(fields, "Cơ quan ban hành:", 1, scale);
            _txtDocNumber = AddRow(fields, "Số văn bản:", 2, scale);
            _txtAgencyCode = AddRow(fields, "Ký hiệu cơ quan:", 3, scale);
            _txtLocation = AddRow(fields, "Địa danh:", 4, scale);

            fields.Controls.Add(new Label { Text = "Ngày ban hành:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(8), S(4)) }, 0, 5);
            _dtpDate = new DateTimePicker { Dock = DockStyle.Fill, Format = DateTimePickerFormat.Short, Value = DateTime.Today, Margin = new Padding(0, S(2), 0, S(4)) };
            fields.Controls.Add(_dtpDate, 1, 5);

            _txtSummary = AddRow(fields, "Trích yếu nội dung:", 6, scale);
            _txtRecipientsHeader = AddRow(fields, "Kính gửi / Kính trình:", 7, scale);

            fields.Controls.Add(new Label { Text = "Nơi nhận (mỗi dòng 1 nơi):", AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Left, Padding = new Padding(0, S(4), S(8), 0) }, 0, 8);
            _txtDistribution = new TextBox { Dock = DockStyle.Fill, Multiline = true, Height = S(68), ScrollBars = ScrollBars.Vertical, Margin = new Padding(0, S(2), 0, S(4)) };
            fields.Controls.Add(_txtDistribution, 1, 8);

            fields.Controls.Add(new Label { Text = "Chọn nhanh người ký:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(8), S(4)) }, 0, 9);
            _cboQuickSigner = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, S(2), 0, S(4)) };
            _cboQuickSigner.SelectedIndexChanged += OnQuickSignerChanged;
            fields.Controls.Add(_cboQuickSigner, 1, 9);

            _txtSignerAuthority = AddRow(fields, "Quyền hạn ký:", 10, scale);
            _txtSignerTitle = AddRow(fields, "Chức vụ người ký:", 11, scale);
            _txtSignerName = AddRow(fields, "Họ tên người ký:", 12, scale);

            _chkDuplexMirror = new CheckBox
            {
                Text = "Căn lề in 2 mặt đối xứng (Mirror Margins theo 05-HD/VPTW)",
                AutoSize = true,
                Checked = _settings.DefaultDuplexMode == PrintDuplexMode.DoubleSidedMirror,
                Margin = new Padding(0, S(4), 0, S(3))
            };
            fields.Controls.Add(_chkDuplexMirror, 0, 13);
            fields.SetColumnSpan(_chkDuplexMirror, 2);

            _chkNewDocument = new CheckBox
            {
                Text = "Tạo tài liệu Word mới (bỏ chọn để chèn vào tài liệu đang mở)",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, 0, 0, S(4))
            };
            fields.Controls.Add(_chkNewDocument, 0, 14);
            fields.SetColumnSpan(_chkNewDocument, 2);

            DpiUiHelper.BindWrappingWidth(_chkDuplexMirror, fieldsScroll, S(34));
            DpiUiHelper.BindWrappingWidth(_chkNewDocument, fieldsScroll, S(34));

            fieldsScroll.Controls.Add(fields);
            grpFields.Controls.Add(fieldsScroll);

            // Footer buttons cố định dưới đáy
            var btnPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = true,
                BackColor = Color.FromArgb(248, 249, 250),
                Padding = DpiUiHelper.ScalePadding(12, 8, 12, 8, scale)
            };

            var btnCancel = DpiUiHelper.StyleButton(new Button
            {
                Text = "Hủy",
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(S(6), 0, 0, 0)
            }, scale, minWidth96: 90, minHeight96: 32);

            var btnCreate = DpiUiHelper.StyleButton(new Button
            {
                Text = "Tạo văn bản chuẩn",
                BackColor = Color.FromArgb(0, 102, 204),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Margin = new Padding(0, 0, S(6), 0)
            }, scale, minWidth96: 155, minHeight96: 32);
            btnCreate.Click += OnConfirmCreate;

            btnPanel.Controls.Add(btnCancel);
            btnPanel.Controls.Add(btnCreate);

            mainLayout.Controls.Add(leftLayout, 0, 0);
            mainLayout.Controls.Add(grpFields, 1, 0);

            Controls.Add(mainLayout);
            Controls.Add(btnPanel);
            AcceptButton = btnCreate;
            CancelButton = btnCancel;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 900, idealHeight96: 650, minWidth96: 620, minHeight96: 430, dpiScale: scale);
        }

        private static TextBox AddRow(TableLayoutPanel layout, string label, int rowIndex, float scale)
        {
            int s2 = DpiUiHelper.S(2, scale);
            int s4 = DpiUiHelper.S(4, scale);
            int s8 = DpiUiHelper.S(8, scale);
            layout.Controls.Add(new Label
            {
                Text = label,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, s4, s8, s4)
            }, 0, rowIndex);
            var tb = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, s2, 0, s4) };
            layout.Controls.Add(tb, 1, rowIndex);
            return tb;
        }

        private List<SignerPreset> _currentSigners = new List<SignerPreset>();

        private void LoadTemplateList(DocumentStandard standard)
        {
            _settings.EnsureDefaults();
            _currentSigners = _settings.SavedSigners.Where(s => s.Standard == standard).ToList();
            if (_currentSigners.Count == 0)
            {
                _currentSigners = _settings.SavedSigners.ToList();
            }

            _cboQuickSigner.Items.Clear();
            foreach (SignerPreset s in _currentSigners)
            {
                _cboQuickSigner.Items.Add(s.DisplayLabel);
            }

            string currentSignerName = standard == DocumentStandard.HuongDan05Vptw
                ? _settings.PartySignerName
                : _settings.StateSignerName;
            int signerIdx = _currentSigners.FindIndex(s =>
                string.Equals(s.FullName, currentSignerName, StringComparison.OrdinalIgnoreCase));
            if (signerIdx >= 0)
            {
                _cboQuickSigner.SelectedIndex = signerIdx;
            }

            _allForStandard = TemplateRepository.GetByStandard(standard).ToList();
            if (_txtSearch != null && !string.IsNullOrEmpty(_txtSearch.Text))
            {
                _txtSearch.Text = string.Empty;
            }
            ApplyTemplateFilter();
        }

        private void ApplyTemplateFilter()
        {
            string query = (_txtSearch?.Text ?? string.Empty).Trim();
            _currentList = string.IsNullOrEmpty(query)
                ? _allForStandard.ToList()
                : _allForStandard.Where(t =>
                    (t.DisplayName ?? string.Empty).IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    (t.Description ?? string.Empty).IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    (t.TypeCode ?? string.Empty).IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0).ToList();

            _lstTemplates.BeginUpdate();
            _lstTemplates.Items.Clear();
            foreach (TemplateMetadata tpl in _currentList)
            {
                _lstTemplates.Items.Add(tpl.DisplayName);
            }
            _lstTemplates.EndUpdate();

            if (_lstTemplates.Items.Count > 0)
            {
                _lstTemplates.SelectedIndex = 0;
            }
        }

        private void OnQuickSignerChanged(object sender, EventArgs e)
        {
            int idx = _cboQuickSigner.SelectedIndex;
            if (idx < 0 || idx >= _currentSigners.Count) return;

            SignerPreset s = _currentSigners[idx];
            _txtSignerAuthority.Text = s.Authority;
            _txtSignerTitle.Text = s.Title;
            _txtSignerName.Text = s.FullName;
        }

        private void OnTemplateSelectionChanged(object sender, EventArgs e)
        {
            int idx = _lstTemplates.SelectedIndex;
            if (idx < 0 || idx >= _currentList.Count) return;

            TemplateMetadata meta = _currentList[idx];
            _lblDescription.Text = meta.Description;

            TemplateGenerationRequest def = TemplateRepository.CreateDefaultRequest(meta.Id, _settings);
            _txtParentAgency.Text = def.ParentAgency;
            _txtIssuingAgency.Text = def.IssuingAgency;
            _txtDocNumber.Text = def.DocumentNumber;
            _txtAgencyCode.Text = def.AgencyCode;
            _txtLocation.Text = def.Location;
            _txtSummary.Text = def.Summary;
            _txtRecipientsHeader.Text = def.RecipientsHeader;
            _txtDistribution.Text = string.Join(Environment.NewLine, def.DistributionList);
            _txtSignerAuthority.Text = def.SignerAuthority;
            _txtSignerTitle.Text = def.SignerTitle;
            _txtSignerName.Text = def.SignerName;
        }

        private void OnConfirmCreate(object sender, EventArgs e)
        {
            int idx = _lstTemplates.SelectedIndex;
            if (idx < 0 || idx >= _currentList.Count) return;

            TemplateMetadata meta = _currentList[idx];
            List<string> distList = _txtDistribution.Text
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(s => s.Trim())
                .Where(s => s.Length > 0)
                .ToList();

            ResultRequest = new TemplateGenerationRequest
            {
                TemplateId = meta.Id,
                Standard = meta.Standard,
                TemplateType = meta.TemplateType,
                ParentAgency = _txtParentAgency.Text.Trim(),
                IssuingAgency = _txtIssuingAgency.Text.Trim(),
                DocumentNumber = _txtDocNumber.Text.Trim(),
                AgencyCode = _txtAgencyCode.Text.Trim(),
                Location = _txtLocation.Text.Trim(),
                IssueDate = _dtpDate.Value.Date,
                Summary = _txtSummary.Text.Trim(),
                RecipientsHeader = _txtRecipientsHeader.Text.Trim(),
                DistributionList = distList,
                SignerAuthority = _txtSignerAuthority.Text.Trim(),
                SignerTitle = _txtSignerTitle.Text.Trim(),
                SignerName = _txtSignerName.Text.Trim(),
                DuplexMode = _chkDuplexMirror.Checked ? PrintDuplexMode.DoubleSidedMirror : PrintDuplexMode.SingleSided
            };

            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
