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
            Text = "V-docx - Kho 34 mẫu văn bản chuẩn (NĐ 30/2020/NĐ-CP & HD 05-HD/VPTW)";
            Font = new Font("Segoe UI", 9F);
            Size = new Size(880, 640);
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;

            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 2,
                Padding = new Padding(12)
            };
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 325F));
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48F));

            // Left panel: chọn chuẩn, tìm nhanh & danh sách mẫu
            var leftPanel = new Panel { Dock = DockStyle.Fill, Padding = new Padding(0, 0, 10, 0) };
            var grpStandard = new GroupBox { Text = "Chọn quy chuẩn", Dock = DockStyle.Top, Height = 72, Padding = new Padding(8, 4, 8, 4) };
            _rbNd30 = new RadioButton { Text = "Hành chính Nhà nước (NĐ 30 - 14 mẫu)", Dock = DockStyle.Top, Checked = initialStandard == DocumentStandard.NghiDinh30 };
            _rbHd05 = new RadioButton { Text = "Văn bản của Đảng (05-HD/VPTW - 20 mẫu)", Dock = DockStyle.Top, Checked = initialStandard == DocumentStandard.HuongDan05Vptw };
            _rbNd30.CheckedChanged += (s, e) => { if (_rbNd30.Checked) LoadTemplateList(DocumentStandard.NghiDinh30); };
            _rbHd05.CheckedChanged += (s, e) => { if (_rbHd05.Checked) LoadTemplateList(DocumentStandard.HuongDan05Vptw); };
            grpStandard.Controls.Add(_rbHd05);
            grpStandard.Controls.Add(_rbNd30);

            var searchPanel = new Panel { Dock = DockStyle.Top, Height = 34, Padding = new Padding(0, 6, 0, 4) };
            var lblSearch = new Label { Text = "Tìm:", Dock = DockStyle.Left, Width = 34, TextAlign = ContentAlignment.MiddleLeft };
            _txtSearch = new TextBox { Dock = DockStyle.Fill };
            _txtSearch.TextChanged += (s, e) => ApplyTemplateFilter();
            searchPanel.Controls.Add(_txtSearch);
            searchPanel.Controls.Add(lblSearch);

            _lblDescription = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 76,
                BackColor = Color.FromArgb(245, 247, 250),
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(6),
                Text = "Chọn một mẫu văn bản ở danh sách trên."
            };

            _lstTemplates = new ListBox
            {
                Dock = DockStyle.Fill,
                IntegralHeight = false,
                ItemHeight = 22
            };
            _lstTemplates.SelectedIndexChanged += OnTemplateSelectionChanged;

            leftPanel.Controls.Add(_lstTemplates);
            leftPanel.Controls.Add(_lblDescription);
            leftPanel.Controls.Add(searchPanel);
            leftPanel.Controls.Add(grpStandard);

            // Right panel: biểu mẫu điền thông tin văn bản
            var grpFields = new GroupBox { Text = "Thông tin văn bản (tự điền từ cấu hình đơn vị)", Dock = DockStyle.Fill, Padding = new Padding(10) };
            var fields = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                AutoScroll = true
            };
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 145F));
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _txtParentAgency = AddRow(fields, "Cơ quan cấp trên:", 0);
            _txtIssuingAgency = AddRow(fields, "Cơ quan ban hành:", 1);
            _txtDocNumber = AddRow(fields, "Số văn bản:", 2);
            _txtAgencyCode = AddRow(fields, "Ký hiệu cơ quan:", 3);
            _txtLocation = AddRow(fields, "Địa danh:", 4);

            fields.Controls.Add(new Label { Text = "Ngày ban hành:", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 5);
            _dtpDate = new DateTimePicker { Dock = DockStyle.Fill, Format = DateTimePickerFormat.Short, Value = DateTime.Today };
            fields.Controls.Add(_dtpDate, 1, 5);

            _txtSummary = AddRow(fields, "Trích yếu nội dung:", 6);
            _txtRecipientsHeader = AddRow(fields, "Kính gửi / Kính trình:", 7);

            fields.Controls.Add(new Label { Text = "Nơi nhận (mỗi dòng 1 nơi):", AutoSize = true, Anchor = AnchorStyles.Top | AnchorStyles.Left, Padding = new Padding(0, 4, 0, 0) }, 0, 8);
            _txtDistribution = new TextBox { Dock = DockStyle.Fill, Multiline = true, Height = 64, ScrollBars = ScrollBars.Vertical };
            fields.Controls.Add(_txtDistribution, 1, 8);

            fields.Controls.Add(new Label { Text = "Chọn nhanh người ký:", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 9);
            _cboQuickSigner = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
            _cboQuickSigner.SelectedIndexChanged += OnQuickSignerChanged;
            fields.Controls.Add(_cboQuickSigner, 1, 9);

            _txtSignerAuthority = AddRow(fields, "Quyền hạn ký:", 10);
            _txtSignerTitle = AddRow(fields, "Chức vụ người ký:", 11);
            _txtSignerName = AddRow(fields, "Họ tên người ký:", 12);

            _chkDuplexMirror = new CheckBox { Text = "Căn lề in 2 mặt đối xứng (Mirror Margins theo 05-HD/VPTW)", AutoSize = true, Checked = _settings.DefaultDuplexMode == PrintDuplexMode.DoubleSidedMirror };
            fields.Controls.Add(_chkDuplexMirror, 1, 13);

            _chkNewDocument = new CheckBox { Text = "Tạo tài liệu Word mới (bỏ chọn để chèn vào tài liệu đang mở)", AutoSize = true, Checked = true };
            fields.Controls.Add(_chkNewDocument, 1, 14);

            grpFields.Controls.Add(fields);

            // Footer buttons
            var btnPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(0, 8, 0, 0)
            };

            var btnCancel = new Button { Text = "Hủy", Width = 95, Height = 32, DialogResult = DialogResult.Cancel };
            var btnCreate = new Button
            {
                Text = "Tạo văn bản chuẩn",
                Width = 155,
                Height = 32,
                BackColor = Color.FromArgb(0, 102, 204),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnCreate.Click += OnConfirmCreate;

            btnPanel.Controls.Add(btnCancel);
            btnPanel.Controls.Add(btnCreate);

            mainLayout.Controls.Add(leftPanel, 0, 0);
            mainLayout.Controls.Add(grpFields, 1, 0);
            mainLayout.Controls.Add(btnPanel, 0, 1);
            mainLayout.SetColumnSpan(btnPanel, 2);

            Controls.Add(mainLayout);
            AcceptButton = btnCreate;
            CancelButton = btnCancel;
        }

        private static TextBox AddRow(TableLayoutPanel layout, string label, int rowIndex)
        {
            layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left }, 0, rowIndex);
            var tb = new TextBox { Dock = DockStyle.Fill };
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
