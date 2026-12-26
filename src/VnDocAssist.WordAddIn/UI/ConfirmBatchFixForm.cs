using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Đại diện cho một nhóm các lỗi giống nhau trong văn bản để sửa hàng loạt trong 1 thao tác.
    /// </summary>
    public sealed class ProposedFixGroup
    {
        public string GroupKey { get; set; } = string.Empty;
        public string CategoryLabel { get; set; } = string.Empty;
        public string OriginalDisplay { get; set; } = string.Empty;
        public string ReplacementDisplay { get; set; } = string.Empty;
        public string RawReplacement { get; set; } = string.Empty;
        public string Reason { get; set; } = string.Empty;
        public string SampleContext { get; set; } = string.Empty;
        public List<ProofingIssue> Occurrences { get; set; } = new List<ProofingIssue>();
        public bool Selected { get; set; } = true;
    }

    /// <summary>
    /// Hộp thoại xem trước và xác nhận trước khi tự động sửa lỗi theo ngữ cảnh (nhóm sẵn các lỗi giống nhau).
    /// Văn bản chỉ thay đổi khi người dùng bấm "Đồng ý sửa".
    /// </summary>
    public sealed class ConfirmBatchFixForm : Form
    {
        private readonly List<ProposedFixGroup> _groups;
        private ListView _lvGroups;
        private TextBox _txtContext;
        private Label _lblSelectionCount;
        private Button _btnConfirm;
        private bool _updatingChecks;

        public List<ProposedFixGroup> ApprovedGroups { get; private set; } = new List<ProposedFixGroup>();

        public ConfirmBatchFixForm(IList<ProposedFixGroup> groups, string scopeTitle)
        {
            _groups = groups != null ? groups.ToList() : new List<ProposedFixGroup>();
            InitializeUi(scopeTitle ?? "toàn bộ văn bản");
            PopulateList();
            UpdateSelectionSummary();
        }

        private void InitializeUi(string scopeTitle)
        {
            float scale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, scale);

            Text = $"{AppMetadata.AppName} - Xem trước & Xác nhận sửa lỗi theo ngữ cảnh";
            Font = new Font("Segoe UI", 9.2F);
            BackColor = Color.White;

            int totalOccurrences = _groups.Sum(g => g.Occurrences.Count);

            // Header banner (AutoSize + tự xuống dòng)
            var headerPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = Color.FromArgb(240, 247, 255),
                Padding = DpiUiHelper.ScalePadding(14, 10, 14, 10, scale)
            };
            headerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var lblHeading = new Label
            {
                Text = $"V-docx đề xuất sửa {totalOccurrences} lỗi ({_groups.Count} nhóm lỗi giống nhau) — {scopeTitle}",
                Font = new Font("Segoe UI", 10.2F, FontStyle.Bold),
                ForeColor = Color.FromArgb(13, 71, 161),
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(4))
            };

            var lblGuide = new Label
            {
                Text = "Kiểm tra nhanh danh sách bên dưới. Bỏ tích những mục bạn muốn giữ nguyên — văn bản chỉ thay đổi sau khi bấm \"Đồng ý sửa\".",
                Font = new Font("Segoe UI", 8.8F),
                ForeColor = Color.FromArgb(55, 65, 81),
                AutoSize = true,
                Margin = Padding.Empty
            };

            headerPanel.Controls.Add(lblHeading, 0, 0);
            headerPanel.Controls.Add(lblGuide, 0, 1);

            DpiUiHelper.BindWrappingWidth(lblHeading, headerPanel, S(34));
            DpiUiHelper.BindWrappingWidth(lblGuide, headerPanel, S(34));

            // Bottom area: Context preview + thanh nút tự xuống dòng khi màn hình nhỏ
            var bottomPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = Color.FromArgb(248, 249, 250),
                Padding = DpiUiHelper.ScalePadding(14, 8, 14, 10, scale)
            };
            bottomPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var lblCtxTitle = new Label
            {
                Text = "Ngữ cảnh mẫu trong văn bản (bấm vào một dòng phía trên để xem):",
                AutoSize = true,
                Font = new Font("Segoe UI", 8.8F, FontStyle.Bold),
                ForeColor = Color.FromArgb(75, 85, 99),
                Margin = new Padding(0, 0, 0, S(4))
            };

            _txtContext = new TextBox
            {
                Dock = DockStyle.Fill,
                Height = S(56),
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(250, 250, 245),
                Font = new Font("Segoe UI", 9F),
                Margin = new Padding(0, 0, 0, S(8))
            };

            var actionBar = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Margin = Padding.Empty
            };
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));
            actionBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));

            var leftActions = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = Padding.Empty
            };

            var btnSelectAll = DpiUiHelper.StyleButton(new Button
            {
                Text = "Chọn tất cả",
                Margin = new Padding(0, S(2), S(6), S(2))
            }, scale, minWidth96: 88, minHeight96: 30);
            btnSelectAll.Click += (s, e) => SetAllChecked(true);

            var btnUnselectAll = DpiUiHelper.StyleButton(new Button
            {
                Text = "Bỏ chọn hết",
                Margin = new Padding(0, S(2), S(8), S(2))
            }, scale, minWidth96: 90, minHeight96: 30);
            btnUnselectAll.Click += (s, e) => SetAllChecked(false);

            _lblSelectionCount = new Label
            {
                AutoSize = true,
                Font = new Font("Segoe UI", 8.8F, FontStyle.Italic),
                ForeColor = Color.FromArgb(55, 65, 81),
                Margin = new Padding(0, S(8), S(6), S(2))
            };

            leftActions.Controls.Add(btnSelectAll);
            leftActions.Controls.Add(btnUnselectAll);
            leftActions.Controls.Add(_lblSelectionCount);

            var rightActions = new FlowLayoutPanel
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
                Text = "Không sửa",
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(S(6), S(2), 0, S(2))
            }, scale, minWidth96: 90, minHeight96: 34);

            _btnConfirm = DpiUiHelper.StyleButton(new Button
            {
                Text = "Đồng ý sửa",
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.2F, FontStyle.Bold),
                Margin = new Padding(S(6), S(2), 0, S(2))
            }, scale, minWidth96: 145, minHeight96: 34);
            _btnConfirm.Click += OnConfirmClicked;

            rightActions.Controls.Add(btnCancel);
            rightActions.Controls.Add(_btnConfirm);

            actionBar.Controls.Add(leftActions, 0, 0);
            actionBar.Controls.Add(rightActions, 1, 0);

            bottomPanel.Controls.Add(lblCtxTitle, 0, 0);
            bottomPanel.Controls.Add(_txtContext, 0, 1);
            bottomPanel.Controls.Add(actionBar, 0, 2);

            // Center ListView với cột chia tỷ lệ tự động
            var listWrapper = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = DpiUiHelper.ScalePadding(14, 8, 14, 6, scale)
            };

            _lvGroups = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                CheckBoxes = true,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                MultiSelect = false
            };
            _lvGroups.Columns.Add("Nội dung lỗi", S(155));
            _lvGroups.Columns.Add("Đề xuất sửa thành", S(155));
            _lvGroups.Columns.Add("Số chỗ", S(70));
            _lvGroups.Columns.Add("Ghi chú", S(220));
            _lvGroups.SelectedIndexChanged += OnGroupSelected;
            _lvGroups.ItemChecked += OnGroupItemChecked;

            DpiUiHelper.AttachProportionalColumns(
                _lvGroups,
                new[] { 0.25, 0.25, 0.13, 0.37 },
                new[] { 105, 105, 58, 130 },
                scale);

            listWrapper.Controls.Add(_lvGroups);

            Controls.Add(listWrapper);
            Controls.Add(bottomPanel);
            Controls.Add(headerPanel);
            AcceptButton = _btnConfirm;
            CancelButton = btnCancel;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 700, idealHeight96: 520, minWidth96: 500, minHeight96: 360, dpiScale: scale);
        }

        private void PopulateList()
        {
            _updatingChecks = true;
            _lvGroups.BeginUpdate();
            try
            {
                _lvGroups.Items.Clear();
                foreach (ProposedFixGroup group in _groups)
                {
                    var item = new ListViewItem(group.OriginalDisplay)
                    {
                        Checked = group.Selected,
                        Tag = group
                    };
                    item.SubItems.Add(group.ReplacementDisplay);
                    item.SubItems.Add($"{group.Occurrences.Count} chỗ");
                    item.SubItems.Add(group.Reason);

                    if (group.Occurrences.Count > 1)
                    {
                        item.ForeColor = Color.FromArgb(13, 71, 161);
                    }

                    _lvGroups.Items.Add(item);
                }

                if (_lvGroups.Items.Count > 0)
                {
                    _lvGroups.Items[0].Selected = true;
                }
            }
            finally
            {
                _lvGroups.EndUpdate();
                _updatingChecks = false;
            }
        }

        private void SetAllChecked(bool isChecked)
        {
            _updatingChecks = true;
            try
            {
                foreach (ListViewItem item in _lvGroups.Items)
                {
                    item.Checked = isChecked;
                    if (item.Tag is ProposedFixGroup g)
                    {
                        g.Selected = isChecked;
                    }
                }
            }
            finally
            {
                _updatingChecks = false;
            }
            UpdateSelectionSummary();
        }

        private void OnGroupSelected(object sender, EventArgs e)
        {
            if (_lvGroups.SelectedItems.Count == 0)
            {
                _txtContext.Clear();
                return;
            }

            if (_lvGroups.SelectedItems[0].Tag is ProposedFixGroup group)
            {
                string paraList = string.Join(", ", group.Occurrences.Select(o => o.ParagraphIndex).Distinct().Take(6));
                if (group.Occurrences.Select(o => o.ParagraphIndex).Distinct().Count() > 6)
                {
                    paraList += "...";
                }

                _txtContext.Text =
                    $"{group.SampleContext}\r\n" +
                    $"Xuất hiện tại {group.Occurrences.Count} vị trí (đoạn: {paraList}).";
            }
        }

        private void OnGroupItemChecked(object sender, ItemCheckedEventArgs e)
        {
            if (_updatingChecks) return;
            if (e.Item?.Tag is ProposedFixGroup g)
            {
                g.Selected = e.Item.Checked;
            }
            UpdateSelectionSummary();
        }

        private void UpdateSelectionSummary()
        {
            int selectedGroups = 0;
            int selectedOccurrences = 0;
            foreach (ProposedFixGroup g in _groups)
            {
                if (g.Selected)
                {
                    selectedGroups++;
                    selectedOccurrences += g.Occurrences.Count;
                }
            }

            _lblSelectionCount.Text = $"Đã chọn: {selectedOccurrences} lỗi ({selectedGroups} nhóm)";
            _btnConfirm.Enabled = selectedOccurrences > 0;
            _btnConfirm.Text = selectedOccurrences > 0
                ? $"Đồng ý sửa ({selectedOccurrences} lỗi)"
                : "Đồng ý sửa";
        }

        private void OnConfirmClicked(object sender, EventArgs e)
        {
            ApprovedGroups = _groups.Where(g => g.Selected && g.Occurrences.Count > 0).ToList();
            if (ApprovedGroups.Count == 0)
            {
                MessageBox.Show(
                    "Bạn chưa tích chọn lỗi nào để sửa.",
                    AppMetadata.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
