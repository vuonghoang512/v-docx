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
            Text = $"{AppMetadata.AppName} - Xem trước & Xác nhận sửa lỗi theo ngữ cảnh";
            ClientSize = new Size(650, 485);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Segoe UI", 9.5F);
            BackColor = Color.White;

            int totalOccurrences = _groups.Sum(g => g.Occurrences.Count);

            // Header banner
            var headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 76,
                BackColor = Color.FromArgb(240, 247, 255),
                Padding = new Padding(14, 10, 14, 8)
            };

            var lblHeading = new Label
            {
                Text = $"V-docx đề xuất sửa {totalOccurrences} lỗi ({_groups.Count} nhóm lỗi giống nhau) — {scopeTitle}",
                Font = new Font("Segoe UI", 10.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(13, 71, 161),
                AutoSize = true,
                Location = new Point(14, 10)
            };

            var lblGuide = new Label
            {
                Text = "Kiểm tra nhanh danh sách bên dưới. Bỏ tích những mục bạn muốn giữ nguyên — văn bản chỉ thay đổi sau khi bấm \"Đồng ý sửa\".",
                Font = new Font("Segoe UI", 8.8F),
                ForeColor = Color.FromArgb(55, 65, 81),
                AutoSize = false,
                Size = new Size(620, 34),
                Location = new Point(14, 34)
            };

            headerPanel.Controls.Add(lblHeading);
            headerPanel.Controls.Add(lblGuide);

            // Bottom area: Context preview + quick select + Confirm/Cancel
            var bottomPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 148,
                Padding = new Padding(14, 6, 14, 10)
            };

            var lblCtxTitle = new Label
            {
                Text = "Ngữ cảnh mẫu trong văn bản (bấm vào một dòng phía trên để xem):",
                AutoSize = true,
                Font = new Font("Segoe UI", 8.8F, FontStyle.Bold),
                ForeColor = Color.FromArgb(75, 85, 99),
                Location = new Point(14, 6)
            };

            _txtContext = new TextBox
            {
                Location = new Point(14, 26),
                Size = new Size(622, 54),
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(250, 250, 245),
                Font = new Font("Segoe UI", 9F)
            };

            var btnSelectAll = new Button
            {
                Text = "Chọn tất cả",
                Location = new Point(14, 92),
                Size = new Size(92, 32)
            };
            btnSelectAll.Click += (s, e) => SetAllChecked(true);

            var btnUnselectAll = new Button
            {
                Text = "Bỏ chọn hết",
                Location = new Point(112, 92),
                Size = new Size(96, 32)
            };
            btnUnselectAll.Click += (s, e) => SetAllChecked(false);

            _lblSelectionCount = new Label
            {
                Location = new Point(216, 99),
                Size = new Size(165, 22),
                Font = new Font("Segoe UI", 8.8F, FontStyle.Italic),
                ForeColor = Color.FromArgb(55, 65, 81)
            };

            _btnConfirm = new Button
            {
                Text = "Đồng ý sửa",
                Location = new Point(386, 90),
                Size = new Size(150, 36),
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };
            _btnConfirm.Click += OnConfirmClicked;

            var btnCancel = new Button
            {
                Text = "Không sửa",
                Location = new Point(542, 90),
                Size = new Size(94, 36),
                DialogResult = DialogResult.Cancel
            };

            bottomPanel.Controls.Add(lblCtxTitle);
            bottomPanel.Controls.Add(_txtContext);
            bottomPanel.Controls.Add(btnSelectAll);
            bottomPanel.Controls.Add(btnUnselectAll);
            bottomPanel.Controls.Add(_lblSelectionCount);
            bottomPanel.Controls.Add(_btnConfirm);
            bottomPanel.Controls.Add(btnCancel);

            // Center ListView
            var listWrapper = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(14, 8, 14, 4)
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
            _lvGroups.Columns.Add("Nội dung lỗi", 155);
            _lvGroups.Columns.Add("Đề xuất sửa thành", 155);
            _lvGroups.Columns.Add("Số chỗ", 68);
            _lvGroups.Columns.Add("Ghi chú", 220);
            _lvGroups.SelectedIndexChanged += OnGroupSelected;
            _lvGroups.ItemChecked += OnGroupItemChecked;

            listWrapper.Controls.Add(_lvGroups);

            Controls.Add(listWrapper);
            Controls.Add(bottomPanel);
            Controls.Add(headerPanel);
            AcceptButton = _btnConfirm;
            CancelButton = btnCancel;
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
