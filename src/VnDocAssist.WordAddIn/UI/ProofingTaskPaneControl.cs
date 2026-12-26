using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Standards;
using Word = Microsoft.Office.Interop.Word;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Bảng soát lỗi tinh gọn, trực quan cho người dùng phổ thông:
    /// - Tự động gom nhóm các lỗi giống nhau để sửa hàng loạt trong 1 bấm.
    /// - Tự đề xuất phương án sửa theo ngữ cảnh và LUÔN hỏi xác nhận trước khi thay đổi văn bản.
    /// - Bôi đỏ vị trí lỗi chính tả trên trang Word để dễ nhận biết.
    /// </summary>
    public sealed class ProofingTaskPaneControl : UserControl
    {
        private sealed class IssueGroupViewModel
        {
            public string GroupKey { get; set; } = string.Empty;
            public string ErrorLabel { get; set; } = string.Empty;
            public string SuggestionLabel { get; set; } = string.Empty;
            public string RawReplacement { get; set; } = string.Empty;
            public bool IsTextFixable { get; set; }
            public bool IsFormattingRule { get; set; }
            public List<ProofingIssue> Occurrences { get; set; } = new List<ProofingIssue>();
            public int ActiveOccurrenceIndex { get; set; }

            public ProofingIssue PrimaryIssue => Occurrences.Count > 0
                ? Occurrences[Math.Max(0, Math.Min(ActiveOccurrenceIndex, Occurrences.Count - 1))]
                : null;
        }

        private readonly ThisAddIn _addIn;
        private List<ProofingIssue> _allIssues = new List<ProofingIssue>();
        private List<IssueGroupViewModel> _groups = new List<IssueGroupViewModel>();
        private ProofingMode _activeMode = ProofingMode.All;
        private bool _updatingModeUi;

        private ComboBox _cboStandard;
        private RadioButton _radModeSpelling;
        private RadioButton _radModePresentation;
        private RadioButton _radModeAll;
        private CheckBox _chkHighlightRed;
        private Button _btnScan;
        private Label _lblSummary;
        private ListView _lvGroups;
        private TextBox _txtContext;
        private TextBox _txtReplacement;
        private Button _btnFixSelected;
        private Button _btnAutoFixContextual;
        private Button _btnNextOccurrence;
        private Button _btnIgnore;
        private Button _btnAddDict;
        private Button _btnClearHighlights;

        public ProofingMode ActiveMode => _activeMode;

        public ProofingTaskPaneControl(ThisAddIn addIn)
        {
            _addIn = addIn ?? throw new ArgumentNullException(nameof(addIn));
            InitializeUi();
            SyncStandardSelection();
            SetProofingMode(ProofingMode.All, rescan: false);
        }

        private void InitializeUi()
        {
            float scale = DpiUiHelper.GetEffectiveDpiScale(this, DpiUiHelper.GetActiveWordHwnd(_addIn.Application));
            int S(int px) => DpiUiHelper.S(px, scale);

            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.White;
            Padding = DpiUiHelper.ScalePadding(8, 8, 8, 6, scale);

            // 1. Phần trên: Chọn chuẩn + Quét lại + 3 chế độ đơn giản (AutoSize tự co giãn theo DPI)
            var topPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Padding = new Padding(0, 0, 0, S(6))
            };
            topPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            topPanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            var lblTitle = new Label
            {
                Text = "V-docx — Soát & Sửa lỗi thông minh (Offline)",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold),
                ForeColor = Color.FromArgb(13, 71, 161),
                Margin = new Padding(0, 0, 0, S(4))
            };
            topPanel.Controls.Add(lblTitle, 0, 0);
            topPanel.SetColumnSpan(lblTitle, 2);

            _cboStandard = new ComboBox
            {
                Dock = DockStyle.Fill,
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, S(2), 0, S(2))
            };
            _cboStandard.Items.Add("Nghị định 30/2020/NĐ-CP");
            _cboStandard.Items.Add("Hướng dẫn 05-HD/VPTW (Đảng)");
            _cboStandard.SelectedIndexChanged += (s, e) =>
            {
                _addIn.ActiveStandard = _cboStandard.SelectedIndex == 1
                    ? DocumentStandard.HuongDan05Vptw
                    : DocumentStandard.NghiDinh30;
            };
            topPanel.Controls.Add(_cboStandard, 0, 1);

            _btnScan = DpiUiHelper.StyleButton(new Button
            {
                Text = "Quét lại",
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Margin = new Padding(S(6), 0, 0, 0)
            }, scale, minWidth96: 74, minHeight96: 26, padH96: 10, padV96: 2);
            _btnScan.Click += (s, e) => RunScan();
            topPanel.Controls.Add(_btnScan, 1, 1);

            var modePanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, S(6), 0, S(2))
            };

            _radModeSpelling = new RadioButton { Text = "Chính tả", AutoSize = true, Margin = new Padding(0, 0, S(10), S(2)) };
            _radModeSpelling.CheckedChanged += (s, e) =>
            {
                if (!_updatingModeUi && _radModeSpelling.Checked)
                {
                    SetProofingMode(ProofingMode.SpellingOnly, rescan: true);
                }
            };

            _radModePresentation = new RadioButton { Text = "Trình bày & Thể thức", AutoSize = true, Margin = new Padding(0, 0, S(10), S(2)) };
            _radModePresentation.CheckedChanged += (s, e) =>
            {
                if (!_updatingModeUi && _radModePresentation.Checked)
                {
                    SetProofingMode(ProofingMode.PresentationAndFormatOnly, rescan: true);
                }
            };

            _radModeAll = new RadioButton { Text = "Tất cả", AutoSize = true, Checked = true, Margin = new Padding(0, 0, 0, S(2)) };
            _radModeAll.CheckedChanged += (s, e) =>
            {
                if (!_updatingModeUi && _radModeAll.Checked)
                {
                    SetProofingMode(ProofingMode.All, rescan: true);
                }
            };

            modePanel.Controls.Add(_radModeSpelling);
            modePanel.Controls.Add(_radModePresentation);
            modePanel.Controls.Add(_radModeAll);
            topPanel.Controls.Add(modePanel, 0, 2);
            topPanel.SetColumnSpan(modePanel, 2);

            _chkHighlightRed = new CheckBox
            {
                Text = "Tự bôi đỏ lỗi chính tả trên trang Word",
                AutoSize = true,
                Checked = true,
                ForeColor = Color.FromArgb(165, 29, 45),
                Margin = new Padding(0, S(2), 0, S(2))
            };
            topPanel.Controls.Add(_chkHighlightRed, 0, 3);
            topPanel.SetColumnSpan(_chkHighlightRed, 2);

            _lblSummary = new Label
            {
                Text = "Bấm \"Quét lại\" để kiểm tra văn bản hiện tại.",
                AutoSize = true,
                ForeColor = Color.FromArgb(55, 65, 81),
                Margin = new Padding(0, S(4), 0, S(2))
            };
            topPanel.Controls.Add(_lblSummary, 0, 4);
            topPanel.SetColumnSpan(_lblSummary, 2);

            // 2. Phần dưới: AutoSize TableLayoutPanel — KHÔNG dùng chiều cao cố định để không cắt nút ở DPI 150%-200%
            var bottomPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                Padding = new Padding(0, S(6), 0, 0)
            };
            bottomPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _txtContext = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                Height = S(62),
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.FromArgb(250, 250, 245),
                Font = new Font("Segoe UI", 8.8F),
                Margin = new Padding(0, 0, 0, S(6))
            };
            bottomPanel.Controls.Add(_txtContext, 0, 0);

            var replacePanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                Margin = new Padding(0, 0, 0, S(6))
            };
            replacePanel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            replacePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            replacePanel.Controls.Add(new Label
            {
                Text = "Sửa thành:",
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(4), S(6), S(2))
            }, 0, 0);

            _txtReplacement = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, S(2), 0, S(2)) };
            _txtReplacement.TextChanged += (s, e) => UpdateActionButtons();
            replacePanel.Controls.Add(_txtReplacement, 1, 0);
            bottomPanel.Controls.Add(replacePanel, 0, 1);

            _btnFixSelected = DpiUiHelper.StyleButton(new Button
            {
                Text = "Sửa lỗi đang chọn (Hỏi xác nhận)",
                Dock = DockStyle.Fill,
                Enabled = false,
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, S(5))
            }, scale, minWidth96: 120, minHeight96: 32, padH96: 8, padV96: 4);
            _btnFixSelected.Click += OnFixSelectedGroup;
            bottomPanel.Controls.Add(_btnFixSelected, 0, 2);

            _btnAutoFixContextual = DpiUiHelper.StyleButton(new Button
            {
                Text = "Tự sửa theo ngữ cảnh (Xem trước & Hỏi trước khi sửa)",
                Dock = DockStyle.Fill,
                Enabled = false,
                BackColor = Color.FromArgb(25, 135, 84),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Margin = new Padding(0, 0, 0, S(6))
            }, scale, minWidth96: 120, minHeight96: 34, padH96: 8, padV96: 4);
            _btnAutoFixContextual.Click += OnAutoFixContextualWithPreview;
            bottomPanel.Controls.Add(_btnAutoFixContextual, 0, 3);

            // Hàng nút phụ tự xuống dòng khi khung bên phải hẹp hoặc phóng đại DPI cao
            var secondaryRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, S(4))
            };

            _btnNextOccurrence = DpiUiHelper.StyleButton(new Button
            {
                Text = "Xem chỗ kế",
                Enabled = false,
                Margin = new Padding(0, 0, S(4), S(4))
            }, scale, minWidth96: 76, minHeight96: 27, padH96: 7, padV96: 2);
            _btnNextOccurrence.Click += OnJumpNextOccurrence;

            _btnIgnore = DpiUiHelper.StyleButton(new Button
            {
                Text = "Bỏ qua",
                Enabled = false,
                Margin = new Padding(0, 0, S(4), S(4))
            }, scale, minWidth96: 60, minHeight96: 27, padH96: 7, padV96: 2);
            _btnIgnore.Click += OnIgnoreSelectedGroup;

            _btnAddDict = DpiUiHelper.StyleButton(new Button
            {
                Text = "Thêm từ điển",
                Enabled = false,
                Margin = new Padding(0, 0, S(4), S(4))
            }, scale, minWidth96: 84, minHeight96: 27, padH96: 7, padV96: 2);
            _btnAddDict.Click += OnAddToDictionary;

            _btnClearHighlights = DpiUiHelper.StyleButton(new Button
            {
                Text = "Xóa bôi đỏ",
                ForeColor = Color.FromArgb(165, 29, 45),
                Margin = new Padding(0, 0, 0, S(4))
            }, scale, minWidth96: 74, minHeight96: 27, padH96: 7, padV96: 2);
            _btnClearHighlights.Click += OnClearAllHighlights;

            secondaryRow.Controls.Add(_btnNextOccurrence);
            secondaryRow.Controls.Add(_btnIgnore);
            secondaryRow.Controls.Add(_btnAddDict);
            secondaryRow.Controls.Add(_btnClearHighlights);
            bottomPanel.Controls.Add(secondaryRow, 0, 4);

            var lblFooterCredit = new Label
            {
                Text = AppMetadata.ShortCopyrightLine,
                AutoSize = true,
                Font = new Font("Segoe UI", 7.6F, FontStyle.Italic),
                ForeColor = Color.FromArgb(115, 120, 128),
                Margin = Padding.Empty
            };
            bottomPanel.Controls.Add(lblFooterCredit, 0, 5);

            // Tự cập nhật chiều rộng xuống dòng khi người dùng kéo rộng/hẹp bảng tác vụ
            DpiUiHelper.BindWrappingWidth(lblTitle, this, S(24));
            DpiUiHelper.BindWrappingWidth(_chkHighlightRed, this, S(24));
            DpiUiHelper.BindWrappingWidth(_lblSummary, this, S(24));
            DpiUiHelper.BindWrappingWidth(lblFooterCredit, this, S(24));

            // Thu gọn nhẹ ô ngữ cảnh nếu cửa sổ Word có chiều cao thấp (màn hình nhỏ / chia đôi cửa sổ)
            SizeChanged += (s, e) =>
            {
                int desiredCtxHeight = Height > 0 && Height < S(560) ? S(44) : S(62);
                if (_txtContext.Height != desiredCtxHeight)
                {
                    _txtContext.Height = desiredCtxHeight;
                }
            };

            // 3. Danh sách lỗi đã gom nhóm gọn gàng ở giữa (cột tự chia tỷ lệ)
            _lvGroups = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                MultiSelect = false
            };
            _lvGroups.Columns.Add("Lỗi phát hiện", S(145));
            _lvGroups.Columns.Add("Đề xuất sửa", S(145));
            _lvGroups.Columns.Add("Số chỗ", S(64));
            _lvGroups.SelectedIndexChanged += OnGroupSelected;
            _lvGroups.DoubleClick += (s, e) => OnFixSelectedGroup(s, e);

            DpiUiHelper.AttachProportionalColumns(
                _lvGroups,
                new[] { 0.41, 0.41, 0.18 },
                new[] { 90, 90, 54 },
                scale);

            Controls.Add(_lvGroups);
            Controls.Add(bottomPanel);
            Controls.Add(topPanel);
        }

        public void SyncStandardSelection()
        {
            int idx = _addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? 1 : 0;
            if (_cboStandard.SelectedIndex != idx)
            {
                _cboStandard.SelectedIndex = idx;
            }
        }

        public void SetProofingMode(ProofingMode mode, bool rescan)
        {
            _activeMode = mode;
            _updatingModeUi = true;
            try
            {
                _radModeSpelling.Checked = mode == ProofingMode.SpellingOnly;
                _radModePresentation.Checked = mode == ProofingMode.PresentationAndFormatOnly;
                _radModeAll.Checked = mode == ProofingMode.All;
            }
            finally
            {
                _updatingModeUi = false;
            }

            if (rescan)
            {
                RunScan();
            }
        }

        public void RunScan()
        {
            try
            {
                Word.Document doc = _addIn.Application?.ActiveDocument;
                if (doc == null)
                {
                    _lblSummary.Text = "Chưa có tài liệu Word nào đang mở.";
                    return;
                }

                Cursor = Cursors.WaitCursor;
                DocumentSnapshot snapshot = _addIn.DocumentScanner.CaptureSnapshot(doc, _activeMode);
                _allIssues = _addIn.ProofingEngine.Analyze(snapshot, _addIn.ActiveStandard, _addIn.CurrentSettings, _activeMode);

                // Bôi đỏ trực tiếp các lỗi chính tả tìm được trên trang Word để dễ quan sát
                int highlightedCount = 0;
                if (_chkHighlightRed.Checked && (_activeMode == ProofingMode.SpellingOnly || _activeMode == ProofingMode.All))
                {
                    highlightedCount = _addIn.DocumentScanner.HighlightSpellingIssues(doc, _allIssues);
                }

                BuildAndBindGroups();

                if (_allIssues.Count == 0)
                {
                    _lblSummary.Text = _activeMode == ProofingMode.SpellingOnly
                        ? "Rất tốt! Không phát hiện lỗi chính tả tiếng Việt."
                        : _activeMode == ProofingMode.PresentationAndFormatOnly
                            ? "Rất tốt! Không phát hiện lỗi trình bày hay thể thức."
                            : "Rất tốt! Không phát hiện lỗi chính tả hay trình bày.";
                }
                else
                {
                    string redNote = highlightedCount > 0 ? $" • đã bôi đỏ {highlightedCount} chỗ" : string.Empty;
                    _lblSummary.Text = $"Tìm thấy {_allIssues.Count} lỗi (gom thành {_groups.Count} nhóm){redNote}.";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi quét văn bản: " + ex.Message, AppMetadata.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private void BuildAndBindGroups()
        {
            var groupMap = new Dictionary<string, IssueGroupViewModel>(StringComparer.Ordinal);
            var orderedGroups = new List<IssueGroupViewModel>();

            foreach (ProofingIssue issue in _allIssues)
            {
                bool isFormatting = issue.Category == IssueCategory.FormattingAndLayout ||
                                    (issue.RuleId != null && issue.RuleId.StartsWith("FMT_", StringComparison.OrdinalIgnoreCase));
                bool isTextFixable = !isFormatting &&
                                     issue.ParagraphIndex > 0 && issue.Length > 0 &&
                                     issue.Category != IssueCategory.Encoding;

                string key = isTextFixable
                    ? $"{issue.RuleId}|{(issue.OriginalText ?? string.Empty).ToLowerInvariant()}|{(issue.SuggestedReplacement ?? string.Empty).ToLowerInvariant()}"
                    : $"SINGLE|{issue.RuleId}|{issue.ParagraphIndex}|{orderedGroups.Count}";

                if (!groupMap.TryGetValue(key, out IssueGroupViewModel vm))
                {
                    vm = new IssueGroupViewModel
                    {
                        GroupKey = key,
                        ErrorLabel = BuildFriendlyErrorLabel(issue),
                        SuggestionLabel = BuildFriendlySuggestionLabel(issue, isTextFixable, isFormatting),
                        RawReplacement = issue.SuggestedReplacement ?? string.Empty,
                        IsTextFixable = isTextFixable,
                        IsFormattingRule = isFormatting
                    };
                    groupMap[key] = vm;
                    orderedGroups.Add(vm);
                }

                vm.Occurrences.Add(issue);
            }

            // Ưu tiên hiển thị các nhóm có đề xuất sửa sẵn và xuất hiện nhiều lần lên trước
            _groups = orderedGroups
                .OrderByDescending(g => g.IsTextFixable && HasValidSuggestion(g))
                .ThenByDescending(g => g.Occurrences.Count)
                .ToList();

            _lvGroups.BeginUpdate();
            _lvGroups.Items.Clear();
            foreach (IssueGroupViewModel group in _groups)
            {
                var item = new ListViewItem(group.ErrorLabel) { Tag = group };
                item.SubItems.Add(group.SuggestionLabel);
                string countText = group.Occurrences.Count > 1
                    ? $"{group.Occurrences.Count} chỗ"
                    : (group.PrimaryIssue != null && group.PrimaryIssue.ParagraphIndex > 0 ? "1 chỗ" : "Trang");
                item.SubItems.Add(countText);

                if (group.Occurrences.Count > 1)
                {
                    item.ForeColor = Color.FromArgb(13, 71, 161);
                }
                else if (group.PrimaryIssue?.Severity == IssueSeverity.Error)
                {
                    item.ForeColor = Color.FromArgb(180, 35, 24);
                }
                else
                {
                    item.ForeColor = Color.FromArgb(146, 64, 14);
                }

                _lvGroups.Items.Add(item);
            }
            _lvGroups.EndUpdate();

            _txtContext.Clear();
            _txtReplacement.Clear();
            UpdateActionButtons();

            // Tự động chọn dòng đầu tiên để người dùng thấy ngay ngữ cảnh và nút sửa
            if (_lvGroups.Items.Count > 0)
            {
                _lvGroups.Items[0].Selected = true;
            }
        }

        private IssueGroupViewModel GetSelectedGroup()
        {
            if (_lvGroups.SelectedItems.Count == 0)
            {
                return null;
            }
            return _lvGroups.SelectedItems[0].Tag as IssueGroupViewModel;
        }

        private void OnGroupSelected(object sender, EventArgs e)
        {
            IssueGroupViewModel group = GetSelectedGroup();
            if (group == null || group.PrimaryIssue == null)
            {
                _txtContext.Clear();
                _txtReplacement.Clear();
                UpdateActionButtons();
                return;
            }

            group.ActiveOccurrenceIndex = 0;
            DisplayActiveOccurrence(group, jumpInWord: true);
        }

        private void DisplayActiveOccurrence(IssueGroupViewModel group, bool jumpInWord)
        {
            ProofingIssue issue = group.PrimaryIssue;
            if (issue == null) return;

            string posInfo = group.Occurrences.Count > 1
                ? $"Vị trí {group.ActiveOccurrenceIndex + 1}/{group.Occurrences.Count} (Đoạn {issue.ParagraphIndex}) — có {group.Occurrences.Count} chỗ giống nhau."
                : (issue.ParagraphIndex > 0 ? $"Đoạn {issue.ParagraphIndex}." : "Áp dụng toàn trang/toàn bài.");

            string ctxLine = !string.IsNullOrWhiteSpace(issue.ContextSnippet)
                ? $"Ngữ cảnh: {issue.ContextSnippet}\r\n"
                : string.Empty;

            _txtContext.Text = $"{ctxLine}{issue.Message}\r\n({posInfo})";
            _txtReplacement.Text = issue.SuggestedReplacement ?? string.Empty;

            UpdateActionButtons();

            if (jumpInWord && issue.ParagraphIndex > 0)
            {
                try
                {
                    _addIn.DocumentScanner.SelectIssue(_addIn.Application.ActiveDocument, issue);
                }
                catch
                {
                    // Bỏ qua nếu đoạn vừa thay đổi
                }
            }
        }

        private void UpdateActionButtons()
        {
            IssueGroupViewModel group = GetSelectedGroup();
            ProofingIssue issue = group?.PrimaryIssue;

            int autoFixableGroups = CountAutoFixableGroups();
            int autoFixableOccurrences = CountAutoFixableOccurrences();
            _btnAutoFixContextual.Enabled = autoFixableOccurrences > 0;
            _btnAutoFixContextual.Text = autoFixableOccurrences > 0
                ? $"Tự sửa theo ngữ cảnh ({autoFixableOccurrences} lỗi / {autoFixableGroups} nhóm)..."
                : "Tự sửa theo ngữ cảnh (Chưa có đề xuất tự động)";

            if (group == null || issue == null)
            {
                _btnFixSelected.Enabled = false;
                _btnFixSelected.Text = "Sửa lỗi đang chọn";
                _btnNextOccurrence.Enabled = false;
                _btnIgnore.Enabled = false;
                _btnAddDict.Enabled = false;
                return;
            }

            _btnNextOccurrence.Enabled = group.Occurrences.Count > 1;
            _btnIgnore.Enabled = true;
            _btnAddDict.Enabled = issue.Category == IssueCategory.Spelling && !string.IsNullOrWhiteSpace(issue.OriginalText);

            if (group.IsFormattingRule)
            {
                _btnFixSelected.Enabled = true;
                _btnFixSelected.Text = "Chuẩn hóa thể thức ngay (Hỏi xác nhận)";
            }
            else if (group.IsTextFixable)
            {
                bool isExplicitDelete = issue.RuleId == "PUNC_LEADING_SPACES";
                bool hasReplacement = isExplicitDelete || _txtReplacement.Text.Length > 0;
                _btnFixSelected.Enabled = hasReplacement;
                _btnFixSelected.Text = group.Occurrences.Count > 1
                    ? $"Sửa lỗi này ({group.Occurrences.Count} chỗ giống nhau)..."
                    : "Sửa lỗi đang chọn...";
            }
            else
            {
                _btnFixSelected.Enabled = false;
                _btnFixSelected.Text = "Sửa lỗi đang chọn";
            }
        }

        private void OnJumpNextOccurrence(object sender, EventArgs e)
        {
            IssueGroupViewModel group = GetSelectedGroup();
            if (group == null || group.Occurrences.Count <= 1) return;

            group.ActiveOccurrenceIndex = (group.ActiveOccurrenceIndex + 1) % group.Occurrences.Count;
            DisplayActiveOccurrence(group, jumpInWord: true);
        }

        private void OnFixSelectedGroup(object sender, EventArgs e)
        {
            IssueGroupViewModel group = GetSelectedGroup();
            ProofingIssue issue = group?.PrimaryIssue;
            if (group == null || issue == null) return;

            // Trường hợp 1: Lỗi thể thức trang (khổ giấy, lề, giãn dòng, số trang)
            if (group.IsFormattingRule)
            {
                DialogResult askFmt = MessageBox.Show(
                    $"Phát hiện lỗi thể thức:\n• {issue.Message}\n\nBạn có đồng ý để V-docx tự chuẩn hóa lại thể thức toàn bài theo quy chuẩn đang chọn không?",
                    $"{AppMetadata.AppName} - Xác nhận chuẩn hóa",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);

                if (askFmt == DialogResult.Yes)
                {
                    try
                    {
                        var detected = _addIn.FormatApplier.ApplyStandardToDocumentWithAutoDetect(
                            _addIn.Application.ActiveDocument,
                            _addIn.ActiveStandard,
                            _addIn.ActiveDuplexMode,
                            _addIn.CurrentSettings);
                        if (detected.IsAutoDetected)
                        {
                            _addIn.ActiveStandard = detected.DetectedStandard;
                            SyncStandardSelection();
                        }
                        RunScan();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Lỗi khi chuẩn hóa thể thức: " + ex.Message, AppMetadata.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                return;
            }

            if (!group.IsTextFixable) return;

            bool isExplicitDelete = issue.RuleId == "PUNC_LEADING_SPACES";
            string targetReplacement = _txtReplacement.Text;
            if (!isExplicitDelete && string.IsNullOrEmpty(targetReplacement))
            {
                MessageBox.Show(
                    "Vui lòng nhập từ đúng vào ô \"Sửa thành:\" trước khi bấm sửa (để không bao giờ làm mất chữ).",
                    AppMetadata.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                _txtReplacement.Focus();
                return;
            }

            string displayOrig = FormatVisibleToken(issue.OriginalText);
            string displayRep = isExplicitDelete && targetReplacement.Length == 0
                ? "(xóa khoảng trắng thừa)"
                : $"\"{targetReplacement}\"";
            string ctxText = !string.IsNullOrWhiteSpace(issue.ContextSnippet)
                ? $"\n• Ngữ cảnh: {issue.ContextSnippet}"
                : string.Empty;

            try
            {
                // Trường hợp 2: Có nhiều lỗi giống nhau -> hỏi sửa hàng loạt hoặc chỉ 1 chỗ
                if (group.Occurrences.Count > 1)
                {
                    DialogResult askBatch = MessageBox.Show(
                        $"V-docx đề xuất sửa lỗi theo ngữ cảnh:\n" +
                        $"• Lỗi phát hiện: {displayOrig} (xuất hiện {group.Occurrences.Count} chỗ giống nhau)\n" +
                        $"• Sửa thành: {displayRep}{ctxText}\n\n" +
                        $"Bạn có muốn thay đổi không?\n" +
                        $"• Bấm YES: Sửa hàng loạt cả {group.Occurrences.Count} chỗ giống nhau (khuyên dùng).\n" +
                        $"• Bấm NO: Chỉ sửa 1 chỗ đang xem.\n" +
                        $"• Bấm Cancel: Không sửa.",
                        $"{AppMetadata.AppName} - Xác nhận sửa hàng loạt",
                        MessageBoxButtons.YesNoCancel,
                        MessageBoxIcon.Question);

                    if (askBatch == DialogResult.Cancel) return;

                    if (askBatch == DialogResult.Yes)
                    {
                        var fixes = new List<(ProofingIssue Issue, string Replacement)>();
                        foreach (ProofingIssue occ in group.Occurrences)
                        {
                            string matched = MatchCaseForOccurrence(occ.OriginalText, targetReplacement, isExplicitDelete);
                            fixes.Add((occ, matched));
                        }

                        int fixedCount = _addIn.DocumentScanner.ApplyBatchFixes(_addIn.Application.ActiveDocument, fixes);
                        RunScan();
                        MessageBox.Show(
                            fixedCount > 0
                                ? $"Đã sửa hàng loạt {fixedCount}/{group.Occurrences.Count} chỗ giống nhau.\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)"
                                : "Không thể áp dụng sửa lỗi (có thể nội dung vừa được chỉnh sửa thủ công). Hãy thử lại sau khi quét.",
                            AppMetadata.AppName,
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                        return;
                    }
                }
                else
                {
                    // Trường hợp 3: 1 lỗi đơn lẻ -> LUÔN hỏi xác nhận trước khi sửa
                    DialogResult askOne = MessageBox.Show(
                        $"V-docx đề xuất sửa lỗi theo ngữ cảnh:\n" +
                        $"• Trước: {displayOrig}\n" +
                        $"• Sau:   {displayRep}{ctxText}\n\n" +
                        $"Bạn có đồng ý thay đổi không?",
                        $"{AppMetadata.AppName} - Xác nhận sửa lỗi",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);

                    if (askOne != DialogResult.Yes) return;
                }

                bool ok = _addIn.DocumentScanner.ApplySingleFix(
                    _addIn.Application.ActiveDocument,
                    issue,
                    targetReplacement);

                if (ok)
                {
                    RunScan();
                }
                else
                {
                    MessageBox.Show(
                        "Không khớp chính xác vị trí chữ cần sửa (có thể đoạn văn bản vừa bị sửa tay). V-docx đã sẵn sàng để bạn bấm 'Quét lại'.",
                        AppMetadata.AppName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể sửa lỗi này: " + ex.Message, AppMetadata.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void OnAutoFixContextualWithPreview(object sender, EventArgs e)
        {
            var proposedGroups = new List<ProposedFixGroup>();
            foreach (IssueGroupViewModel g in _groups)
            {
                if (!g.IsTextFixable || !HasValidSuggestion(g) || g.PrimaryIssue == null)
                {
                    continue;
                }

                ProofingIssue first = g.PrimaryIssue;
                bool isExplicitDelete = first.RuleId == "PUNC_LEADING_SPACES";
                proposedGroups.Add(new ProposedFixGroup
                {
                    GroupKey = g.GroupKey,
                    CategoryLabel = first.CategoryDisplayName,
                    OriginalDisplay = g.ErrorLabel,
                    ReplacementDisplay = isExplicitDelete && string.IsNullOrEmpty(g.RawReplacement)
                        ? "(xóa khoảng trắng thừa)"
                        : g.RawReplacement,
                    RawReplacement = g.RawReplacement,
                    Reason = first.Message,
                    SampleContext = !string.IsNullOrWhiteSpace(first.ContextSnippet)
                        ? first.ContextSnippet
                        : first.OriginalText,
                    Occurrences = g.Occurrences.ToList(),
                    Selected = true
                });
            }

            if (proposedGroups.Count == 0)
            {
                MessageBox.Show(
                    "Không có lỗi nào có đề xuất sửa tự động theo ngữ cảnh trong danh sách hiện tại.",
                    AppMetadata.AppName,
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            string scopeTitle = _activeMode == ProofingMode.SpellingOnly
                ? "Chính tả"
                : _activeMode == ProofingMode.PresentationAndFormatOnly
                    ? "Trình bày"
                    : "Chính tả & Trình bày";

            using (var confirmDialog = new ConfirmBatchFixForm(proposedGroups, scopeTitle))
            {
                if (confirmDialog.ShowDialog(FindForm()) != DialogResult.OK || confirmDialog.ApprovedGroups.Count == 0)
                {
                    return;
                }

                var fixes = new List<(ProofingIssue Issue, string Replacement)>();
                foreach (ProposedFixGroup approved in confirmDialog.ApprovedGroups)
                {
                    foreach (ProofingIssue occ in approved.Occurrences)
                    {
                        bool isExplicitDelete = occ.RuleId == "PUNC_LEADING_SPACES";
                        string replacement = !string.IsNullOrEmpty(occ.SuggestedReplacement) || isExplicitDelete
                            ? occ.SuggestedReplacement ?? string.Empty
                            : MatchCaseForOccurrence(occ.OriginalText, approved.RawReplacement, isExplicitDelete);
                        fixes.Add((occ, replacement));
                    }
                }

                try
                {
                    Cursor = Cursors.WaitCursor;
                    int appliedCount = _addIn.DocumentScanner.ApplyBatchFixes(_addIn.Application.ActiveDocument, fixes);
                    RunScan();
                    MessageBox.Show(
                        appliedCount > 0
                            ? $"Đã sửa xong {appliedCount} lỗi theo đúng các mục bạn đã xác nhận (giữ nguyên toàn bộ định dạng & hình ảnh).\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)"
                            : "Không có vị trí nào được thay đổi.",
                        AppMetadata.AppName,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi khi áp dụng sửa hàng loạt: " + ex.Message, AppMetadata.AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    Cursor = Cursors.Default;
                }
            }
        }

        private void OnAddToDictionary(object sender, EventArgs e)
        {
            IssueGroupViewModel group = GetSelectedGroup();
            ProofingIssue issue = group?.PrimaryIssue;
            if (group == null || issue == null || string.IsNullOrWhiteSpace(issue.OriginalText)) return;

            foreach (ProofingIssue occ in group.Occurrences)
            {
                try
                {
                    _addIn.DocumentScanner.ClearHighlightForIssue(_addIn.Application.ActiveDocument, occ);
                }
                catch
                {
                    // Bỏ qua an toàn
                }
            }

            string term = issue.OriginalText.Trim();
            if (!_addIn.CurrentSettings.CustomDictionary.Contains(term))
            {
                _addIn.CurrentSettings.CustomDictionary.Add(term);
                _addIn.SaveSettings();
            }
            RunScan();
        }

        private void OnIgnoreSelectedGroup(object sender, EventArgs e)
        {
            IssueGroupViewModel group = GetSelectedGroup();
            if (group == null) return;

            foreach (ProofingIssue occ in group.Occurrences)
            {
                try
                {
                    if (occ.Category == IssueCategory.Spelling)
                    {
                        _addIn.DocumentScanner.ClearHighlightForIssue(_addIn.Application.ActiveDocument, occ);
                    }
                }
                catch
                {
                    // Bỏ qua an toàn
                }
                _allIssues.Remove(occ);
            }

            BuildAndBindGroups();
            _lblSummary.Text = _allIssues.Count == 0
                ? "Đã xử lý xong toàn bộ danh sách lỗi."
                : $"Còn {_allIssues.Count} lỗi ({_groups.Count} nhóm).";
        }

        private void OnClearAllHighlights(object sender, EventArgs e)
        {
            try
            {
                Word.Document doc = _addIn.Application?.ActiveDocument;
                if (doc != null)
                {
                    _addIn.DocumentScanner.ClearAllSpellingHighlights(doc);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể xóa bôi đỏ: " + ex.Message, AppMetadata.AppName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private int CountAutoFixableGroups()
        {
            return _groups.Count(g => g.IsTextFixable && HasValidSuggestion(g));
        }

        private int CountAutoFixableOccurrences()
        {
            return _groups.Where(g => g.IsTextFixable && HasValidSuggestion(g)).Sum(g => g.Occurrences.Count);
        }

        private static bool HasValidSuggestion(IssueGroupViewModel group)
        {
            if (group == null || group.PrimaryIssue == null) return false;
            if (group.PrimaryIssue.RuleId == "PUNC_LEADING_SPACES") return true;
            return !string.IsNullOrEmpty(group.RawReplacement);
        }

        private static string BuildFriendlyErrorLabel(ProofingIssue issue)
        {
            if (issue == null) return string.Empty;
            if (issue.RuleId == "PUNC_DOUBLE_SPACE") return "Thừa dấu cách liên tiếp";
            if (issue.RuleId == "PUNC_LEADING_SPACES") return "Thừa dấu cách đầu dòng";
            if (issue.RuleId == "PUNC_SPACE_BEFORE") return $"Thừa cách trước '{(issue.OriginalText ?? string.Empty).Trim()}'";
            if (issue.RuleId == "PUNC_SPACE_AFTER") return $"Thiếu cách sau '{(issue.OriginalText ?? string.Empty).Trim()}'";

            if (!string.IsNullOrWhiteSpace(issue.OriginalText))
            {
                string trimmed = issue.OriginalText.Trim();
                return trimmed.Length > 28 ? trimmed.Substring(0, 27) + "…" : trimmed;
            }

            return issue.Message.Length > 30 ? issue.Message.Substring(0, 29) + "…" : issue.Message;
        }

        private static string BuildFriendlySuggestionLabel(ProofingIssue issue, bool isTextFixable, bool isFormatting)
        {
            if (issue == null) return string.Empty;
            if (isFormatting) return "Chuẩn hóa thể thức";
            if (!isTextFixable) return "Xem hướng dẫn";
            if (issue.RuleId == "PUNC_LEADING_SPACES") return "Xóa cách thừa đầu dòng";
            if (issue.RuleId == "PUNC_DOUBLE_SPACE") return "Gộp thành 1 dấu cách";
            if (!string.IsNullOrEmpty(issue.SuggestedReplacement))
            {
                return issue.SuggestedReplacement.Length > 28
                    ? issue.SuggestedReplacement.Substring(0, 27) + "…"
                    : issue.SuggestedReplacement;
            }
            return "(Nhập từ đúng)";
        }

        private static string FormatVisibleToken(string text)
        {
            if (string.IsNullOrEmpty(text)) return "(trống)";
            if (string.IsNullOrWhiteSpace(text)) return $"({text.Length} khoảng trắng thừa)";
            return $"\"{text}\"";
        }

        private static string MatchCaseForOccurrence(string original, string replacement, bool isExplicitDelete)
        {
            if (isExplicitDelete || string.IsNullOrEmpty(replacement) || string.IsNullOrEmpty(original))
            {
                return replacement ?? string.Empty;
            }

            string trimmedOrig = original.Trim();
            if (trimmedOrig.Length == 0) return replacement;

            bool allUpper = trimmedOrig.Any(char.IsLetter) && trimmedOrig.Where(char.IsLetter).All(char.IsUpper);
            if (allUpper)
            {
                return replacement.ToUpper();
            }

            if (char.IsUpper(trimmedOrig[0]) && char.IsLetter(replacement[0]) && char.IsLower(replacement[0]))
            {
                return char.ToUpper(replacement[0]) + replacement.Substring(1);
            }

            return replacement;
        }
    }
}
