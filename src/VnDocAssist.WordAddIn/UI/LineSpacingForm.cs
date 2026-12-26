using System;
using System.Drawing;
using System.Windows.Forms;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại canh khoảng cách giữa các dòng và giữa các đoạn văn bản theo đúng quy định
    /// Nghị định 30/2020/NĐ-CP (1,0–1,5 dòng; đoạn >= 6pt) và Hướng dẫn 05-HD/VPTW (Exactly 18–22pt; đoạn >= 6pt),
    /// hỗ trợ chọn mặc định chuẩn hoặc tùy chỉnh tự do và lưu làm mặc định cho các lần sau.
    /// </summary>
    public sealed class LineSpacingForm : Form
    {
        private readonly AgencySettings _settings;
        private DocumentStandard _selectedStandard;
        private bool _updatingUi;
        private float _dpiScale = 1.0f;

        private RadioButton _radNd30Default;
        private RadioButton _radHd05Default;
        private RadioButton _radCustom;

        private ComboBox _cboMode;
        private NumericUpDown _numLineValue;
        private Label _lblLineUnit;
        private NumericUpDown _numSpaceBefore;
        private NumericUpDown _numSpaceAfter;
        private FlowLayoutPanel _quickChipsPanel;
        private Label _lblCompliance;

        private RadioButton _radScopeDocument;
        private RadioButton _radScopeSelection;
        private CheckBox _chkSkipTables;
        private CheckBox _chkSaveAsDefault;

        public LineSpacingOptions ResultOptions { get; private set; }
        public DocumentStandard SelectedStandard => _selectedStandard;
        public bool SaveAsDefault => _chkSaveAsDefault.Checked;

        public LineSpacingForm(DocumentStandard activeStandard, AgencySettings settings, bool hasTextSelection)
        {
            _selectedStandard = activeStandard;
            _settings = settings ?? new AgencySettings();
            _settings.EnsureDefaults();

            InitializeUi(hasTextSelection);
            LoadDefaultsForStandard(_selectedStandard, useSavedSettings: true);
        }

        private void InitializeUi(bool hasTextSelection)
        {
            _dpiScale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, _dpiScale);

            Text = "V-docx - Canh khoảng cách dòng & đoạn (NĐ 30 & 05-HD/VPTW)";
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.White;

            var scrollBody = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Padding = DpiUiHelper.ScalePadding(12, 10, 12, 8, _dpiScale)
            };

            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            // 1. Nhóm chọn chế độ mặc định / tùy chỉnh
            var grpPreset = new GroupBox
            {
                Text = "1. Chọn quy chuẩn mặc định hoặc tùy chỉnh",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, _dpiScale),
                Margin = new Padding(0, 0, 0, S(8))
            };

            var presetStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            presetStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _radNd30Default = new RadioButton
            {
                Text = "Mặc định Nghị định 30/2020/NĐ-CP (1,0 – 1,5 dòng; cách đoạn ≥ 6pt)",
                AutoSize = true,
                Margin = new Padding(0, S(2), 0, S(4))
            };
            _radNd30Default.CheckedChanged += (s, e) =>
            {
                if (_updatingUi || !_radNd30Default.Checked) return;
                _selectedStandard = DocumentStandard.NghiDinh30;
                LoadDefaultsForStandard(DocumentStandard.NghiDinh30, useSavedSettings: true);
            };

            _radHd05Default = new RadioButton
            {
                Text = "Mặc định Hướng dẫn 05-HD/VPTW (Exactly 18pt; Before 6pt, After 6pt)",
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(4))
            };
            _radHd05Default.CheckedChanged += (s, e) =>
            {
                if (_updatingUi || !_radHd05Default.Checked) return;
                _selectedStandard = DocumentStandard.HuongDan05Vptw;
                LoadDefaultsForStandard(DocumentStandard.HuongDan05Vptw, useSavedSettings: true);
            };

            _radCustom = new RadioButton
            {
                Text = "Tùy chỉnh khoảng cách dòng & đoạn theo ý muốn",
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(2))
            };
            _radCustom.CheckedChanged += (s, e) =>
            {
                if (_updatingUi) return;
                UpdateComplianceLabel();
            };

            presetStack.Controls.Add(_radNd30Default, 0, 0);
            presetStack.Controls.Add(_radHd05Default, 0, 1);
            presetStack.Controls.Add(_radCustom, 0, 2);
            DpiUiHelper.BindWrappingWidth(_radNd30Default, grpPreset, S(34));
            DpiUiHelper.BindWrappingWidth(_radHd05Default, grpPreset, S(34));
            DpiUiHelper.BindWrappingWidth(_radCustom, grpPreset, S(34));
            grpPreset.Controls.Add(presetStack);

            // 2. Nhóm thông số chi tiết + nút chọn nhanh
            var grpParams = new GroupBox
            {
                Text = "2. Thông số giãn dòng & khoảng cách đoạn",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, _dpiScale),
                Margin = new Padding(0, 0, 0, S(8))
            };

            var paramsOuter = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            paramsOuter.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var paramGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 4
            };
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

            paramGrid.Controls.Add(new Label { Text = "Kiểu giãn dòng:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(8), S(4)) }, 0, 0);
            _cboMode = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, S(2), 0, S(4))
            };
            _cboMode.Items.Add("Multiple (bội số dòng - NĐ 30)");
            _cboMode.Items.Add("Exactly (cố định pt - HD 05)");
            _cboMode.Items.Add("At least (tối thiểu pt)");
            _cboMode.SelectedIndexChanged += OnModeComboChanged;
            paramGrid.Controls.Add(_cboMode, 1, 0);
            paramGrid.SetColumnSpan(_cboMode, 3);

            paramGrid.Controls.Add(new Label { Text = "Khoảng cách dòng:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(8), S(4)) }, 0, 1);
            _numLineValue = new NumericUpDown
            {
                Dock = DockStyle.Fill,
                DecimalPlaces = 2,
                Increment = 0.05M,
                Minimum = 0.5M,
                Maximum = 60M,
                Value = 1.15M,
                Margin = new Padding(0, S(2), S(6), S(4))
            };
            _numLineValue.ValueChanged += OnValueEditedByUser;
            paramGrid.Controls.Add(_numLineValue, 1, 1);

            _lblLineUnit = new Label
            {
                Text = "dòng",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Color.FromArgb(64, 64, 64),
                Margin = new Padding(S(4), S(4), 0, S(4))
            };
            paramGrid.Controls.Add(_lblLineUnit, 2, 1);
            paramGrid.SetColumnSpan(_lblLineUnit, 2);

            paramGrid.Controls.Add(new Label { Text = "Trước đoạn (Before):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(8), S(2)) }, 0, 2);
            _numSpaceBefore = new NumericUpDown
            {
                Width = S(82),
                DecimalPlaces = 1,
                Increment = 1M,
                Minimum = 0M,
                Maximum = 72M,
                Value = 6M,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(2), S(8), S(2))
            };
            _numSpaceBefore.ValueChanged += OnValueEditedByUser;
            paramGrid.Controls.Add(_numSpaceBefore, 1, 2);

            paramGrid.Controls.Add(new Label { Text = "Sau đoạn (After):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(6), S(4), S(8), S(2)) }, 2, 2);
            _numSpaceAfter = new NumericUpDown
            {
                Width = S(82),
                DecimalPlaces = 1,
                Increment = 1M,
                Minimum = 0M,
                Maximum = 72M,
                Value = 6M,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(2), 0, S(2))
            };
            _numSpaceAfter.ValueChanged += OnValueEditedByUser;
            paramGrid.Controls.Add(_numSpaceAfter, 3, 2);

            var lblQuick = new Label
            {
                Text = "Chọn nhanh mức chuẩn:",
                AutoSize = true,
                Margin = new Padding(0, S(8), 0, S(4)),
                ForeColor = Color.FromArgb(64, 64, 64)
            };

            _quickChipsPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, S(4))
            };

            _lblCompliance = new Label
            {
                AutoSize = true,
                Margin = new Padding(0, S(4), 0, 0),
                Font = new Font("Segoe UI", 8.5F, FontStyle.Italic)
            };
            DpiUiHelper.BindWrappingWidth(_lblCompliance, grpParams, S(34));

            paramsOuter.Controls.Add(paramGrid, 0, 0);
            paramsOuter.Controls.Add(lblQuick, 0, 1);
            paramsOuter.Controls.Add(_quickChipsPanel, 0, 2);
            paramsOuter.Controls.Add(_lblCompliance, 0, 3);
            grpParams.Controls.Add(paramsOuter);

            // 3. Phạm vi áp dụng & lưu mặc định
            var grpScope = new GroupBox
            {
                Text = "3. Phạm vi áp dụng",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, _dpiScale),
                Margin = Padding.Empty
            };

            var scopeLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            scopeLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var scopeRadios = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, S(2), 0, S(4))
            };

            _radScopeDocument = new RadioButton
            {
                Text = "Toàn bộ nội dung văn bản",
                AutoSize = true,
                Checked = !hasTextSelection,
                Margin = new Padding(0, 0, S(18), S(2))
            };

            _radScopeSelection = new RadioButton
            {
                Text = "Chỉ các đoạn đang bôi đen trong Word",
                AutoSize = true,
                Checked = hasTextSelection,
                Margin = new Padding(0, 0, 0, S(2))
            };

            scopeRadios.Controls.Add(_radScopeDocument);
            scopeRadios.Controls.Add(_radScopeSelection);

            _chkSkipTables = new CheckBox
            {
                Text = "Giữ nguyên Tiêu đề, bảng Quốc hiệu, Nơi nhận, Chữ ký đúng chuẩn Hướng dẫn 05",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, S(2), 0, S(4))
            };

            _chkSaveAsDefault = new CheckBox
            {
                Text = "Lưu thông số này làm mặc định cho các lần chuẩn hóa tiếp theo",
                AutoSize = true,
                Checked = false,
                Margin = new Padding(0, 0, 0, S(2))
            };

            scopeLayout.Controls.Add(scopeRadios, 0, 0);
            scopeLayout.Controls.Add(_chkSkipTables, 0, 1);
            scopeLayout.Controls.Add(_chkSaveAsDefault, 0, 2);
            DpiUiHelper.BindWrappingWidth(_chkSkipTables, grpScope, S(34));
            DpiUiHelper.BindWrappingWidth(_chkSaveAsDefault, grpScope, S(34));
            grpScope.Controls.Add(scopeLayout);

            mainLayout.Controls.Add(grpPreset, 0, 0);
            mainLayout.Controls.Add(grpParams, 0, 1);
            mainLayout.Controls.Add(grpScope, 0, 2);
            scrollBody.Controls.Add(mainLayout);

            // 4. Thanh nút thao tác cố định dưới đáy
            var footerPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = true,
                BackColor = Color.FromArgb(248, 249, 250),
                Padding = DpiUiHelper.ScalePadding(12, 8, 12, 8, _dpiScale)
            };

            var btnCancel = DpiUiHelper.StyleButton(new Button
            {
                Text = "Hủy",
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(S(6), 0, 0, 0)
            }, _dpiScale, minWidth96: 84, minHeight96: 32);

            var btnApply = DpiUiHelper.StyleButton(new Button
            {
                Text = "Áp dụng ngay",
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(S(6), 0, 0, 0)
            }, _dpiScale, minWidth96: 120, minHeight96: 32);
            btnApply.Click += OnApplyClicked;

            var btnResetBaseline = DpiUiHelper.StyleButton(new Button
            {
                Text = "Khôi phục mặc định chuẩn",
                Margin = new Padding(0, 0, S(6), 0)
            }, _dpiScale, minWidth96: 175, minHeight96: 32);
            btnResetBaseline.Click += (s, e) => LoadDefaultsForStandard(_selectedStandard, useSavedSettings: false);

            footerPanel.Controls.Add(btnCancel);
            footerPanel.Controls.Add(btnApply);
            footerPanel.Controls.Add(btnResetBaseline);

            Controls.Add(scrollBody);
            Controls.Add(footerPanel);
            AcceptButton = btnApply;
            CancelButton = btnCancel;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 600, idealHeight96: 560, minWidth96: 460, minHeight96: 380, dpiScale: _dpiScale);
        }

        private void LoadDefaultsForStandard(DocumentStandard standard, bool useSavedSettings)
        {
            _updatingUi = true;
            try
            {
                _selectedStandard = standard;
                _radNd30Default.Checked = standard == DocumentStandard.NghiDinh30;
                _radHd05Default.Checked = standard == DocumentStandard.HuongDan05Vptw;

                LineSpacingOptions opts = useSavedSettings
                    ? FormatProfiles.GetDefaultLineSpacing(standard, _settings)
                    : FormatProfiles.GetStandardBaselineLineSpacing(standard);

                ApplyOptionsToInputs(opts);
                RebuildQuickChips();
            }
            finally
            {
                _updatingUi = false;
            }

            UpdateComplianceLabel();
        }

        private void ApplyOptionsToInputs(LineSpacingOptions opts)
        {
            _cboMode.SelectedIndex = (int)opts.Mode;
            ConfigureNumericForMode(opts.Mode);

            decimal val = (decimal)opts.LineSpacingValue;
            if (val < _numLineValue.Minimum) val = _numLineValue.Minimum;
            if (val > _numLineValue.Maximum) val = _numLineValue.Maximum;
            _numLineValue.Value = val;

            _numSpaceBefore.Value = ClampDecimal((decimal)opts.SpaceBeforePt, _numSpaceBefore.Minimum, _numSpaceBefore.Maximum);
            _numSpaceAfter.Value = ClampDecimal((decimal)opts.SpaceAfterPt, _numSpaceAfter.Minimum, _numSpaceAfter.Maximum);
        }

        private void ConfigureNumericForMode(LineSpacingMode mode)
        {
            if (mode == LineSpacingMode.Multiple)
            {
                _numLineValue.DecimalPlaces = 2;
                _numLineValue.Increment = 0.05M;
                _numLineValue.Minimum = 0.50M;
                _numLineValue.Maximum = 5.00M;
                _lblLineUnit.Text = "dòng (NĐ 30: 1,0 – 1,5)";
            }
            else
            {
                _numLineValue.DecimalPlaces = 1;
                _numLineValue.Increment = 0.5M;
                _numLineValue.Minimum = 8.0M;
                _numLineValue.Maximum = 60.0M;
                _lblLineUnit.Text = mode == LineSpacingMode.Exactly
                    ? "pt (HD 05: 18 – 22 pt)"
                    : "pt (tối thiểu)";
            }
        }

        private void RebuildQuickChips()
        {
            _quickChipsPanel.Controls.Clear();
            LineSpacingMode mode = (LineSpacingMode)Math.Max(0, _cboMode.SelectedIndex);

            if (mode == LineSpacingMode.Multiple)
            {
                AddChip("1,0 (Đơn)", LineSpacingMode.Multiple, 1.0);
                AddChip("1,15 (Chuẩn)", LineSpacingMode.Multiple, 1.15);
                AddChip("1,2", LineSpacingMode.Multiple, 1.2);
                AddChip("1,3", LineSpacingMode.Multiple, 1.3);
                AddChip("1,5", LineSpacingMode.Multiple, 1.5);
            }
            else
            {
                AddChip("18 pt (Mặc định)", LineSpacingMode.Exactly, 18.0);
                AddChip("19 pt", LineSpacingMode.Exactly, 19.0);
                AddChip("20 pt", LineSpacingMode.Exactly, 20.0);
                AddChip("21 pt", LineSpacingMode.Exactly, 21.0);
                AddChip("22 pt", LineSpacingMode.Exactly, 22.0);
            }
        }

        private void AddChip(string label, LineSpacingMode mode, double value)
        {
            var btn = DpiUiHelper.StyleButton(new Button
            {
                Text = label,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(240, 245, 255),
                ForeColor = Color.FromArgb(13, 71, 161),
                Margin = DpiUiHelper.ScalePadding(0, 2, 6, 4, _dpiScale)
            }, _dpiScale, minWidth96: 54, minHeight96: 26, padH96: 8, padV96: 2);
            btn.FlatAppearance.BorderColor = Color.FromArgb(180, 205, 245);
            btn.Click += (s, e) =>
            {
                _updatingUi = true;
                try
                {
                    _cboMode.SelectedIndex = (int)mode;
                    ConfigureNumericForMode(mode);
                    _numLineValue.Value = ClampDecimal((decimal)value, _numLineValue.Minimum, _numLineValue.Maximum);
                }
                finally
                {
                    _updatingUi = false;
                }
                UpdateComplianceLabel();
            };
            _quickChipsPanel.Controls.Add(btn);
        }

        private void OnModeComboChanged(object sender, EventArgs e)
        {
            if (_updatingUi) return;

            LineSpacingMode newMode = (LineSpacingMode)Math.Max(0, _cboMode.SelectedIndex);
            _updatingUi = true;
            try
            {
                ConfigureNumericForMode(newMode);
                _numLineValue.Value = newMode == LineSpacingMode.Multiple ? 1.15M : 18.0M;
                _radCustom.Checked = true;
                RebuildQuickChips();
            }
            finally
            {
                _updatingUi = false;
            }
            UpdateComplianceLabel();
        }

        private void OnValueEditedByUser(object sender, EventArgs e)
        {
            if (_updatingUi) return;
            _updatingUi = true;
            try
            {
                _radCustom.Checked = true;
            }
            finally
            {
                _updatingUi = false;
            }
            UpdateComplianceLabel();
        }

        private LineSpacingOptions BuildCurrentOptions()
        {
            return new LineSpacingOptions
            {
                Mode = (LineSpacingMode)Math.Max(0, _cboMode.SelectedIndex),
                LineSpacingValue = (double)_numLineValue.Value,
                SpaceBeforePt = (double)_numSpaceBefore.Value,
                SpaceAfterPt = (double)_numSpaceAfter.Value,
                ApplyToSelectionOnly = _radScopeSelection.Checked,
                SkipTables = _chkSkipTables.Checked
            };
        }

        private void UpdateComplianceLabel()
        {
            LineSpacingOptions current = BuildCurrentOptions();
            var validation = FormatProfiles.ValidateLineSpacing(_selectedStandard, current);
            _lblCompliance.Text = validation.Message;
            _lblCompliance.ForeColor = validation.IsCompliant
                ? Color.FromArgb(20, 118, 63)
                : Color.FromArgb(180, 83, 9);
        }

        private void OnApplyClicked(object sender, EventArgs e)
        {
            ResultOptions = BuildCurrentOptions();

            if (_chkSaveAsDefault.Checked)
            {
                if (_selectedStandard == DocumentStandard.HuongDan05Vptw && ResultOptions.Mode == LineSpacingMode.Exactly)
                {
                    _settings.HuongDan05LineSpacingPt = ResultOptions.LineSpacingValue;
                    _settings.HuongDan05SpaceBeforePt = ResultOptions.SpaceBeforePt;
                    _settings.HuongDan05SpaceAfterPt = ResultOptions.SpaceAfterPt;
                }
                else if (_selectedStandard == DocumentStandard.NghiDinh30 && ResultOptions.Mode == LineSpacingMode.Multiple)
                {
                    _settings.NghiDinh30LineSpacingMultiple = ResultOptions.LineSpacingValue;
                    _settings.NghiDinh30SpaceBeforePt = ResultOptions.SpaceBeforePt;
                    _settings.NghiDinh30SpaceAfterPt = ResultOptions.SpaceAfterPt;
                }
            }

            DialogResult = DialogResult.OK;
            Close();
        }

        private static decimal ClampDecimal(decimal value, decimal min, decimal max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }
    }
}
