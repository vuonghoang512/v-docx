using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using VnDocAssist.Core.Models;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại chèn hình ảnh cố định (không nhảy chữ, không bị cắt xén dưới chuẩn 05-HD/VPTW)
    /// và hỗ trợ 1 chạm cố định toàn bộ ảnh trôi nổi đang có trong tài liệu Word.
    /// </summary>
    public sealed class InsertLockedImageForm : Form
    {
        private readonly List<string> _selectedPaths = new List<string>();

        private ListBox _lstFiles;
        private RadioButton _rbOneCol;
        private RadioButton _rbTwoCol;
        private ComboBox _cboWidth;
        private CheckBox _chkCaption;
        private TextBox _txtCaption;
        private Button _btnInsert;

        public LockedImageOptions ResultOptions { get; private set; }

        public InsertLockedImageForm()
        {
            InitializeUi();
        }

        private void InitializeUi()
        {
            float scale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, scale);

            Text = "V-docx - Chèn hình ảnh cố định (không nhảy văn bản)";
            Font = new Font("Segoe UI", 9.2F);
            BackColor = Color.White;

            var bannerPanel = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = Color.FromArgb(236, 244, 255),
                Padding = DpiUiHelper.ScalePadding(14, 10, 14, 10, scale)
            };

            var lblBanner = new Label
            {
                AutoSize = true,
                ForeColor = Color.FromArgb(16, 56, 120),
                Text = "Hình ảnh được nhúng trực tiếp vào file Word, khóa cố định trong khung không viền, tự đặt giãn dòng Single (không bị cắt đầu ảnh ở chuẩn 05-HD/VPTW) và không làm chữ nhảy lung tung."
            };
            bannerPanel.Controls.Add(lblBanner);
            DpiUiHelper.BindWrappingWidth(lblBanner, bannerPanel, S(34));

            var contentScroll = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Padding = DpiUiHelper.ScalePadding(12, 10, 12, 8, scale)
            };

            var contentLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            contentLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            // 1. Chọn tệp ảnh
            var grpFiles = new GroupBox
            {
                Text = "1. Chọn hình ảnh cần chèn (có thể chọn nhiều ảnh cùng lúc)",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = new Padding(0, 0, 0, S(8))
            };

            var filesGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            filesGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var fileBtns = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, 0, 0, S(6))
            };

            var btnBrowse = DpiUiHelper.StyleButton(new Button
            {
                Text = "+ Chọn ảnh từ máy tính...",
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(0, 0, S(6), S(4))
            }, scale, minWidth96: 185, minHeight96: 30);
            btnBrowse.Click += OnBrowseClick;

            var btnRemove = DpiUiHelper.StyleButton(new Button
            {
                Text = "Xóa ảnh chọn",
                Margin = new Padding(0, 0, S(6), S(4))
            }, scale, minWidth96: 100, minHeight96: 30);
            btnRemove.Click += OnRemoveSelectedClick;

            var btnClear = DpiUiHelper.StyleButton(new Button
            {
                Text = "Xóa tất cả",
                Margin = new Padding(0, 0, 0, S(4))
            }, scale, minWidth96: 88, minHeight96: 30);
            btnClear.Click += (s, e) =>
            {
                _selectedPaths.Clear();
                RefreshFileList();
            };

            fileBtns.Controls.Add(btnBrowse);
            fileBtns.Controls.Add(btnRemove);
            fileBtns.Controls.Add(btnClear);

            _lstFiles = new ListBox
            {
                Dock = DockStyle.Fill,
                Height = S(86),
                HorizontalScrollbar = true,
                IntegralHeight = false,
                ItemHeight = DpiUiHelper.ComputeListItemHeight(Font, scale, 4)
            };

            filesGrid.Controls.Add(fileBtns, 0, 0);
            filesGrid.Controls.Add(_lstFiles, 0, 1);
            grpFiles.Controls.Add(filesGrid);

            // 2. Bố cục & Kích thước
            var grpLayout = new GroupBox
            {
                Text = "2. Bố cục cố định & Chú thích",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = new Padding(0, 0, 0, S(8))
            };

            var layoutGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2
            };
            layoutGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layoutGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _rbOneCol = new RadioButton
            {
                Text = "1 ảnh / hàng (căn giữa khổ lớn, giữ nguyên thứ tự)",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, S(2), 0, S(4))
            };
            layoutGrid.Controls.Add(_rbOneCol, 0, 0);
            layoutGrid.SetColumnSpan(_rbOneCol, 2);

            _rbTwoCol = new RadioButton
            {
                Text = "2 ảnh / hàng (lưới 2 cột cân đối, không bị xô lệch khi gõ thêm chữ)",
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(6))
            };
            layoutGrid.Controls.Add(_rbTwoCol, 0, 1);
            layoutGrid.SetColumnSpan(_rbTwoCol, 2);

            var lblWidth = new Label
            {
                Text = "Độ rộng ảnh:",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, S(4), S(8), S(6))
            };
            layoutGrid.Controls.Add(lblWidth, 0, 2);

            _cboWidth = new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, S(2), 0, S(6))
            };
            _cboWidth.Items.Add("60% chiều rộng vùng in");
            _cboWidth.Items.Add("75% chiều rộng vùng in");
            _cboWidth.Items.Add("85% chiều rộng vùng in (Khuyên dùng)");
            _cboWidth.Items.Add("100% vừa khít khổ in / ô bảng");
            _cboWidth.SelectedIndex = 2;
            layoutGrid.Controls.Add(_cboWidth, 1, 2);

            _chkCaption = new CheckBox
            {
                Text = "Thêm chú thích dưới ảnh (khóa dính cùng ảnh):",
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Checked = true,
                Margin = new Padding(0, S(4), S(8), S(2))
            };
            _chkCaption.CheckedChanged += (s, e) => _txtCaption.Enabled = _chkCaption.Checked;
            layoutGrid.Controls.Add(_chkCaption, 0, 3);

            _txtCaption = new TextBox
            {
                Dock = DockStyle.Fill,
                Text = "Ảnh minh họa",
                Margin = new Padding(0, S(2), 0, S(2))
            };
            layoutGrid.Controls.Add(_txtCaption, 1, 3);

            DpiUiHelper.BindWrappingWidth(_rbOneCol, grpLayout, S(34));
            DpiUiHelper.BindWrappingWidth(_rbTwoCol, grpLayout, S(34));
            grpLayout.Controls.Add(layoutGrid);

            // 3. Công cụ sửa nhanh ảnh cũ đang bị nhảy
            var grpFixExisting = new GroupBox
            {
                Text = "Hoặc xử lý nhanh ảnh đã chèn sẵn trong văn bản",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = Padding.Empty
            };

            var btnLockExisting = DpiUiHelper.StyleButton(new Button
            {
                Text = "Cố định toàn bộ ảnh đang có trong văn bản (hết nhảy chữ & hết bị cắt ảnh)",
                Dock = DockStyle.Top,
                BackColor = Color.FromArgb(240, 248, 240),
                ForeColor = Color.FromArgb(20, 95, 45),
                FlatStyle = FlatStyle.Flat
            }, scale, minWidth96: 220, minHeight96: 34);
            btnLockExisting.Click += OnLockExistingClick;
            grpFixExisting.Controls.Add(btnLockExisting);

            contentLayout.Controls.Add(grpFiles, 0, 0);
            contentLayout.Controls.Add(grpLayout, 0, 1);
            contentLayout.Controls.Add(grpFixExisting, 0, 2);
            contentScroll.Controls.Add(contentLayout);

            // Footer buttons cố định dưới đáy
            var footerPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = true,
                BackColor = Color.FromArgb(248, 249, 250),
                Padding = DpiUiHelper.ScalePadding(12, 8, 14, 8, scale)
            };

            var btnCancel = DpiUiHelper.StyleButton(new Button
            {
                Text = "Hủy",
                DialogResult = DialogResult.Cancel,
                Margin = new Padding(S(6), 0, 0, 0)
            }, scale, minWidth96: 88, minHeight96: 32);

            _btnInsert = DpiUiHelper.StyleButton(new Button
            {
                Text = "Chèn ảnh cố định",
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Enabled = false,
                Margin = new Padding(0, 0, S(6), 0)
            }, scale, minWidth96: 150, minHeight96: 32);
            _btnInsert.Click += OnInsertClick;

            footerPanel.Controls.Add(btnCancel);
            footerPanel.Controls.Add(_btnInsert);

            Controls.Add(contentScroll);
            Controls.Add(footerPanel);
            Controls.Add(bannerPanel);

            AcceptButton = _btnInsert;
            CancelButton = btnCancel;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 600, idealHeight96: 540, minWidth96: 460, minHeight96: 380, dpiScale: scale);
        }

        private void OnBrowseClick(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog())
            {
                ofd.Title = "Chọn hình ảnh cần chèn cố định vào văn bản";
                ofd.Filter = "Tệp hình ảnh (*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff)|*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff|Tất cả tệp (*.*)|*.*";
                ofd.Multiselect = true;

                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    foreach (string file in ofd.FileNames)
                    {
                        if (!_selectedPaths.Contains(file))
                        {
                            _selectedPaths.Add(file);
                        }
                    }

                    // Nếu người dùng chọn từ 2 ảnh trở lên, gợi ý sẵn bố cục 2 ảnh/hàng nếu chưa đổi
                    if (_selectedPaths.Count >= 2 && _selectedPaths.Count % 2 == 0)
                    {
                        _rbTwoCol.Checked = true;
                    }

                    RefreshFileList();
                }
            }
        }

        private void OnRemoveSelectedClick(object sender, EventArgs e)
        {
            int idx = _lstFiles.SelectedIndex;
            if (idx >= 0 && idx < _selectedPaths.Count)
            {
                _selectedPaths.RemoveAt(idx);
                RefreshFileList();
            }
        }

        private void RefreshFileList()
        {
            _lstFiles.BeginUpdate();
            _lstFiles.Items.Clear();
            for (int i = 0; i < _selectedPaths.Count; i++)
            {
                _lstFiles.Items.Add($"{i + 1}. {Path.GetFileName(_selectedPaths[i])}  ({_selectedPaths[i]})");
            }
            _lstFiles.EndUpdate();

            _btnInsert.Enabled = _selectedPaths.Count > 0;
            _btnInsert.Text = _selectedPaths.Count > 1
                ? $"Chèn {_selectedPaths.Count} ảnh cố định"
                : "Chèn ảnh cố định";
        }

        private void OnLockExistingClick(object sender, EventArgs e)
        {
            ResultOptions = new LockedImageOptions
            {
                LockAllExistingInstead = true
            };
            DialogResult = DialogResult.OK;
            Close();
        }

        private void OnInsertClick(object sender, EventArgs e)
        {
            if (_selectedPaths.Count == 0)
            {
                MessageBox.Show("Vui lòng chọn ít nhất 1 tệp hình ảnh.", "V-docx", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int widthPercent = 85;
            switch (_cboWidth.SelectedIndex)
            {
                case 0: widthPercent = 60; break;
                case 1: widthPercent = 75; break;
                case 2: widthPercent = 85; break;
                case 3: widthPercent = 100; break;
            }

            ResultOptions = new LockedImageOptions
            {
                ImagePaths = new List<string>(_selectedPaths),
                ColumnsPerRow = _rbTwoCol.Checked ? 2 : 1,
                WidthPercent = widthPercent,
                AddCaption = _chkCaption.Checked,
                CaptionText = _txtCaption.Text ?? string.Empty,
                LockAllExistingInstead = false
            };

            DialogResult = DialogResult.OK;
            Close();
        }
    }
}
