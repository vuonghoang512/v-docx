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
            Text = "V-docx - Chèn hình ảnh cố định (không nhảy văn bản)";
            ClientSize = new Size(560, 495);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Segoe UI", 9.5F);
            BackColor = Color.White;

            var lblBanner = new Label
            {
                Dock = DockStyle.Top,
                Height = 56,
                BackColor = Color.FromArgb(236, 244, 255),
                ForeColor = Color.FromArgb(16, 56, 120),
                Padding = new Padding(14, 8, 14, 8),
                Text = "Hình ảnh được nhúng trực tiếp vào file Word, khóa cố định trong khung không viền, tự đặt giãn dòng Single (không bị cắt đầu ảnh ở chuẩn 05-HD/VPTW) và không làm chữ nhảy lung tung."
            };

            var contentPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(14, 10, 14, 6)
            };

            // 1. Chọn tệp ảnh
            var grpFiles = new GroupBox
            {
                Text = "1. Chọn hình ảnh cần chèn (có thể chọn nhiều ảnh cùng lúc)",
                Location = new Point(14, 8),
                Size = new Size(532, 150)
            };

            var btnBrowse = new Button
            {
                Text = "+ Chọn ảnh từ máy tính...",
                Location = new Point(12, 24),
                Size = new Size(195, 30),
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnBrowse.Click += OnBrowseClick;

            var btnRemove = new Button
            {
                Text = "Xóa ảnh chọn",
                Location = new Point(216, 24),
                Size = new Size(105, 30)
            };
            btnRemove.Click += OnRemoveSelectedClick;

            var btnClear = new Button
            {
                Text = "Xóa tất cả",
                Location = new Point(328, 24),
                Size = new Size(90, 30)
            };
            btnClear.Click += (s, e) =>
            {
                _selectedPaths.Clear();
                RefreshFileList();
            };

            _lstFiles = new ListBox
            {
                Location = new Point(12, 62),
                Size = new Size(508, 76),
                HorizontalScrollbar = true
            };

            grpFiles.Controls.Add(btnBrowse);
            grpFiles.Controls.Add(btnRemove);
            grpFiles.Controls.Add(btnClear);
            grpFiles.Controls.Add(_lstFiles);

            // 2. Bố cục & Kích thước
            var grpLayout = new GroupBox
            {
                Text = "2. Bố cục cố định & Chú thích",
                Location = new Point(14, 166),
                Size = new Size(532, 148)
            };

            _rbOneCol = new RadioButton
            {
                Text = "1 ảnh / hàng (căn giữa khổ lớn, giữ nguyên thứ tự)",
                Location = new Point(14, 24),
                AutoSize = true,
                Checked = true
            };

            _rbTwoCol = new RadioButton
            {
                Text = "2 ảnh / hàng (lưới 2 cột cân đối, không bị xô lệch khi gõ thêm chữ)",
                Location = new Point(14, 48),
                AutoSize = true
            };

            var lblWidth = new Label
            {
                Text = "Độ rộng ảnh:",
                Location = new Point(14, 80),
                AutoSize = true
            };

            _cboWidth = new ComboBox
            {
                Location = new Point(108, 76),
                Width = 220,
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            _cboWidth.Items.Add("60% chiều rộng vùng in");
            _cboWidth.Items.Add("75% chiều rộng vùng in");
            _cboWidth.Items.Add("85% chiều rộng vùng in (Khuyên dùng)");
            _cboWidth.Items.Add("100% vừa khít khổ in / ô bảng");
            _cboWidth.SelectedIndex = 2;

            _chkCaption = new CheckBox
            {
                Text = "Thêm chú thích dưới ảnh (khóa dính cùng ảnh):",
                Location = new Point(14, 112),
                AutoSize = true,
                Checked = true
            };
            _chkCaption.CheckedChanged += (s, e) => _txtCaption.Enabled = _chkCaption.Checked;

            _txtCaption = new TextBox
            {
                Location = new Point(316, 110),
                Width = 202,
                Text = "Ảnh minh họa"
            };

            grpLayout.Controls.Add(_rbOneCol);
            grpLayout.Controls.Add(_rbTwoCol);
            grpLayout.Controls.Add(lblWidth);
            grpLayout.Controls.Add(_cboWidth);
            grpLayout.Controls.Add(_chkCaption);
            grpLayout.Controls.Add(_txtCaption);

            // 3. Công cụ sửa nhanh ảnh cũ đang bị nhảy
            var grpFixExisting = new GroupBox
            {
                Text = "Hoặc xử lý nhanh ảnh đã chèn sẵn trong văn bản",
                Location = new Point(14, 322),
                Size = new Size(532, 66)
            };

            var btnLockExisting = new Button
            {
                Text = "Cố định toàn bộ ảnh đang có trong văn bản (hết nhảy chữ & hết bị cắt ảnh)",
                Location = new Point(12, 24),
                Size = new Size(508, 32),
                BackColor = Color.FromArgb(240, 248, 240),
                ForeColor = Color.FromArgb(20, 95, 45),
                FlatStyle = FlatStyle.Flat
            };
            btnLockExisting.Click += OnLockExistingClick;
            grpFixExisting.Controls.Add(btnLockExisting);

            contentPanel.Controls.Add(grpFiles);
            contentPanel.Controls.Add(grpLayout);
            contentPanel.Controls.Add(grpFixExisting);

            // Footer buttons
            var footerPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 46,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(12, 6, 14, 8)
            };

            var btnCancel = new Button
            {
                Text = "Hủy",
                Width = 90,
                Height = 32,
                DialogResult = DialogResult.Cancel
            };

            _btnInsert = new Button
            {
                Text = "Chèn ảnh cố định",
                Width = 150,
                Height = 32,
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Enabled = false
            };
            _btnInsert.Click += OnInsertClick;

            footerPanel.Controls.Add(btnCancel);
            footerPanel.Controls.Add(_btnInsert);

            Controls.Add(contentPanel);
            Controls.Add(footerPanel);
            Controls.Add(lblBanner);

            AcceptButton = _btnInsert;
            CancelButton = btnCancel;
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
