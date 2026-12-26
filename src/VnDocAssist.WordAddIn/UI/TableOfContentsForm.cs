using System;
using System.Drawing;
using System.Windows.Forms;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại tạo và cập nhật Mục lục tự động (Table of Contents) chuẩn văn bản hành chính & Đảng.
    /// </summary>
    public sealed class TableOfContentsForm : Form
    {
        private TextBox _txtTitle;
        private ComboBox _cboLevels;
        private CheckBox _chkAutoDetect;
        private CheckBox _chkDotLeader;
        private RadioButton _radInsertAtCursor;
        private RadioButton _radInsertAtStart;

        public TableOfContentsOptions ResultOptions { get; private set; }

        public TableOfContentsForm(bool hasExistingToc)
        {
            InitializeUi(hasExistingToc);
        }

        private void InitializeUi(bool hasExistingToc)
        {
            Text = "V-docx - Tạo & Cập nhật Mục lục";
            ClientSize = new Size(490, 355);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.White;

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(14)
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 96F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 80F));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 50F));

            // 1. Tiêu đề và số cấp hiển thị
            var grpGeneral = new GroupBox
            {
                Text = "1. Cấu hình Mục lục",
                Dock = DockStyle.Fill,
                Padding = new Padding(10, 6, 10, 6),
                Margin = new Padding(0, 0, 0, 6)
            };

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 2
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 145F));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            grid.Controls.Add(new Label { Text = "Tiêu đề Mục lục:", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0);
            _txtTitle = new TextBox { Dock = DockStyle.Fill, Text = "MỤC LỤC" };
            grid.Controls.Add(_txtTitle, 1, 0);

            grid.Controls.Add(new Label { Text = "Số cấp đề mục hiển thị:", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 1);
            _cboLevels = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
            _cboLevels.Items.Add("1 cấp (Phần, Chương, I., II., Điều...)");
            _cboLevels.Items.Add("2 cấp (thêm mục 1., 2., 3....)");
            _cboLevels.Items.Add("3 cấp (thêm tiểu mục 1.1., 1.2., a)...)");
            _cboLevels.SelectedIndex = 2;
            grid.Controls.Add(_cboLevels, 1, 1);

            grpGeneral.Controls.Add(grid);

            // 2. Tùy chọn thông minh
            var grpSmart = new GroupBox
            {
                Text = "2. Nhận diện đề mục & kiểu hiển thị",
                Dock = DockStyle.Fill,
                Padding = new Padding(10, 6, 10, 6),
                Margin = new Padding(0, 0, 0, 6)
            };

            _chkAutoDetect = new CheckBox
            {
                Text = "Tự động nhận diện đề mục tiếng Việt (Phần, Chương, I., 1., 1.1., Điều...)\r\n(Giữ nguyên 100% phông chữ và định dạng gốc của văn bản)",
                AutoSize = true,
                Location = new Point(12, 22),
                Checked = true
            };

            _chkDotLeader = new CheckBox
            {
                Text = "Hiển thị đường chấm nối số trang (........) và căn phải số trang",
                AutoSize = true,
                Location = new Point(12, 64),
                Checked = true
            };

            grpSmart.Controls.Add(_chkAutoDetect);
            grpSmart.Controls.Add(_chkDotLeader);

            // 3. Vị trí chèn
            var grpPosition = new GroupBox
            {
                Text = "3. Vị trí chèn Mục lục",
                Dock = DockStyle.Fill,
                Padding = new Padding(10, 6, 10, 6),
                Margin = new Padding(0, 0, 0, 6)
            };

            _radInsertAtCursor = new RadioButton
            {
                Text = "Chèn tại vị trí con trỏ hiện tại",
                AutoSize = true,
                Location = new Point(12, 24),
                Checked = true
            };

            _radInsertAtStart = new RadioButton
            {
                Text = "Chèn đầu văn bản (tạo trang Mục lục riêng ở đầu)",
                AutoSize = true,
                Location = new Point(12, 48)
            };

            grpPosition.Controls.Add(_radInsertAtCursor);
            grpPosition.Controls.Add(_radInsertAtStart);

            // 4. Thanh nút thao tác
            var footer = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(0, 8, 0, 0)
            };

            var btnCancel = new Button
            {
                Text = "Hủy",
                Width = 80,
                Height = 32,
                DialogResult = DialogResult.Cancel
            };

            var btnCreate = new Button
            {
                Text = "Tạo Mục lục",
                Width = 120,
                Height = 32,
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnCreate.Click += (s, e) =>
            {
                ResultOptions = BuildOptions(updateExistingOnly: false);
                DialogResult = DialogResult.OK;
                Close();
            };

            var btnUpdateExisting = new Button
            {
                Text = "Cập nhật Mục lục có sẵn",
                Width = 175,
                Height = 32,
                Enabled = hasExistingToc
            };
            btnUpdateExisting.Click += (s, e) =>
            {
                ResultOptions = BuildOptions(updateExistingOnly: true);
                DialogResult = DialogResult.OK;
                Close();
            };

            footer.Controls.Add(btnCancel);
            footer.Controls.Add(btnCreate);
            footer.Controls.Add(btnUpdateExisting);

            layout.Controls.Add(grpGeneral, 0, 0);
            layout.Controls.Add(grpSmart, 0, 1);
            layout.Controls.Add(grpPosition, 0, 2);
            layout.Controls.Add(footer, 0, 3);

            Controls.Add(layout);
            AcceptButton = btnCreate;
            CancelButton = btnCancel;
        }

        private TableOfContentsOptions BuildOptions(bool updateExistingOnly)
        {
            return new TableOfContentsOptions
            {
                Title = _txtTitle.Text,
                MaxLevel = _cboLevels.SelectedIndex + 1,
                AutoDetectVietnameseHeadings = _chkAutoDetect.Checked,
                UseDotLeader = _chkDotLeader.Checked,
                InsertAtDocumentStart = _radInsertAtStart.Checked,
                UpdateExistingOnly = updateExistingOnly
            };
        }
    }
}
