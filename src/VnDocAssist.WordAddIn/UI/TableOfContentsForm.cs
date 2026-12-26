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
            float scale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, scale);

            Text = "V-docx - Tạo & Cập nhật Mục lục";
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.White;

            var scrollBody = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Padding = DpiUiHelper.ScalePadding(14, 10, 14, 8, scale)
            };

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            // 1. Tiêu đề và số cấp hiển thị
            var grpGeneral = new GroupBox
            {
                Text = "1. Cấu hình Mục lục",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = new Padding(0, 0, 0, S(8))
            };

            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            grid.Controls.Add(new Label { Text = "Tiêu đề Mục lục:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(10), S(6)) }, 0, 0);
            _txtTitle = new TextBox { Dock = DockStyle.Fill, Text = "MỤC LỤC", Margin = new Padding(0, S(2), 0, S(6)) };
            grid.Controls.Add(_txtTitle, 1, 0);

            grid.Controls.Add(new Label { Text = "Số cấp đề mục hiển thị:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, S(4), S(10), S(2)) }, 0, 1);
            _cboLevels = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, S(2), 0, S(2)) };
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
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = new Padding(0, 0, 0, S(8))
            };

            var smartStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            smartStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _chkAutoDetect = new CheckBox
            {
                Text = "Tự động nhận diện đề mục tiếng Việt (Phần, Chương, I., 1., 1.1., Điều...) — giữ nguyên 100% phông chữ và định dạng gốc của văn bản",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, S(2), 0, S(6))
            };

            _chkDotLeader = new CheckBox
            {
                Text = "Hiển thị đường chấm nối số trang (........) và căn phải số trang",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, 0, 0, S(2))
            };

            smartStack.Controls.Add(_chkAutoDetect, 0, 0);
            smartStack.Controls.Add(_chkDotLeader, 0, 1);
            DpiUiHelper.BindWrappingWidth(_chkAutoDetect, grpSmart, S(34));
            DpiUiHelper.BindWrappingWidth(_chkDotLeader, grpSmart, S(34));
            grpSmart.Controls.Add(smartStack);

            // 3. Vị trí chèn
            var grpPosition = new GroupBox
            {
                Text = "3. Vị trí chèn Mục lục",
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = DpiUiHelper.ScalePadding(10, 6, 10, 8, scale),
                Margin = Padding.Empty
            };

            var posStack = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            posStack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            _radInsertAtCursor = new RadioButton
            {
                Text = "Chèn tại vị trí con trỏ hiện tại",
                AutoSize = true,
                Checked = true,
                Margin = new Padding(0, S(2), 0, S(4))
            };

            _radInsertAtStart = new RadioButton
            {
                Text = "Chèn đầu văn bản (tạo trang Mục lục riêng ở đầu)",
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(2))
            };

            posStack.Controls.Add(_radInsertAtCursor, 0, 0);
            posStack.Controls.Add(_radInsertAtStart, 0, 1);
            DpiUiHelper.BindWrappingWidth(_radInsertAtCursor, grpPosition, S(34));
            DpiUiHelper.BindWrappingWidth(_radInsertAtStart, grpPosition, S(34));
            grpPosition.Controls.Add(posStack);

            layout.Controls.Add(grpGeneral, 0, 0);
            layout.Controls.Add(grpSmart, 0, 1);
            layout.Controls.Add(grpPosition, 0, 2);
            scrollBody.Controls.Add(layout);

            // 4. Thanh nút thao tác cố định dưới đáy
            var footer = new FlowLayoutPanel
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
            }, scale, minWidth96: 80, minHeight96: 32);

            var btnCreate = DpiUiHelper.StyleButton(new Button
            {
                Text = "Tạo Mục lục",
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(S(6), 0, 0, 0)
            }, scale, minWidth96: 120, minHeight96: 32);
            btnCreate.Click += (s, e) =>
            {
                ResultOptions = BuildOptions(updateExistingOnly: false);
                DialogResult = DialogResult.OK;
                Close();
            };

            var btnUpdateExisting = DpiUiHelper.StyleButton(new Button
            {
                Text = "Cập nhật Mục lục có sẵn",
                Enabled = hasExistingToc,
                Margin = new Padding(0, 0, S(6), 0)
            }, scale, minWidth96: 170, minHeight96: 32);
            btnUpdateExisting.Click += (s, e) =>
            {
                ResultOptions = BuildOptions(updateExistingOnly: true);
                DialogResult = DialogResult.OK;
                Close();
            };

            footer.Controls.Add(btnCancel);
            footer.Controls.Add(btnCreate);
            footer.Controls.Add(btnUpdateExisting);

            Controls.Add(scrollBody);
            Controls.Add(footer);
            AcceptButton = btnCreate;
            CancelButton = btnCancel;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 540, idealHeight96: 410, minWidth96: 430, minHeight96: 320, dpiScale: scale);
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
