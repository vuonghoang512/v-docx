using System;
using System.Drawing;
using System.Windows.Forms;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại giới thiệu sản phẩm và thông tin bản quyền của Add-in V-docx.
    /// </summary>
    public sealed class AboutForm : Form
    {
        public AboutForm(Action onCheckUpdate = null)
        {
            Text = $"Thông tin & Bản quyền - {AppMetadata.AppName}";
            ClientSize = new Size(540, 392);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Segoe UI", 9.5F);
            BackColor = Color.White;

            var headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 76,
                BackColor = Color.FromArgb(13, 71, 161),
                Padding = new Padding(16, 12, 16, 10)
            };

            var lblApp = new Label
            {
                Text = $"{AppMetadata.AppName}  (v{AppMetadata.AppVersion})",
                Font = new Font("Segoe UI", 16F, FontStyle.Bold),
                ForeColor = Color.White,
                AutoSize = true,
                Location = new Point(16, 10)
            };

            var lblSub = new Label
            {
                Text = "Trợ lý Soạn thảo Văn bản Hành chính & Đảng (100% Offline)",
                Font = new Font("Segoe UI", 9.5F),
                ForeColor = Color.FromArgb(220, 235, 255),
                AutoSize = true,
                Location = new Point(18, 44)
            };

            headerPanel.Controls.Add(lblApp);
            headerPanel.Controls.Add(lblSub);

            var bodyPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(18, 12, 18, 8)
            };

            var lblCopyright = new Label
            {
                Text = $"{AppMetadata.CopyrightNotice}\r\n{AppMetadata.AuthorUnitDisplay}",
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 40, 80),
                AutoSize = false,
                Size = new Size(504, 48),
                Location = new Point(18, 12)
            };

            var lblUsage = new Label
            {
                Text = AppMetadata.UsageNote,
                Font = new Font("Segoe UI", 8.8F, FontStyle.Italic),
                ForeColor = Color.FromArgb(75, 85, 99),
                AutoSize = false,
                Size = new Size(504, 38),
                Location = new Point(18, 62)
            };

            var lblDesc = new Label
            {
                Text =
                    "Tính năng nổi bật (v1.6.0):\r\n" +
                    "• Kiểm tra & Cập nhật phiên bản mới (trực tuyến, thư mục nội bộ LAN/USB hoặc tệp Setup.exe).\r\n" +
                    "• Tự nhận diện văn bản đã đánh sẵn (NĐ 30 hoặc 05-HD/VPTW) và tự định dạng chuẩn từng thành phần.\r\n" +
                    "• Soát lỗi đơn giản: gom nhóm lỗi giống nhau, đề xuất theo ngữ cảnh, luôn hỏi trước khi sửa, sửa lỗi quét số trang & từ 'loại'.\r\n" +
                    "• Dán sạch 1 bấm (tách chữ dính PDF), Kho 34 mẫu xã Hàm Thạnh (Shape gạch chân, Nơi nhận dấu ;).\r\n" +
                    "• Canh giãn dòng mặc định 18pt (Before/After 6pt), Chèn hình cố định, Chuẩn hóa bảng, Chống rớt chữ ký, Mục lục.",
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.FromArgb(45, 55, 72),
                AutoSize = false,
                Size = new Size(504, 155),
                Location = new Point(18, 106)
            };

            bodyPanel.Controls.Add(lblCopyright);
            bodyPanel.Controls.Add(lblUsage);
            bodyPanel.Controls.Add(lblDesc);

            var footerPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 48,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(12, 6, 16, 8)
            };

            var btnClose = new Button
            {
                Text = "Đóng",
                Width = 90,
                Height = 32,
                DialogResult = DialogResult.OK,
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            footerPanel.Controls.Add(btnClose);

            if (onCheckUpdate != null)
            {
                var btnUpdate = new Button
                {
                    Text = "Kiểm tra cập nhật...",
                    Width = 148,
                    Height = 32,
                    Margin = new Padding(0, 0, 8, 0)
                };
                btnUpdate.Click += (s, e) =>
                {
                    Close();
                    onCheckUpdate();
                };
                footerPanel.Controls.Add(btnUpdate);
            }

            Controls.Add(bodyPanel);
            Controls.Add(footerPanel);
            Controls.Add(headerPanel);
            AcceptButton = btnClose;
            CancelButton = btnClose;
        }
    }
}
