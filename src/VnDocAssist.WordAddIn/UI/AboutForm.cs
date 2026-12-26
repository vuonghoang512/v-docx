using System;
using System.Drawing;
using System.Windows.Forms;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.WordAddIn.UI
{
    /// <summary>
    /// Hộp thoại giới thiệu sản phẩm và thông tin bản quyền của Add-in V-docx.
    /// Tự động thích ứng độ phân giải cao (High-DPI 125%–250%) và màn hình nhỏ.
    /// </summary>
    public sealed class AboutForm : Form
    {
        public AboutForm(Action onCheckUpdate = null)
        {
            float scale = DpiUiHelper.GetEffectiveDpiScale(this);
            int S(int px) => DpiUiHelper.S(px, scale);

            Text = $"Thông tin & Bản quyền - {AppMetadata.AppName}";
            Font = new Font("Segoe UI", 9.5F);
            BackColor = Color.White;

            // Header (AutoSize để chữ lớn ở DPI 150%-200% không bao giờ bị cắt)
            var headerPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = Color.FromArgb(13, 71, 161),
                Padding = DpiUiHelper.ScalePadding(16, 12, 16, 12, scale)
            };
            headerPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var lblApp = new Label
            {
                Text = $"{AppMetadata.AppName}  (v{AppMetadata.AppVersion})",
                Font = new Font("Segoe UI", 15.5F, FontStyle.Bold),
                ForeColor = Color.White,
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(3))
            };

            var lblSub = new Label
            {
                Text = "Trợ lý Soạn thảo Văn bản Hành chính & Đảng (100% Offline)",
                Font = new Font("Segoe UI", 9.5F),
                ForeColor = Color.FromArgb(220, 235, 255),
                AutoSize = true,
                Margin = Padding.Empty
            };

            headerPanel.Controls.Add(lblApp, 0, 0);
            headerPanel.Controls.Add(lblSub, 0, 1);

            // Body cuộn dọc an toàn khi màn hình nhỏ
            var bodyScroll = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.White,
                Padding = DpiUiHelper.ScalePadding(16, 12, 16, 10, scale)
            };

            var bodyTable = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1
            };
            bodyTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            var lblCopyright = new Label
            {
                Text = $"{AppMetadata.CopyrightNotice}\r\n{AppMetadata.AuthorUnitDisplay}",
                Font = new Font("Segoe UI", 10F, FontStyle.Bold),
                ForeColor = Color.FromArgb(20, 40, 80),
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(8))
            };

            var lblUsage = new Label
            {
                Text = AppMetadata.UsageNote,
                Font = new Font("Segoe UI", 8.8F, FontStyle.Italic),
                ForeColor = Color.FromArgb(75, 85, 99),
                AutoSize = true,
                Margin = new Padding(0, 0, 0, S(10))
            };

            var lblDesc = new Label
            {
                Text =
                    $"Tính năng nổi bật (v{AppMetadata.AppVersion}):\r\n" +
                    "• Tối ưu hiển thị thích ứng hoàn toàn cho màn hình độ phân giải cao (High-DPI 125%–250%) và laptop màn hình nhỏ (không cắt nút, không chồng chữ).\r\n" +
                    "• Kiểm tra & Cập nhật phiên bản mới (trực tuyến GitHub, thư mục nội bộ LAN/USB hoặc tệp Setup.exe).\r\n" +
                    "• Tự nhận diện văn bản đã đánh sẵn (NĐ 30 hoặc 05-HD/VPTW) và tự định dạng chuẩn từng thành phần.\r\n" +
                    "• Soát lỗi đơn giản: gom nhóm lỗi giống nhau, đề xuất theo ngữ cảnh, luôn hỏi trước khi sửa.\r\n" +
                    "• Dán sạch 1 bấm (tách chữ dính PDF), Kho 34 mẫu xã Hàm Thạnh (Shape gạch chân, Nơi nhận dấu ;), Canh giãn dòng 18pt, Chèn hình cố định, Chuẩn hóa bảng, Chống rớt chữ ký, Mục lục.",
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.FromArgb(45, 55, 72),
                AutoSize = true,
                Margin = Padding.Empty
            };

            bodyTable.Controls.Add(lblCopyright, 0, 0);
            bodyTable.Controls.Add(lblUsage, 0, 1);
            bodyTable.Controls.Add(lblDesc, 0, 2);
            bodyScroll.Controls.Add(bodyTable);

            int wrapReserve = S(48);
            DpiUiHelper.BindWrappingWidth(lblSub, headerPanel, S(36));
            DpiUiHelper.BindWrappingWidth(lblCopyright, bodyScroll, wrapReserve);
            DpiUiHelper.BindWrappingWidth(lblUsage, bodyScroll, wrapReserve);
            DpiUiHelper.BindWrappingWidth(lblDesc, bodyScroll, wrapReserve);

            // Footer luôn cố định ở đáy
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

            var btnClose = DpiUiHelper.StyleButton(new Button
            {
                Text = "Đóng",
                DialogResult = DialogResult.OK,
                BackColor = Color.FromArgb(13, 110, 253),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(S(6), 0, 0, 0)
            }, scale, minWidth96: 90, minHeight96: 32);

            footerPanel.Controls.Add(btnClose);

            if (onCheckUpdate != null)
            {
                var btnUpdate = DpiUiHelper.StyleButton(new Button
                {
                    Text = "Kiểm tra cập nhật...",
                    Margin = new Padding(0, 0, S(6), 0)
                }, scale, minWidth96: 145, minHeight96: 32);

                btnUpdate.Click += (s, e) =>
                {
                    Close();
                    onCheckUpdate();
                };
                footerPanel.Controls.Add(btnUpdate);
            }

            Controls.Add(bodyScroll);
            Controls.Add(footerPanel);
            Controls.Add(headerPanel);
            AcceptButton = btnClose;
            CancelButton = btnClose;

            DpiUiHelper.ApplyResponsiveDialog(this, idealWidth96: 560, idealHeight96: 440, minWidth96: 420, minHeight96: 320, dpiScale: scale);
        }
    }
}
