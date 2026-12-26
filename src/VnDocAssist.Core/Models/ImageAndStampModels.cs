using System.Collections.Generic;

namespace VnDocAssist.Core.Models
{
    /// <summary>
    /// Tùy chọn chèn hình ảnh cố định (Inline / Bảng khóa không viền) để hình ảnh và văn bản không bị nhảy lung tung.
    /// </summary>
    public sealed class LockedImageOptions
    {
        public List<string> ImagePaths { get; set; } = new List<string>();

        /// <summary>
        /// Số ảnh trên mỗi hàng: 1 (ảnh lớn căn giữa) hoặc 2 (lưới 2 cột cân đối).
        /// </summary>
        public int ColumnsPerRow { get; set; } = 1;

        /// <summary>
        /// Tỷ lệ chiều rộng ảnh so với chiều rộng vùng in (hoặc chiều rộng ô khi xếp 2 cột), từ 30% đến 100%.
        /// </summary>
        public int WidthPercent { get; set; } = 85;

        /// <summary>
        /// Thêm chú thích (Caption) ngay dưới mỗi ảnh và khóa dính (KeepWithNext) với ảnh.
        /// </summary>
        public bool AddCaption { get; set; } = true;

        /// <summary>
        /// Nội dung chú thích mặc định (nếu có nhiều ảnh sẽ tự đánh số: Hình 1:, Hình 2:...).
        /// </summary>
        public string CaptionText { get; set; } = "Hình minh họa";

        /// <summary>
        /// Nếu true: bỏ qua chèn mới mà chạy quét cố định toàn bộ ảnh đang có trong văn bản.
        /// </summary>
        public bool LockAllExistingInstead { get; set; }
    }

    /// <summary>
    /// Các loại dấu Độ khẩn, Độ mật và khung Phụ lục chuẩn văn bản hành chính & Đảng.
    /// </summary>
    public enum DocumentStampType
    {
        Khan = 0,
        ThuongKhan = 1,
        HoaToc = 2,
        Mat = 3,
        ToiMat = 4,
        TuyetMat = 5,
        PhuLuc = 6
    }
}
