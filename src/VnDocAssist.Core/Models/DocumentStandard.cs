using System;

namespace VnDocAssist.Core.Models
{
    /// <summary>
    /// Chuẩn thể thức và kỹ thuật trình bày văn bản được áp dụng.
    /// </summary>
    public enum DocumentStandard
    {
        /// <summary>
        /// Nghị định số 30/2020/NĐ-CP ngày 05/3/2020 của Chính phủ về công tác văn thư.
        /// </summary>
        NghiDinh30 = 0,

        /// <summary>
        /// Hướng dẫn số 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng
        /// về thể thức và kỹ thuật trình bày văn bản của Đảng (thực hiện Quy định 399-QĐ/TW).
        /// </summary>
        HuongDan05Vptw = 1
    }

    /// <summary>
    /// Chế độ in ảnh hưởng đến quy định căn lề đối xứng (đặc biệt trong Hướng dẫn 05-HD/VPTW).
    /// </summary>
    public enum PrintDuplexMode
    {
        /// <summary>
        /// In một mặt: Lề trái 30mm, lề phải 15mm (hoặc 15-20mm theo NĐ 30).
        /// </summary>
        SingleSided = 0,

        /// <summary>
        /// In hai mặt (Mirror Margins): Mặt trước lề trái 30mm, lề phải 15mm;
        /// mặt sau đảo ngược lề trái 15mm, lề phải 30mm.
        /// </summary>
        DoubleSidedMirror = 1
    }

    /// <summary>
    /// Quy tắc đặt dấu thanh tiếng Việt cho các vần oa, oe, uy.
    /// </summary>
    public enum TonePlacementStyle
    {
        /// <summary>
        /// Chấp nhận cả kiểu cũ (hòa, úy) và kiểu mới (hoà, uý), chỉ cảnh báo nếu trộn lẫn trong cùng văn bản.
        /// </summary>
        ConsistentOnly = 0,

        /// <summary>
        /// Kiểu mới (hoà, toà, khoẻ, uỷ, thuỷ) - phổ biến trong văn bản Đảng và giáo dục.
        /// </summary>
        NewStyle = 1,

        /// <summary>
        /// Kiểu cũ (hòa, tòa, khỏe, ủy, thủy).
        /// </summary>
        OldStyle = 2
    }

    /// <summary>
    /// Chế độ soát lỗi: tách riêng soát lỗi chính tả, soát lỗi trình bày/thể thức hoặc cả hai.
    /// </summary>
    public enum ProofingMode
    {
        /// <summary>
        /// Soát toàn diện cả chính tả tiếng Việt và lỗi trình bày/thể thức.
        /// </summary>
        All = 0,

        /// <summary>
        /// Chỉ soát lỗi chính tả tiếng Việt (âm tiết, cụm từ sai phổ biến, thống nhất dấu thanh).
        /// </summary>
        SpellingOnly = 1,

        /// <summary>
        /// Chỉ soát lỗi trình bày & thể thức (dấu câu, khoảng trắng, ngày tháng, số ký hiệu, lề, font, giãn dòng, số trang, bảng mã).
        /// </summary>
        PresentationAndFormatOnly = 2
    }

    /// <summary>
    /// Kiểu giãn dòng trong Microsoft Word.
    /// </summary>
    public enum LineSpacingMode
    {
        /// <summary>
        /// Bội số dòng (Single=1.0, 1.15, 1.2, 1.5...) - áp dụng cho Nghị định 30/2020/NĐ-CP.
        /// </summary>
        Multiple = 0,

        /// <summary>
        /// Cố định chính xác theo điểm pt (18pt - 22pt) - áp dụng cho Hướng dẫn 05-HD/VPTW.
        /// </summary>
        Exactly = 1,

        /// <summary>
        /// Tối thiểu theo điểm pt (At least).
        /// </summary>
        AtLeast = 2
    }

    /// <summary>
    /// Tùy chọn canh khoảng cách giữa các dòng và giữa các đoạn văn bản.
    /// </summary>
    public sealed class LineSpacingOptions
    {
        public LineSpacingMode Mode { get; set; } = LineSpacingMode.Multiple;

        /// <summary>
        /// Hệ số dòng (khi Mode = Multiple, ví dụ 1.15) hoặc giá trị pt (khi Mode = Exactly/AtLeast, ví dụ 19).
        /// </summary>
        public double LineSpacingValue { get; set; } = 1.15;

        /// <summary>
        /// Khoảng cách trước đoạn (Space Before) tính bằng pt.
        /// </summary>
        public double SpaceBeforePt { get; set; } = 0.0;

        /// <summary>
        /// Khoảng cách sau đoạn (Space After) tính bằng pt (tối thiểu 6pt theo NĐ 30 & HD 05).
        /// </summary>
        public double SpaceAfterPt { get; set; } = 6.0;

        /// <summary>
        /// true: chỉ áp dụng cho các đoạn đang bôi đen; false: áp dụng cho toàn bộ nội dung văn bản.
        /// </summary>
        public bool ApplyToSelectionOnly { get; set; } = false;

        /// <summary>
        /// Bỏ qua các đoạn nằm trong bảng (như bảng Quốc hiệu/Tiêu đề, Nơi nhận/Chữ ký).
        /// </summary>
        public bool SkipTables { get; set; } = true;
    }
}
