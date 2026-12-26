using System;
using System.Collections.Generic;

namespace VnDocAssist.Core.Models
{
    public enum IssueCategory
    {
        Spelling = 0,
        PunctuationAndSpacing = 1,
        FormattingAndLayout = 2,
        DocumentStandardRule = 3,
        Encoding = 4
    }

    public enum IssueSeverity
    {
        Info = 0,
        Warning = 1,
        Error = 2
    }

    /// <summary>
    /// Đại diện cho một lỗi chính tả, trình bày hoặc thể thức được phát hiện trong văn bản.
    /// </summary>
    public sealed class ProofingIssue
    {
        public string RuleId { get; set; }
        public IssueCategory Category { get; set; }
        public IssueSeverity Severity { get; set; }

        /// <summary>
        /// Chỉ số đoạn (1-based theo Word Paragraphs). Giá trị 0 biểu thị lỗi cấp toàn trang/PageSetup.
        /// </summary>
        public int ParagraphIndex { get; set; }

        /// <summary>
        /// Vị trí bắt đầu trong chuỗi nội dung của đoạn (0-based).
        /// </summary>
        public int StartOffset { get; set; }

        /// <summary>
        /// Độ dài đoạn văn bản bị lỗi.
        /// </summary>
        public int Length { get; set; }

        /// <summary>
        /// Chuỗi gốc bị phát hiện lỗi.
        /// </summary>
        public string OriginalText { get; set; }

        /// <summary>
        /// Đoạn ngữ cảnh ngắn xung quanh vị trí lỗi để người dùng xem nhanh và xác nhận sửa.
        /// </summary>
        public string ContextSnippet { get; set; }

        /// <summary>
        /// Gợi ý thay thế chính (nếu có thể sửa tự động).
        /// </summary>
        public string SuggestedReplacement { get; set; }

        /// <summary>
        /// Danh sách các gợi ý bổ sung cho người dùng lựa chọn.
        /// </summary>
        public List<string> Suggestions { get; set; } = new List<string>();

        /// <summary>
        /// Mô tả ngắn gọn lỗi bằng tiếng Việt.
        /// </summary>
        public string Message { get; set; }

        /// <summary>
        /// Trích dẫn căn cứ (NĐ 30/2020/NĐ-CP, HD 05-HD/VPTW hoặc quy tắc chính tả).
        /// </summary>
        public string StandardReference { get; set; }

        /// <summary>
        /// Có thể sửa tự động an toàn bằng nút "Sửa tất cả" hay không.
        /// </summary>
        public bool CanAutoFix { get; set; }

        public string CategoryDisplayName
        {
            get
            {
                switch (Category)
                {
                    case IssueCategory.Spelling: return "Chính tả";
                    case IssueCategory.PunctuationAndSpacing: return "Dấu câu & Khoảng trắng";
                    case IssueCategory.FormattingAndLayout: return "Trình bày";
                    case IssueCategory.DocumentStandardRule: return "Thể thức";
                    case IssueCategory.Encoding: return "Bảng mã";
                    default: return "Khác";
                }
            }
        }
    }

    /// <summary>
    /// Ảnh chụp thông số trang in đọc từ Word.PageSetup (đơn vị quy đổi sang mm và pt).
    /// </summary>
    public sealed class PageSetupSnapshot
    {
        public double PageWidthMm { get; set; } = 210.0;
        public double PageHeightMm { get; set; } = 297.0;
        public double TopMarginMm { get; set; } = 20.0;
        public double BottomMarginMm { get; set; } = 20.0;
        public double LeftMarginMm { get; set; } = 30.0;
        public double RightMarginMm { get; set; } = 15.0;
        public double HeaderDistanceMm { get; set; } = 10.0;
        public bool MirrorMargins { get; set; }
        public bool DifferentFirstPageHeaderFooter { get; set; }
        public bool IsLandscape { get; set; }
    }

    /// <summary>
    /// Ảnh chụp một đoạn văn bản đọc từ Word.Paragraph.
    /// </summary>
    public sealed class ParagraphSnapshot
    {
        /// <summary>
        /// Chỉ số 1-based tương ứng với doc.Paragraphs[index].
        /// </summary>
        public int Index { get; set; }

        /// <summary>
        /// Nội dung văn bản của đoạn (đã bỏ ký tự kết thúc đoạn \r / \a).
        /// </summary>
        public string Text { get; set; } = string.Empty;

        public string FontName { get; set; } = "Times New Roman";
        public double FontSizePt { get; set; } = 14.0;
        public bool IsBold { get; set; }
        public bool IsItalic { get; set; }
        public bool IsUnderline { get; set; }
        public bool IsInTable { get; set; }

        /// <summary>
        /// Thụt lề dòng đầu tiên tính bằng mm.
        /// </summary>
        public double FirstLineIndentMm { get; set; }

        public double SpaceBeforePt { get; set; }
        public double SpaceAfterPt { get; set; }

        /// <summary>
        /// Giá trị LineSpacing trong Word tính bằng pt (khi dùng Exactly/AtLeast) hoặc quy đổi pt.
        /// </summary>
        public double LineSpacingPt { get; set; }

        /// <summary>
        /// Hệ số giãn dòng (1.0 = Single, 1.15, 1.5, 2.0...) khi không dùng Exactly/AtLeast; bằng 0 nếu dùng Exactly/AtLeast.
        /// </summary>
        public double LineSpacingMultiple { get; set; }

        /// <summary>
        /// true nếu LineSpacingRule là wdLineSpaceExactly.
        /// </summary>
        public bool IsLineSpacingExactly { get; set; }

        /// <summary>
        /// 0=Left, 1=Center, 2=Right, 3=Justify.
        /// </summary>
        public int Alignment { get; set; }
    }

    /// <summary>
    /// Ảnh chụp toàn bộ tài liệu Word phục vụ kiểm tra offline hoàn toàn không phụ thuộc COM.
    /// </summary>
    public sealed class DocumentSnapshot
    {
        public string DocumentTitle { get; set; } = string.Empty;
        public PageSetupSnapshot PageSetup { get; set; } = new PageSetupSnapshot();
        public List<ParagraphSnapshot> Paragraphs { get; set; } = new List<ParagraphSnapshot>();
        public bool HasPageNumbersInHeader { get; set; }
        public bool IsPageNumberCentered { get; set; } = true;
        public int PageCount { get; set; } = 1;
    }
}
