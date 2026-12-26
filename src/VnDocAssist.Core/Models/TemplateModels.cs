using System;
using System.Collections.Generic;

namespace VnDocAssist.Core.Models
{
    public enum DocumentTemplateType
    {
        CongVan = 0,
        QuyetDinh = 1,
        ToTrinh = 2,
        BaoCao = 3,
        ThongBao = 4,
        KeHoach = 5,
        BienBan = 6,
        NghiQuyet = 7
    }

    public sealed class TemplateMetadata
    {
        public string Id { get; set; }
        public DocumentStandard Standard { get; set; }
        public DocumentTemplateType TemplateType { get; set; }
        public string TypeCode { get; set; }
        public string DisplayName { get; set; }
        public string Description { get; set; }
        public string DefaultTitle { get; set; }
        public string DefaultSummary { get; set; }
    }

    public sealed class TemplateGenerationRequest
    {
        public string TemplateId { get; set; }
        public DocumentStandard Standard { get; set; }
        public DocumentTemplateType TemplateType { get; set; }

        public string ParentAgency { get; set; } = string.Empty;
        public string IssuingAgency { get; set; } = string.Empty;
        public string AgencyCode { get; set; } = string.Empty;
        public string DocumentNumber { get; set; } = "...";
        public string Location { get; set; } = "Hàm Thạnh";
        public DateTime IssueDate { get; set; } = DateTime.Today;

        public string Summary { get; set; } = string.Empty;
        public string RecipientsHeader { get; set; } = string.Empty;
        public List<string> DistributionList { get; set; } = new List<string>();

        public string SignerAuthority { get; set; } = string.Empty;
        public string SignerTitle { get; set; } = string.Empty;
        public string SignerName { get; set; } = string.Empty;
        public PrintDuplexMode DuplexMode { get; set; } = PrintDuplexMode.SingleSided;
    }

    public enum BlockRole
    {
        NormalBody = 0,
        HeadingBold = 1,
        DocumentTypeTitle = 2,
        DocumentSummary = 3,
        SeparatorRule = 4,
        Salutation = 5,
        LegalBasis = 6,
        ArticleHeading = 7,
        CenteredBold = 8,
        ItalicNote = 9
    }

    public sealed class DocumentTextBlock
    {
        public BlockRole Role { get; set; }
        public string Text { get; set; }
        public double? OverrideFontSizePt { get; set; }
        public bool? OverrideBold { get; set; }
        public bool? OverrideItalic { get; set; }
        public bool? OverrideUnderline { get; set; }
        public int? OverrideAlignment { get; set; } // 0=Left, 1=Center, 2=Right, 3=Justify
        public double? OverrideFirstLineIndentMm { get; set; }
        public double? OverrideSpaceBeforePt { get; set; }
        public double? OverrideSpaceAfterPt { get; set; }
    }

    /// <summary>
    /// Mô hình tài liệu hoàn chỉnh do TemplateRepository sinh ra, sẵn sàng để WordTemplateBuilder dựng lên Word.
    /// </summary>
    public sealed class BuiltDocumentModel
    {
        public DocumentStandard Standard { get; set; }
        public DocumentTemplateType TemplateType { get; set; }
        public PrintDuplexMode DuplexMode { get; set; }

        // Phần đầu trang (bảng 2 cột không viền)
        public string LeftHeaderParentAgency { get; set; }
        public string LeftHeaderIssuingAgency { get; set; }
        public bool LeftHeaderHasStar { get; set; }          // true với văn bản Đảng 05-HD/VPTW
        public bool LeftHeaderHasUnderline { get; set; }     // true với văn bản Hành chính NĐ 30
        public string DocumentNumberLine { get; set; }       // "Số: .../QĐ-..." hoặc "Số ...-CV/..."
        public string LeftHeaderCongVanSummary { get; set; } // Trích yếu công văn (ô 5b)

        public string RightHeaderTitle { get; set; }         // "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" hoặc "ĐẢNG CỘNG SẢN VIỆT NAM"
        public string RightHeaderSubtitle { get; set; }      // "Độc lập - Tự do - Hạnh phúc" (NĐ 30) hoặc null (05-HD/VPTW)
        public bool RightHeaderHasUnderline { get; set; }
        public string LocationAndDateLine { get; set; }

        // Phần thân văn bản
        public List<DocumentTextBlock> BodyBlocks { get; set; } = new List<DocumentTextBlock>();

        // Phần cuối trang (bảng 2 cột không viền: Nơi nhận | Chữ ký)
        public string RecipientsHeading { get; set; } = "Nơi nhận:";
        public List<string> RecipientsItems { get; set; } = new List<string>();
        public string SignerAuthority { get; set; }
        public string SignerTitle { get; set; }
        public string SignerName { get; set; }
    }
}
