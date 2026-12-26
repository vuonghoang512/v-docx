using System;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Standards
{
    /// <summary>
    /// Hồ sơ thông số thể thức và kỹ thuật trình bày văn bản theo từng quy chuẩn hiện hành.
    /// </summary>
    public sealed class FormatProfile
    {
        public DocumentStandard Standard { get; set; }
        public string DisplayName { get; set; }
        public string LegalReference { get; set; }

        public string FontFamily { get; set; } = "Times New Roman";

        // Khổ giấy A4 (mm)
        public double PageWidthMm { get; set; } = 210.0;
        public double PageHeightMm { get; set; } = 297.0;

        // Lề trang khuyến nghị và dải hợp lệ (mm)
        public double TopMarginDefaultMm { get; set; }
        public double TopMarginMinMm { get; set; }
        public double TopMarginMaxMm { get; set; }

        public double BottomMarginDefaultMm { get; set; }
        public double BottomMarginMinMm { get; set; }
        public double BottomMarginMaxMm { get; set; }

        public double LeftMarginDefaultMm { get; set; }
        public double LeftMarginMinMm { get; set; }
        public double LeftMarginMaxMm { get; set; }

        public double RightMarginDefaultMm { get; set; }
        public double RightMarginMinMm { get; set; }
        public double RightMarginMaxMm { get; set; }

        public double HeaderDistanceMm { get; set; } = 10.0;

        // Cỡ chữ từng thành phần (pt)
        public double BodyFontSizeDefaultPt { get; set; }
        public double BodyFontSizeMinPt { get; set; }
        public double BodyFontSizeMaxPt { get; set; }

        public double RightTitleFontSizePt { get; set; }
        public double RightSubtitleFontSizePt { get; set; }
        public double AgencyNameFontSizePt { get; set; }
        public double DocumentNumberFontSizePt { get; set; }
        public double DateLineFontSizePt { get; set; }
        public double DocumentTypeTitleFontSizePt { get; set; }
        public double DocumentSummaryFontSizePt { get; set; }
        public double CongVanSummaryFontSizePt { get; set; }
        public bool CongVanSummaryItalic { get; set; }
        public double PageNumberFontSizePt { get; set; }

        // Nơi nhận và Chữ ký
        public double RecipientsHeadingFontSizePt { get; set; }
        public bool RecipientsHeadingBold { get; set; }
        public bool RecipientsHeadingItalic { get; set; }
        public bool RecipientsHeadingUnderline { get; set; }
        public double RecipientsItemFontSizePt { get; set; }

        public double SignerAuthorityFontSizePt { get; set; }
        public double SignerTitleFontSizePt { get; set; }
        public bool SignerTitleBold { get; set; }
        public double SignerNameFontSizePt { get; set; }

        // Khoảng cách đoạn & dòng
        public double FirstLineIndentMm { get; set; }
        public double MinParagraphSpacingPt { get; set; } = 6.0;
        public bool UseExactLineSpacing { get; set; }
        public double ExactLineSpacingDefaultPt { get; set; }
        public double ExactLineSpacingMinPt { get; set; }
        public double ExactLineSpacingMaxPt { get; set; }
        public double MultipleLineSpacingDefault { get; set; }
        public double MultipleLineSpacingMin { get; set; } = 1.0;
        public double MultipleLineSpacingMax { get; set; } = 1.5;
    }

    public static class FormatProfiles
    {
        public const double PointsPerMm = 72.0 / 25.4;

        public static double MmToPoints(double mm) => mm * PointsPerMm;
        public static double PointsToMm(double pt) => pt / PointsPerMm;

        /// <summary>
        /// Chuẩn Nghị định 30/2020/NĐ-CP ngày 05/3/2020 của Chính phủ về công tác văn thư.
        /// </summary>
        public static FormatProfile NghiDinh30 => new FormatProfile
        {
            Standard = DocumentStandard.NghiDinh30,
            DisplayName = "Nghị định 30/2020/NĐ-CP (Hành chính Nhà nước)",
            LegalReference = "Phụ lục I, Nghị định số 30/2020/NĐ-CP",
            FontFamily = "Times New Roman",

            PageWidthMm = 210.0,
            PageHeightMm = 297.0,

            TopMarginDefaultMm = 20.0,
            TopMarginMinMm = 20.0,
            TopMarginMaxMm = 25.0,

            BottomMarginDefaultMm = 20.0,
            BottomMarginMinMm = 20.0,
            BottomMarginMaxMm = 25.0,

            LeftMarginDefaultMm = 30.0,
            LeftMarginMinMm = 30.0,
            LeftMarginMaxMm = 35.0,

            RightMarginDefaultMm = 15.0,
            RightMarginMinMm = 15.0,
            RightMarginMaxMm = 20.0,

            HeaderDistanceMm = 10.0,

            BodyFontSizeDefaultPt = 14.0,
            BodyFontSizeMinPt = 13.0,
            BodyFontSizeMaxPt = 14.0,

            RightTitleFontSizePt = 12.0,
            RightSubtitleFontSizePt = 13.0,
            AgencyNameFontSizePt = 12.0,
            DocumentNumberFontSizePt = 13.0,
            DateLineFontSizePt = 13.0,
            DocumentTypeTitleFontSizePt = 14.0,
            DocumentSummaryFontSizePt = 14.0,
            CongVanSummaryFontSizePt = 12.0,
            CongVanSummaryItalic = false,
            PageNumberFontSizePt = 13.0,

            RecipientsHeadingFontSizePt = 12.0,
            RecipientsHeadingBold = true,
            RecipientsHeadingItalic = true,
            RecipientsHeadingUnderline = false,
            RecipientsItemFontSizePt = 11.0,

            SignerAuthorityFontSizePt = 13.0,
            SignerTitleFontSizePt = 13.0,
            SignerTitleBold = true,
            SignerNameFontSizePt = 13.0,

            FirstLineIndentMm = 12.7,
            MinParagraphSpacingPt = 6.0,
            UseExactLineSpacing = false,
            MultipleLineSpacingDefault = 1.15,
            MultipleLineSpacingMin = 1.0,
            MultipleLineSpacingMax = 1.5
        };

        /// <summary>
        /// Chuẩn Hướng dẫn 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng
        /// về thể thức và kỹ thuật trình bày văn bản của Đảng (thực hiện Quy định 399-QĐ/TW).
        /// </summary>
        public static FormatProfile HuongDan05Vptw => new FormatProfile
        {
            Standard = DocumentStandard.HuongDan05Vptw,
            DisplayName = "Hướng dẫn 05-HD/VPTW (Văn bản của Đảng)",
            LegalReference = "Hướng dẫn số 05-HD/VPTW ngày 27/5/2026",
            FontFamily = "Times New Roman",

            PageWidthMm = 210.0,
            PageHeightMm = 297.0,

            TopMarginDefaultMm = 20.0,
            TopMarginMinMm = 20.0,
            TopMarginMaxMm = 20.0,

            BottomMarginDefaultMm = 20.0,
            BottomMarginMinMm = 20.0,
            BottomMarginMaxMm = 20.0,

            LeftMarginDefaultMm = 30.0,
            LeftMarginMinMm = 30.0,
            LeftMarginMaxMm = 30.0,

            RightMarginDefaultMm = 15.0,
            RightMarginMinMm = 15.0,
            RightMarginMaxMm = 15.0,

            HeaderDistanceMm = 10.0,

            BodyFontSizeDefaultPt = 14.0,
            BodyFontSizeMinPt = 14.0,
            BodyFontSizeMaxPt = 15.0,

            RightTitleFontSizePt = 15.0,
            RightSubtitleFontSizePt = 0.0,
            AgencyNameFontSizePt = 14.0,
            DocumentNumberFontSizePt = 14.0,
            DateLineFontSizePt = 14.0,
            DocumentTypeTitleFontSizePt = 15.0,
            DocumentSummaryFontSizePt = 14.0,
            CongVanSummaryFontSizePt = 12.0,
            CongVanSummaryItalic = true,
            PageNumberFontSizePt = 14.0,

            RecipientsHeadingFontSizePt = 14.0,
            RecipientsHeadingBold = false,
            RecipientsHeadingItalic = false,
            RecipientsHeadingUnderline = true,
            RecipientsItemFontSizePt = 12.0,

            SignerAuthorityFontSizePt = 14.0,
            SignerTitleFontSizePt = 14.0,
            SignerTitleBold = false,
            SignerNameFontSizePt = 14.0,

            FirstLineIndentMm = 10.0,
            MinParagraphSpacingPt = 6.0,
            UseExactLineSpacing = true,
            ExactLineSpacingDefaultPt = 18.0,
            ExactLineSpacingMinPt = 18.0,
            ExactLineSpacingMaxPt = 22.0,
            MultipleLineSpacingDefault = 1.0,
            MultipleLineSpacingMin = 1.0,
            MultipleLineSpacingMax = 1.5
        };

        public static FormatProfile Get(DocumentStandard standard)
        {
            return standard == DocumentStandard.HuongDan05Vptw ? HuongDan05Vptw : NghiDinh30;
        }

        /// <summary>
        /// Trả về thông số giãn dòng/đoạn mặc định thuần túy theo quy chuẩn (không phụ thuộc cấu hình người dùng).
        /// Mặc định Hướng dẫn 05: Exactly 18pt, Before 6pt, After 6pt.
        /// </summary>
        public static LineSpacingOptions GetStandardBaselineLineSpacing(DocumentStandard standard)
        {
            FormatProfile profile = Get(standard);
            if (profile.UseExactLineSpacing)
            {
                return new LineSpacingOptions
                {
                    Mode = LineSpacingMode.Exactly,
                    LineSpacingValue = profile.ExactLineSpacingDefaultPt,
                    SpaceBeforePt = 6.0,
                    SpaceAfterPt = 6.0,
                    ApplyToSelectionOnly = false,
                    SkipTables = true
                };
            }

            return new LineSpacingOptions
            {
                Mode = LineSpacingMode.Multiple,
                LineSpacingValue = profile.MultipleLineSpacingDefault,
                SpaceBeforePt = 6.0,
                SpaceAfterPt = 6.0,
                ApplyToSelectionOnly = false,
                SkipTables = true
            };
        }

        /// <summary>
        /// Trả về thông số giãn dòng/đoạn mặc định kết hợp với cấu hình đã lưu của người dùng.
        /// </summary>
        public static LineSpacingOptions GetDefaultLineSpacing(DocumentStandard standard, AgencySettings settings = null)
        {
            if (settings == null)
            {
                return GetStandardBaselineLineSpacing(standard);
            }

            settings.EnsureDefaults();
            if (standard == DocumentStandard.HuongDan05Vptw)
            {
                return new LineSpacingOptions
                {
                    Mode = LineSpacingMode.Exactly,
                    LineSpacingValue = settings.HuongDan05LineSpacingPt,
                    SpaceBeforePt = settings.HuongDan05SpaceBeforePt,
                    SpaceAfterPt = settings.HuongDan05SpaceAfterPt,
                    ApplyToSelectionOnly = false,
                    SkipTables = true
                };
            }

            return new LineSpacingOptions
            {
                Mode = LineSpacingMode.Multiple,
                LineSpacingValue = settings.NghiDinh30LineSpacingMultiple,
                SpaceBeforePt = settings.NghiDinh30SpaceBeforePt,
                SpaceAfterPt = settings.NghiDinh30SpaceAfterPt,
                ApplyToSelectionOnly = false,
                SkipTables = true
            };
        }

        /// <summary>
        /// Kiểm tra thông số giãn dòng/đoạn có nằm trong ngưỡng quy định của NĐ 30 hoặc HD 05-HD/VPTW hay không.
        /// </summary>
        public static (bool IsCompliant, string Message) ValidateLineSpacing(DocumentStandard standard, LineSpacingOptions options)
        {
            if (options == null)
            {
                return (false, "Chưa có thông số giãn dòng.");
            }

            FormatProfile profile = Get(standard);
            bool paragraphSpacingOk = (options.SpaceBeforePt + options.SpaceAfterPt) >= profile.MinParagraphSpacingPt - 0.01;

            if (standard == DocumentStandard.HuongDan05Vptw)
            {
                bool lineOk = options.Mode == LineSpacingMode.Exactly &&
                              options.LineSpacingValue >= profile.ExactLineSpacingMinPt - 0.01 &&
                              options.LineSpacingValue <= profile.ExactLineSpacingMaxPt + 0.01;

                if (lineOk && paragraphSpacingOk)
                {
                    return (true, $"Đạt chuẩn Hướng dẫn 05-HD/VPTW (Exactly {options.LineSpacingValue:0.#}pt trong khoảng 18–22pt, cách đoạn {options.SpaceBeforePt + options.SpaceAfterPt:0.#}pt ≥ 6pt).");
                }

                if (!lineOk)
                {
                    return (false, "Lưu ý: Hướng dẫn 05-HD/VPTW quy định giãn dòng kiểu Exactly từ 18pt đến 22pt (vẫn có thể áp dụng nếu bạn muốn tùy chỉnh riêng).");
                }

                return (false, "Lưu ý: Khoảng cách giữa các đoạn (Trước + Sau) đang nhỏ hơn mức tối thiểu 6pt theo Hướng dẫn 05-HD/VPTW.");
            }

            // Nghị định 30/2020/NĐ-CP: khoảng cách dòng tối thiểu từ dòng đơn (1.0) đến 1.5 dòng; khoảng cách đoạn tối thiểu 6pt
            bool nd30LineOk = options.Mode == LineSpacingMode.Multiple &&
                              options.LineSpacingValue >= profile.MultipleLineSpacingMin - 0.01 &&
                              options.LineSpacingValue <= profile.MultipleLineSpacingMax + 0.01;

            if (nd30LineOk && paragraphSpacingOk)
            {
                return (true, $"Đạt chuẩn Nghị định 30/2020/NĐ-CP (Multiple {options.LineSpacingValue:0.##} dòng trong khoảng 1,0–1,5 dòng, cách đoạn {options.SpaceBeforePt + options.SpaceAfterPt:0.#}pt ≥ 6pt).");
            }

            if (!nd30LineOk)
            {
                return (false, "Lưu ý: Nghị định 30/2020/NĐ-CP quy định giãn dòng từ đơn (1,0) đến 1,5 dòng (vẫn có thể áp dụng nếu bạn muốn tùy chỉnh riêng).");
            }

            return (false, "Lưu ý: Khoảng cách giữa các đoạn (Trước + Sau) đang nhỏ hơn mức tối thiểu 6pt theo Nghị định 30/2020/NĐ-CP.");
        }

        /// <summary>
        /// Định dạng dòng địa danh và ngày, tháng, năm theo chuẩn (thêm số 0 cho ngày 1-9 và tháng 1-2).
        /// </summary>
        public static string FormatLocationAndDate(string location, DateTime date)
        {
            string cleanLocation = string.IsNullOrWhiteSpace(location) ? "..." : location.Trim();
            string dayStr = date.Day < 10 ? "0" + date.Day : date.Day.ToString();
            string monthStr = date.Month <= 2 ? "0" + date.Month : date.Month.ToString();
            return $"{cleanLocation}, ngày {dayStr} tháng {monthStr} năm {date.Year}";
        }

        /// <summary>
        /// Định dạng dòng số và ký hiệu văn bản đúng theo NĐ 30 (có dấu ':') hoặc 05-HD/VPTW (không dấu ':').
        /// </summary>
        public static string FormatDocumentNumber(DocumentStandard standard, string number, string typeCode, string agencyCode)
        {
            string cleanNumber = string.IsNullOrWhiteSpace(number) ? "..." : number.Trim();
            if (int.TryParse(cleanNumber, out int numericValue) && numericValue > 0 && numericValue < 10 && !cleanNumber.StartsWith("0"))
            {
                cleanNumber = "0" + numericValue;
            }

            string cleanAgency = string.IsNullOrWhiteSpace(agencyCode) ? "..." : agencyCode.Trim().ToUpperInvariant();
            string cleanType = string.IsNullOrWhiteSpace(typeCode) ? string.Empty : typeCode.Trim();

            if (standard == DocumentStandard.HuongDan05Vptw)
            {
                // Hướng dẫn 05-HD/VPTW: "Số 05-HD/VPTW" (không có dấu hai chấm sau Số)
                if (string.IsNullOrEmpty(cleanType))
                {
                    return $"Số {cleanNumber}-CV/{cleanAgency}";
                }
                return $"Số {cleanNumber}-{cleanType}/{cleanAgency}";
            }

            // Nghị định 30/2020/NĐ-CP: "Số: .../QĐ-UBND", Công văn: "Số: .../UBND-..."
            if (string.IsNullOrEmpty(cleanType) || string.Equals(cleanType, "CV", StringComparison.OrdinalIgnoreCase))
            {
                return $"Số: {cleanNumber}/{cleanAgency}";
            }
            return $"Số: {cleanNumber}/{cleanType}-{cleanAgency}";
        }
    }
}
