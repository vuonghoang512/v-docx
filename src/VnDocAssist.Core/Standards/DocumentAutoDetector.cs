using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Standards
{
    public enum DetectedParagraphRole
    {
        Empty = 0,
        InTable = 1,
        HeaderStandalone = 2,
        DocumentTypeTitle = 3,
        DocumentSummary = 4,
        SeparatorRule = 5,
        Salutation = 6,
        LegalBasis = 7,
        CenteredDecisionKeyword = 8,
        SectionHeading = 9,
        ArticleHeading = 10,
        RecipientsHeading = 11,
        RecipientsItem = 12,
        SignerAuthorityOrTitle = 13,
        SignerName = 14,
        BodyParagraph = 15
    }

    public sealed class DocumentStandardDetectionResult
    {
        public DocumentStandard DetectedStandard { get; set; }
        public bool IsAutoDetected { get; set; }
        public int PartyScore { get; set; }
        public int StateScore { get; set; }
        public string Reason { get; set; } = string.Empty;
    }

    /// <summary>
    /// Tự động nhận diện quy chuẩn văn bản (Nghị định 30/2020/NĐ-CP hay Hướng dẫn 05-HD/VPTW)
    /// và phân loại tự động từng thành phần của một văn bản đã đánh sẵn (Tiêu đề, Trích yếu, Kính gửi,
    /// Căn cứ, Đề mục, Điều khoản, Nội dung, Nơi nhận, Chữ ký) để định dạng chuẩn xác chỉ với 1 bấm.
    /// </summary>
    public static class DocumentAutoDetector
    {
        private static readonly HashSet<string> KnownDocumentTitles = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "QUYẾT ĐỊNH", "BÁO CÁO", "KẾ HOẠCH", "THÔNG BÁO", "TỜ TRÌNH", "NGHỊ QUYẾT",
            "BIÊN BẢN", "HƯỚNG DẪN", "CHƯƠNG TRÌNH", "QUY CHẾ", "QUY CHẾ LÀM VIỆC",
            "GIẤY MỜI", "GIẤY GIỚI THIỆU", "GIẤY XÁC NHẬN", "KẾT LUẬN", "ĐỀ CƯƠNG",
            "ĐỀ CƯƠNG GỢI Ý BÁO CÁO", "BÁO CÁO KIỂM ĐIỂM", "THÔNG TRI", "CHỈ THỊ",
            "CÔNG ĐIỆN", "PHỤ LỤC", "CÔNG VĂN", "HỢP ĐỒNG", "BẢN CAM KẾT",
            "PHIẾU CHUYỂN", "PHIẾU GỬI", "PHIẾU BÁO", "GIẤY ỦY QUYỀN", "QUY ĐỊNH"
        };

        private static readonly Regex PartyDocNumberRegex = new Regex(
            @"\bSố\s+\d*\s*-[A-ZĐ]{1,4}/",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex StateDocNumberRegex = new Regex(
            @"\bSố:\s*\d*\s*/[A-ZĐ]{1,4}-",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PartySignerPrefixRegex = new Regex(
            @"^(?:T/M|T/L|K/T|TM/)\s+",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex StateSignerPrefixRegex = new Regex(
            @"^(?:TM\.|KT\.|TL\.|TUQ\.|Q\.)\s*",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DateLineRegex = new Regex(
            @"^.{2,40},\s*ngày\s+[\d\.]{0,4}\s*tháng\s+[\d\.]{0,4}\s*năm\s+[\d\.]{0,6}\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DocNumberLineRegex = new Regex(
            @"^Số\s*:?\s*[\d\.\s]*[-/][^\r\n]{1,40}$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SeparatorRegex = new Regex(
            @"^[\-–—_=*.\s]{3,40}$",
            RegexOptions.Compiled);

        private static readonly Regex SalutationRegex = new Regex(
            @"^(?:Kính\s+gửi|Kính\s+trình)\s*:",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LegalBasisRegex = new Regex(
            @"^(?:Căn\s+cứ|Xét\s+đề\s+nghị|Theo\s+đề\s+nghị|Xét\s+tờ\s+trình|Theo\s+quy\s+định)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ArticleHeadingRegex = new Regex(
            @"^Điều\s+\d+\s*[\.\:]",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SectionHeadingRegex = new Regex(
            @"^(?:(?:PHẦN|CHƯƠNG|MỤC)\s+[0-9IVXLCDM]+(?:\b|[\.\:\-])|[IVXLCDM]{1,5}[\.\-]\s+\S)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex CenteredDecisionRegex = new Regex(
            @"^(?:QUYẾT\s+ĐỊNH|NGHỊ\s+QUYẾT|THỐNG\s+NHẤT\s+KẾT\s+LUẬN|KẾT\s+LUẬN)\s*:\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RecipientsHeadingRegex = new Regex(
            @"^Nơi\s+nhận\s*:\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SignerTitleLineRegex = new Regex(
            @"^(?:(?:TM\.|KT\.|TL\.|TUQ\.|Q\.|T/M|K/T|T/L)\s+.+|" +
            @"(?:CHỦ\s+TỊCH|PHÓ\s+CHỦ\s+TỊCH|CHỦ\s+NHIỆM|PHÓ\s+CHỦ\s+NHIỆM|" +
            @"BÍ\s+THƯ|PHÓ\s+BÍ\s+THƯ(?:\s+THƯỜNG\s+TRỰC)?|ỦY\s+VIÊN|" +
            @"GIÁM\s+ĐỐC|PHÓ\s+GIÁM\s+ĐỐC|TRƯỞNG\s+PHÒNG|PHÓ\s+TRƯỞNG\s+PHÒNG|" +
            @"CHÁNH\s+VĂN\s+PHÒNG|PHÓ\s+CHÁNH\s+VĂN\s+PHÒNG|HIỆU\s+TRƯỞNG|PHÓ\s+HIỆU\s+TRƯỞNG|" +
            @"TRƯỞNG\s+ĐOÀN|THƯ\s+KÝ|CHỦ\s+TỌA|NGƯỜI\s+LẬP\s+BIỂU|NGƯỜI\s+BÁO\s+CÁO))\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// Nhận diện văn bản thuộc chuẩn Nghị định 30/2020/NĐ-CP hay Hướng dẫn 05-HD/VPTW
        /// dựa trên các dấu hiệu đặc trưng (Quốc hiệu, ĐẢNG CỘNG SẢN VIỆT NAM, số ký hiệu, thể thức ký, tên cơ quan).
        /// </summary>
        public static DocumentStandardDetectionResult DetectStandard(
            IEnumerable<string> paragraphs,
            DocumentStandard fallbackStandard)
        {
            int partyScore = 0;
            int stateScore = 0;
            var partyReasons = new List<string>();
            var stateReasons = new List<string>();

            if (paragraphs != null)
            {
                foreach (string raw in paragraphs)
                {
                    if (string.IsNullOrWhiteSpace(raw)) continue;
                    string line = raw.Trim();

                    if (line.IndexOf("ĐẢNG CỘNG SẢN VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        partyScore += 15;
                        AddUnique(partyReasons, "ĐẢNG CỘNG SẢN VIỆT NAM");
                    }

                    if (line.IndexOf("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        stateScore += 15;
                        AddUnique(stateReasons, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");
                    }

                    if (line.IndexOf("Độc lập - Tự do - Hạnh phúc", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        stateScore += 10;
                        AddUnique(stateReasons, "Độc lập - Tự do - Hạnh phúc");
                    }

                    if (PartyDocNumberRegex.IsMatch(line))
                    {
                        partyScore += 6;
                        AddUnique(partyReasons, "Số ký hiệu văn bản Đảng");
                    }

                    if (StateDocNumberRegex.IsMatch(line))
                    {
                        stateScore += 6;
                        AddUnique(stateReasons, "Số ký hiệu NĐ 30");
                    }

                    if (PartySignerPrefixRegex.IsMatch(line))
                    {
                        partyScore += 5;
                        AddUnique(partyReasons, "Thể thức ký T/M, K/T");
                    }

                    if (StateSignerPrefixRegex.IsMatch(line))
                    {
                        stateScore += 5;
                        AddUnique(stateReasons, "Thể thức ký TM., KT.");
                    }

                    if (line.IndexOf("ỦY BAN KIỂM TRA", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("ĐẢNG ỦY", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("BAN CHẤP HÀNH ĐẢNG", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("BAN THƯỜNG VỤ", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("CHI BỘ", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("TỈNH ỦY", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("HUYỆN ỦY", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        partyScore += 3;
                        AddUnique(partyReasons, "Cơ quan/tổ chức Đảng");
                    }

                    if (line.IndexOf("ỦY BAN NHÂN DÂN", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        line.IndexOf("HỘI ĐỒNG NHÂN DÂN", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        stateScore += 3;
                        AddUnique(stateReasons, "Cơ quan Hành chính Nhà nước");
                    }

                    if (line.StartsWith("Kính trình:", StringComparison.OrdinalIgnoreCase))
                    {
                        partyScore += 3;
                        AddUnique(partyReasons, "Kính trình:");
                    }
                }
            }

            if (partyScore > stateScore && partyScore >= 5)
            {
                return new DocumentStandardDetectionResult
                {
                    DetectedStandard = DocumentStandard.HuongDan05Vptw,
                    IsAutoDetected = true,
                    PartyScore = partyScore,
                    StateScore = stateScore,
                    Reason = string.Join(", ", partyReasons)
                };
            }

            if (stateScore > partyScore && stateScore >= 5)
            {
                return new DocumentStandardDetectionResult
                {
                    DetectedStandard = DocumentStandard.NghiDinh30,
                    IsAutoDetected = true,
                    PartyScore = partyScore,
                    StateScore = stateScore,
                    Reason = string.Join(", ", stateReasons)
                };
            }

            return new DocumentStandardDetectionResult
            {
                DetectedStandard = fallbackStandard,
                IsAutoDetected = false,
                PartyScore = partyScore,
                StateScore = stateScore,
                Reason = "Dùng quy chuẩn đang chọn trên thanh công cụ"
            };
        }

        /// <summary>
        /// Phân loại vai trò của từng đoạn văn bản trong tài liệu đã đánh sẵn
        /// để định dạng chính xác từng phần (Tiêu đề, Trích yếu, Kính gửi, Căn cứ, Đề mục, Nội dung, Nơi nhận, Chữ ký).
        /// </summary>
        public static DetectedParagraphRole[] ClassifyParagraphs(
            IList<string> paragraphTexts,
            IList<bool> isInTableList = null)
        {
            if (paragraphTexts == null || paragraphTexts.Count == 0)
            {
                return Array.Empty<DetectedParagraphRole>();
            }

            int n = paragraphTexts.Count;
            var roles = new DetectedParagraphRole[n];

            // Tìm vị trí các đoạn không trống ngoài bảng để ước lượng phần đầu / phần cuối văn bản
            var bodyIndices = new List<int>();
            for (int i = 0; i < n; i++)
            {
                bool inTable = isInTableList != null && i < isInTableList.Count && isInTableList[i];
                if (inTable)
                {
                    roles[i] = DetectedParagraphRole.InTable;
                    continue;
                }

                if (string.IsNullOrWhiteSpace(paragraphTexts[i]))
                {
                    roles[i] = DetectedParagraphRole.Empty;
                    continue;
                }

                bodyIndices.Add(i);
            }

            bool foundMainTitle = false;
            int mainTitleListPos = -1;
            bool inRecipientsTail = false;
            bool inSignerTail = false;
            int linesAfterSignerTitle = 0;

            for (int pos = 0; pos < bodyIndices.Count; pos++)
            {
                int i = bodyIndices[pos];
                string text = paragraphTexts[i].Trim();
                bool isTopSection = pos <= 10;
                bool isBottomSection = pos >= Math.Max(2, bodyIndices.Count - 14);

                // 1. Dòng kẻ phân cách ("-----", "_____", "*")
                if (SeparatorRegex.IsMatch(text))
                {
                    roles[i] = DetectedParagraphRole.SeparatorRule;
                    continue;
                }

                // 2. Quốc hiệu / Tiêu ngữ / ĐẢNG CỘNG SẢN VIỆT NAM / Số / Ngày tháng đánh ngoài bảng (phần đầu)
                if (isTopSection && !foundMainTitle && IsStandaloneHeaderLine(text))
                {
                    roles[i] = DetectedParagraphRole.HeaderStandalone;
                    continue;
                }

                // 3. Tên loại văn bản (QUYẾT ĐỊNH, BÁO CÁO, KẾ HOẠCH, TỜ TRÌNH, THÔNG BÁO...) ở phần đầu
                if (isTopSection && !foundMainTitle && IsDocumentTypeTitle(text))
                {
                    roles[i] = DetectedParagraphRole.DocumentTypeTitle;
                    foundMainTitle = true;
                    mainTitleListPos = pos;
                    continue;
                }

                // 4. Trích yếu nội dung ngay sau Tên loại văn bản (vd: "về việc ...", "V/v ...", hoặc dòng ngắn tổng kết tiêu đề)
                if (foundMainTitle && pos == mainTitleListPos + 1 && IsDocumentSummaryLine(text))
                {
                    roles[i] = DetectedParagraphRole.DocumentSummary;
                    continue;
                }

                // 5. Kính gửi: / Kính trình:
                if (SalutationRegex.IsMatch(text) && pos <= 12)
                {
                    roles[i] = DetectedParagraphRole.Salutation;
                    continue;
                }

                // 6. Căn cứ pháp lý / Xét đề nghị
                if (LegalBasisRegex.IsMatch(text) && text.Length <= 450 && !inRecipientsTail && !inSignerTail)
                {
                    roles[i] = DetectedParagraphRole.LegalBasis;
                    continue;
                }

                // 7. Từ khóa trung tâm "QUYẾT ĐỊNH:" / "NGHỊ QUYẾT:" / "THỐNG NHẤT KẾT LUẬN:"
                if (CenteredDecisionRegex.IsMatch(text))
                {
                    roles[i] = DetectedParagraphRole.CenteredDecisionKeyword;
                    continue;
                }

                // 8. Nơi nhận: (ở phần cuối văn bản)
                if (isBottomSection && RecipientsHeadingRegex.IsMatch(text))
                {
                    roles[i] = DetectedParagraphRole.RecipientsHeading;
                    inRecipientsTail = true;
                    inSignerTail = false;
                    continue;
                }

                // 9. Khối Quyền hạn / Chức vụ ký ở phần cuối (ngoài bảng)
                if (isBottomSection && SignerTitleLineRegex.IsMatch(text) && text.Length <= 70)
                {
                    roles[i] = DetectedParagraphRole.SignerAuthorityOrTitle;
                    inRecipientsTail = false;
                    inSignerTail = true;
                    linesAfterSignerTitle = 0;
                    continue;
                }

                // 10. Các dòng trong mục Nơi nhận (bắt đầu bằng "-" hoặc "Lưu")
                if (inRecipientsTail)
                {
                    if (text.StartsWith("-", StringComparison.Ordinal) ||
                        text.StartsWith("–", StringComparison.Ordinal) ||
                        text.StartsWith("Lưu", StringComparison.OrdinalIgnoreCase))
                    {
                        roles[i] = DetectedParagraphRole.RecipientsItem;
                        continue;
                    }
                    else
                    {
                        inRecipientsTail = false;
                    }
                }

                // 11. Họ tên người ký ngay sau Chức vụ ký
                if (inSignerTail)
                {
                    linesAfterSignerTitle++;
                    if (linesAfterSignerTitle <= 2 && text.Length <= 45 && !text.EndsWith(".") && !text.EndsWith(";") && !text.Contains(":"))
                    {
                        roles[i] = DetectedParagraphRole.SignerName;
                        continue;
                    }
                    else
                    {
                        inSignerTail = false;
                    }
                }

                // 12. Điều khoản ("Điều 1. ...")
                if (ArticleHeadingRegex.IsMatch(text))
                {
                    roles[i] = DetectedParagraphRole.ArticleHeading;
                    continue;
                }

                // 13. Đề mục lớn (PHẦN, CHƯƠNG, I., I-, II., II-...)
                if (SectionHeadingRegex.IsMatch(text) && text.Length <= 150)
                {
                    roles[i] = DetectedParagraphRole.SectionHeading;
                    continue;
                }

                // 14. Mặc định là đoạn nội dung văn bản
                roles[i] = DetectedParagraphRole.BodyParagraph;
            }

            return roles;
        }

        private static bool IsStandaloneHeaderLine(string text)
        {
            if (text.IndexOf("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0 ||
                text.IndexOf("CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0 ||
                text.IndexOf("Độc lập - Tự do - Hạnh phúc", StringComparison.OrdinalIgnoreCase) >= 0 ||
                text.IndexOf("ĐẢNG CỘNG SẢN VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return true;
            }

            if (DateLineRegex.IsMatch(text) || DocNumberLineRegex.IsMatch(text))
            {
                return true;
            }

            return false;
        }

        private static bool IsDocumentTypeTitle(string text)
        {
            if (string.IsNullOrWhiteSpace(text) || text.Length > 80)
            {
                return false;
            }

            string clean = text.Trim().TrimEnd(':');
            if (KnownDocumentTitles.Contains(clean))
            {
                return true;
            }

            // Hỗ trợ "BÁO CÁO KẾT QUẢ...", "KẾ HOẠCH KIỂM TRA...", "THÔNG BÁO KẾT LUẬN...", "QUYẾT ĐỊNH VỀ VIỆC..."
            if (IsAllCapsText(clean) && clean.Length <= 75 &&
                (clean.StartsWith("BÁO CÁO ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("KẾ HOẠCH ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("THÔNG BÁO ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("QUYẾT ĐỊNH ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("NGHỊ QUYẾT ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("TỜ TRÌNH ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("BIÊN BẢN ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("CHƯƠNG TRÌNH ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("HƯỚNG DẪN ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("KẾT LUẬN ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("ĐỀ CƯƠNG ", StringComparison.OrdinalIgnoreCase) ||
                 clean.StartsWith("PHỤ LỤC ", StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }

            return false;
        }

        private static bool IsDocumentSummaryLine(string text)
        {
            if (string.IsNullOrWhiteSpace(text) || text.Length > 240)
            {
                return false;
            }

            if (text.StartsWith("về việc", StringComparison.OrdinalIgnoreCase) ||
                text.StartsWith("v/v", StringComparison.OrdinalIgnoreCase) ||
                text.StartsWith("về ", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            // Dòng ngắn ngay dưới Tên loại văn bản không bắt đầu bằng Kính gửi/Căn cứ/I./1./Điều và không kết thúc dấu chấm câu dài
            if (text.Length <= 160 &&
                !SalutationRegex.IsMatch(text) &&
                !LegalBasisRegex.IsMatch(text) &&
                !SectionHeadingRegex.IsMatch(text) &&
                !ArticleHeadingRegex.IsMatch(text) &&
                !text.EndsWith(".", StringComparison.Ordinal))
            {
                return true;
            }

            return false;
        }

        private static bool IsAllCapsText(string text)
        {
            bool hasLetter = false;
            foreach (char ch in text)
            {
                if (char.IsLetter(ch))
                {
                    hasLetter = true;
                    if (char.IsLower(ch)) return false;
                }
            }
            return hasLetter;
        }

        private static void AddUnique(List<string> list, string value)
        {
            if (!list.Contains(value))
            {
                list.Add(value);
            }
        }
    }
}
