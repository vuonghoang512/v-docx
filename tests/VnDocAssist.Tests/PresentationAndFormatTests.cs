using System.Collections.Generic;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Proofing;
using Xunit;

namespace VnDocAssist.Tests
{
    public class PresentationAndFormatTests
    {
        [Fact]
        public void PresentationChecker_ShouldDetectSpacingPunctuationDuplicateAndDatePadding()
        {
            var engine = new DocumentProofingEngine();
            var para = new ParagraphSnapshot
            {
                Index = 1,
                Text = "   Hà Nội , ngày 5 tháng 2 năm 2026:thực  hiện các các nhiệm vụ ( theo kế hoạch)."
            };
            var snapshot = new DocumentSnapshot { Paragraphs = new List<ParagraphSnapshot> { para } };

            var issues = engine.Analyze(snapshot, DocumentStandard.NghiDinh30);

            Assert.Contains(issues, i => i.RuleId == "PUNC_LEADING_SPACES");
            Assert.Contains(issues, i => i.RuleId == "PUNC_SPACE_BEFORE");
            Assert.Contains(issues, i => i.RuleId == "PUNC_MISSING_SPACE_AFTER");
            Assert.Contains(issues, i => i.RuleId == "PUNC_DOUBLE_SPACE");
            Assert.Contains(issues, i => i.RuleId == "TEXT_DUPLICATE_WORD");
            Assert.Contains(issues, i => i.RuleId == "PUNC_SPACE_AFTER_OPEN_BRACKET");
            Assert.Contains(issues, i => i.RuleId == "STD_DATE_DAY_ZERO");
            Assert.Contains(issues, i => i.RuleId == "STD_DATE_MONTH_ZERO");

            string autoFixed = engine.AutoFixParagraph(para.Text, DocumentStandard.NghiDinh30);
            Assert.Equal("Hà Nội, ngày 05 tháng 02 năm 2026: thực hiện các nhiệm vụ (theo kế hoạch).", autoFixed);
        }

        [Fact]
        public void DocumentNumberAndSignerRules_ShouldDifferBetweenDecree30AndGuidance05()
        {
            // Kiểm tra theo Hướng dẫn 05-HD/VPTW: không dấu ':', số < 10 phải thêm 0, ký thay mặt dùng 'T/M'
            var partySnap = new DocumentSnapshot
            {
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot { Index = 1, Text = "Số: 5-HD/VPTW" },
                    new ParagraphSnapshot { Index = 2, Text = "TM. BAN THƯỜNG VỤ" }
                }
            };
            var engine = new DocumentProofingEngine();
            var partyIssues = engine.Analyze(partySnap, DocumentStandard.HuongDan05Vptw);
            Assert.Contains(partyIssues, i => i.RuleId == "STD_HD05_NUMBER_NO_COLON");
            Assert.Contains(partyIssues, i => i.RuleId == "STD_HD05_SIGNER_TM");

            Assert.Equal("Số 05-HD/VPTW", engine.AutoFixParagraph("Số: 5-HD/VPTW", DocumentStandard.HuongDan05Vptw));
            Assert.Equal("T/M BAN THƯỜNG VỤ", engine.AutoFixParagraph("TM. BAN THƯỜNG VỤ", DocumentStandard.HuongDan05Vptw));

            // Kiểm tra theo Nghị định 30: phải có dấu ':', ký thay mặt dùng 'TM.'
            var stateSnap = new DocumentSnapshot
            {
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot { Index = 1, Text = "Số 12/QĐ-UBND" },
                    new ParagraphSnapshot { Index = 2, Text = "T/M ỦY BAN NHÂN DÂN" }
                }
            };
            var stateIssues = engine.Analyze(stateSnap, DocumentStandard.NghiDinh30);
            Assert.Contains(stateIssues, i => i.RuleId == "STD_ND30_NUMBER_COLON");
            Assert.Contains(stateIssues, i => i.RuleId == "STD_ND30_SIGNER_TM");

            Assert.Equal("Số: 12/QĐ-UBND", engine.AutoFixParagraph("Số 12/QĐ-UBND", DocumentStandard.NghiDinh30));
            Assert.Equal("TM. ỦY BAN NHÂN DÂN", engine.AutoFixParagraph("T/M ỦY BAN NHÂN DÂN", DocumentStandard.NghiDinh30));
        }

        [Fact]
        public void FormatComplianceChecker_ShouldValidateGuidance05MarginsLineSpacingAndDuplex()
        {
            var snap = new DocumentSnapshot
            {
                PageCount = 3,
                HasPageNumbersInHeader = false,
                PageSetup = new PageSetupSnapshot
                {
                    PageWidthMm = 215.9, // Letter thay vì A4
                    PageHeightMm = 279.4,
                    TopMarginMm = 25.4,
                    BottomMarginMm = 25.4,
                    LeftMarginMm = 25.4,
                    RightMarginMm = 25.4,
                    MirrorMargins = false
                },
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "Đây là đoạn nội dung văn bản khá dài dùng font sai và giãn dòng không đúng quy định của Hướng dẫn 05-HD/VPTW.",
                        FontName = "Arial",
                        FontSizePt = 12,
                        IsLineSpacingExactly = false,
                        LineSpacingPt = 14,
                        SpaceBeforePt = 0,
                        SpaceAfterPt = 0
                    }
                }
            };

            var issues = FormatComplianceChecker.CheckDocument(
                snap,
                DocumentStandard.HuongDan05Vptw,
                PrintDuplexMode.DoubleSidedMirror);

            Assert.Contains(issues, i => i.RuleId == "FMT_PAGE_SIZE_A4");
            Assert.Contains(issues, i => i.RuleId == "FMT_HD05_MIRROR_MARGINS");
            Assert.Contains(issues, i => i.RuleId == "FMT_PAGE_NUMBER_MISSING");
            Assert.Contains(issues, i => i.RuleId == "FMT_FONT_FAMILY");
            Assert.Contains(issues, i => i.RuleId == "FMT_BODY_FONT_SIZE");
            Assert.Contains(issues, i => i.RuleId == "FMT_HD05_LINE_SPACING");
        }

        [Fact]
        public void FormatComplianceChecker_ShouldDetectUncenteredPageNumberAndNd30LineSpacing()
        {
            var snap = new DocumentSnapshot
            {
                PageCount = 2,
                HasPageNumbersInHeader = true,
                IsPageNumberCentered = false,
                PageSetup = new PageSetupSnapshot { DifferentFirstPageHeaderFooter = true },
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "Đây là đoạn nội dung văn bản hành chính dài hơn bốn mươi ký tự có khoảng cách dòng bị đặt quá rộng.",
                        FontName = "Times New Roman",
                        FontSizePt = 14,
                        IsLineSpacingExactly = false,
                        LineSpacingMultiple = 2.0,
                        SpaceBeforePt = 0,
                        SpaceAfterPt = 6
                    }
                }
            };

            var issues = FormatComplianceChecker.CheckDocument(snap, DocumentStandard.NghiDinh30);
            Assert.Contains(issues, i => i.RuleId == "FMT_PAGE_NUMBER_ALIGNMENT");
            Assert.Contains(issues, i => i.RuleId == "FMT_ND30_LINE_SPACING");
        }

        [Fact]
        public void ProofingEngine_ShouldSeparateSpellingAndPresentationModes()
        {
            var engine = new DocumentProofingEngine();
            var snap = new DocumentSnapshot
            {
                PageCount = 2,
                HasPageNumbersInHeader = true,
                IsPageNumberCentered = false,
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "  Cơ quan cần sử lý nhanh các thủ tục , theo đúng quy định ngày 5 tháng 2 năm 2026.",
                        FontName = "Times New Roman",
                        FontSizePt = 14,
                        SpaceAfterPt = 6
                    }
                }
            };

            var spellOnly = engine.Analyze(snap, DocumentStandard.NghiDinh30, null, ProofingMode.SpellingOnly);
            Assert.NotEmpty(spellOnly);
            Assert.All(spellOnly, i => Assert.Equal(IssueCategory.Spelling, i.Category));
            Assert.Contains(spellOnly, i => i.OriginalText.Contains("sử lý"));

            var presentationOnly = engine.Analyze(snap, DocumentStandard.NghiDinh30, null, ProofingMode.PresentationAndFormatOnly);
            Assert.NotEmpty(presentationOnly);
            Assert.DoesNotContain(presentationOnly, i => i.Category == IssueCategory.Spelling);
            Assert.Contains(presentationOnly, i => i.RuleId == "PUNC_LEADING_SPACES");
            Assert.Contains(presentationOnly, i => i.RuleId == "FMT_PAGE_NUMBER_ALIGNMENT");

            // Kiểm tra sửa tự động riêng từng chế độ
            string text = "  Cần sử lý , ngày 5 tháng 2 năm 2026.";
            string fixedSpellOnly = engine.AutoFixParagraph(text, DocumentStandard.NghiDinh30, null, ProofingMode.SpellingOnly);
            Assert.Contains("xử lý", fixedSpellOnly);
            Assert.StartsWith("  ", fixedSpellOnly); // không đụng vào khoảng trắng trình bày

            string fixedPresOnly = engine.AutoFixParagraph(text, DocumentStandard.NghiDinh30, null, ProofingMode.PresentationAndFormatOnly);
            Assert.Contains("sử lý", fixedPresOnly); // không đụng vào chính tả
            Assert.Contains("ngày 05 tháng 02", fixedPresOnly);
            Assert.False(fixedPresOnly.StartsWith(" "));
        }

        [Fact]
        public void FormatProfiles_LineSpacingDefaultsAndValidation_ShouldFollowNd30AndHd05()
        {
            var nd30Default = VnDocAssist.Core.Standards.FormatProfiles.GetStandardBaselineLineSpacing(DocumentStandard.NghiDinh30);
            Assert.Equal(LineSpacingMode.Multiple, nd30Default.Mode);
            Assert.Equal(1.15, nd30Default.LineSpacingValue);
            Assert.Equal(6.0, nd30Default.SpaceBeforePt);
            Assert.Equal(6.0, nd30Default.SpaceAfterPt);
            Assert.True(VnDocAssist.Core.Standards.FormatProfiles.ValidateLineSpacing(DocumentStandard.NghiDinh30, nd30Default).IsCompliant);

            var hd05Default = VnDocAssist.Core.Standards.FormatProfiles.GetStandardBaselineLineSpacing(DocumentStandard.HuongDan05Vptw);
            Assert.Equal(LineSpacingMode.Exactly, hd05Default.Mode);
            Assert.Equal(18.0, hd05Default.LineSpacingValue);
            Assert.Equal(6.0, hd05Default.SpaceBeforePt);
            Assert.Equal(6.0, hd05Default.SpaceAfterPt);
            Assert.True(VnDocAssist.Core.Standards.FormatProfiles.ValidateLineSpacing(DocumentStandard.HuongDan05Vptw, hd05Default).IsCompliant);

            // Kiểm tra tự nâng cấp cấu hình cũ v1.4.0 (19pt, Before 0pt) sang mặc định v1.5.0 (18pt, Before 6pt, After 6pt)
            var legacySettings = new AgencySettings
            {
                SettingsSchemaVersion = 0,
                HuongDan05LineSpacingPt = 19.0,
                HuongDan05SpaceBeforePt = 0.0,
                HuongDan05SpaceAfterPt = 6.0,
                NghiDinh30SpaceBeforePt = 0.0,
                NghiDinh30SpaceAfterPt = 6.0
            };
            legacySettings.EnsureDefaults();
            Assert.Equal(18.0, legacySettings.HuongDan05LineSpacingPt);
            Assert.Equal(6.0, legacySettings.HuongDan05SpaceBeforePt);
            Assert.Equal(6.0, legacySettings.HuongDan05SpaceAfterPt);
            Assert.Equal(6.0, legacySettings.NghiDinh30SpaceBeforePt);
            Assert.Equal(6.0, legacySettings.NghiDinh30SpaceAfterPt);

            // Kiểm tra giá trị ngoài ngưỡng quy định được cảnh báo rõ
            var invalidNd30 = new LineSpacingOptions { Mode = LineSpacingMode.Multiple, LineSpacingValue = 2.0, SpaceAfterPt = 6.0 };
            Assert.False(VnDocAssist.Core.Standards.FormatProfiles.ValidateLineSpacing(DocumentStandard.NghiDinh30, invalidNd30).IsCompliant);

            var invalidHd05 = new LineSpacingOptions { Mode = LineSpacingMode.Exactly, LineSpacingValue = 15.0, SpaceAfterPt = 6.0 };
            Assert.False(VnDocAssist.Core.Standards.FormatProfiles.ValidateLineSpacing(DocumentStandard.HuongDan05Vptw, invalidHd05).IsCompliant);

            // Kiểm tra lưu/đọc tùy chỉnh qua AgencySettings
            var settings = new AgencySettings
            {
                NghiDinh30LineSpacingMultiple = 1.25,
                NghiDinh30SpaceBeforePt = 6.0,
                NghiDinh30SpaceAfterPt = 8.0,
                HuongDan05LineSpacingPt = 20.0,
                HuongDan05SpaceBeforePt = 3.0,
                HuongDan05SpaceAfterPt = 6.0
            };
            var customNd30 = VnDocAssist.Core.Standards.FormatProfiles.GetDefaultLineSpacing(DocumentStandard.NghiDinh30, settings);
            Assert.Equal(1.25, customNd30.LineSpacingValue);
            Assert.Equal(8.0, customNd30.SpaceAfterPt);

            var customHd05 = VnDocAssist.Core.Standards.FormatProfiles.GetDefaultLineSpacing(DocumentStandard.HuongDan05Vptw, settings);
            Assert.Equal(20.0, customHd05.LineSpacingValue);
            Assert.Equal(3.0, customHd05.SpaceBeforePt);
            Assert.Equal(6.0, customHd05.SpaceAfterPt);
        }

        [Fact]
        public void VietnameseHeadingDetector_ShouldIdentifyOutlineLevelsWithoutTouchingBodyText()
        {
            Assert.Equal(1, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("PHẦN THỨ NHẤT: TÌNH HÌNH THỰC HIỆN", true, false));
            Assert.Equal(1, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("I. Đánh giá chung", true, false));
            Assert.Equal(1, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("Điều 1. Phạm vi điều chỉnh", false, false));
            Assert.Equal(2, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("1. Công tác kiểm tra, giám sát", true, false));
            Assert.Equal(3, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("1.1. Kết quả kiểm tra định kỳ", false, false));
            Assert.Equal(3, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("a) Nội dung kiểm tra", true, false));

            // Không nhận diện bảng, mục lục, số văn bản hoặc đoạn văn dài
            Assert.Equal(0, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("I. Tiêu đề trong bảng", true, true));
            Assert.Equal(0, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("MỤC LỤC", true, false));
            Assert.Equal(0, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("Số: 05/BC-UBKT", false, false));
            Assert.Equal(0, VnDocAssist.Core.Standards.VietnameseHeadingDetector.DetectOutlineLevel("Đây là một câu nội dung bình thường trong văn bản hành chính không phải đề mục.", false, false));
        }

        [Fact]
        public void SafeAutoFixEdits_ShouldBeNonOverlappingDescendingAndPreserveSurroundingText()
        {
            var engine = new DocumentProofingEngine();
            string text = "  Cơ quan cần sử lý nhanh , theo quy định ngày 5 tháng 2 năm 2026.";

            var edits = engine.FindSafeAutoFixEditsForParagraph(text, DocumentStandard.NghiDinh30, ProofingMode.All);
            Assert.NotEmpty(edits);

            // Kiểm tra sắp xếp giảm dần theo StartOffset và không chồng lấn
            for (int i = 1; i < edits.Count; i++)
            {
                Assert.True(edits[i - 1].StartOffset >= edits[i].StartOffset + edits[i].Length);
            }

            // Áp dụng từng phép sửa cục bộ từ phải sang trái và kiểm tra không mất bất kỳ từ nào
            string result = text;
            foreach (var edit in edits)
            {
                Assert.Equal(edit.OriginalText, result.Substring(edit.StartOffset, edit.Length));
                result = result.Substring(0, edit.StartOffset) + edit.Replacement + result.Substring(edit.StartOffset + edit.Length);
            }

            Assert.Equal("Cơ quan cần xử lý nhanh, theo quy định ngày 05 tháng 02 năm 2026.", result);
        }

        [Fact]
        public void AppMetadata_ShouldContainVDocxAndAuthorCopyright()
        {
            Assert.Equal("V-docx", VnDocAssist.Core.Standards.AppMetadata.AppName);
            Assert.Contains("Nguyễn Hoàng Vương", VnDocAssist.Core.Standards.AppMetadata.CopyrightLine);
            Assert.Contains("Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh, tỉnh Lâm Đồng", VnDocAssist.Core.Standards.AppMetadata.CopyrightLine);
        }
    }
}
