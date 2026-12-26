using System;
using System.Collections.Generic;
using VnDocAssist.Core.Encoding;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.Core.Proofing
{
    /// <summary>
    /// Kiểm tra mức độ tuân thủ thể thức và kỹ thuật trình bày trang, font chữ, cỡ chữ, giãn dòng, bảng mã
    /// theo Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW.
    /// </summary>
    public static class FormatComplianceChecker
    {
        private const double MarginToleranceMm = 1.0;
        private const double PageSizeToleranceMm = 2.5;

        public static List<ProofingIssue> CheckDocument(
            DocumentSnapshot snapshot,
            DocumentStandard standard,
            PrintDuplexMode duplexMode = PrintDuplexMode.SingleSided)
        {
            var issues = new List<ProofingIssue>();
            if (snapshot == null)
            {
                return issues;
            }

            FormatProfile profile = FormatProfiles.Get(standard);

            // 1. Kiểm tra khổ giấy & lề trang
            if (snapshot.PageSetup != null)
            {
                CheckPageSetup(snapshot.PageSetup, profile, duplexMode, issues);
            }

            // 2. Kiểm tra đánh số trang (bắt buộc từ 2 trang trở lên, căn giữa lề trên, không hiển thị trang 1)
            if (snapshot.PageCount >= 2)
            {
                if (!snapshot.HasPageNumbersInHeader)
                {
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "FMT_PAGE_NUMBER_MISSING",
                        Category = IssueCategory.DocumentStandardRule,
                        Severity = IssueSeverity.Error,
                        ParagraphIndex = 0,
                        Message = $"Văn bản có {snapshot.PageCount} trang nhưng chưa đánh số trang ở giữa lề trên (Header).",
                        StandardReference = profile.LegalReference,
                        CanAutoFix = false
                    });
                }
                else
                {
                    if (!snapshot.IsPageNumberCentered)
                    {
                        issues.Add(new ProofingIssue
                        {
                            RuleId = "FMT_PAGE_NUMBER_ALIGNMENT",
                            Category = IssueCategory.DocumentStandardRule,
                            Severity = IssueSeverity.Error,
                            ParagraphIndex = 0,
                            Message = "Số thứ tự trang trong Header chưa nằm căn giữa theo quy định. Bấm 'Đánh số trang chuẩn' để căn giữa lại.",
                            StandardReference = profile.LegalReference,
                            CanAutoFix = false
                        });
                    }

                    if (snapshot.PageSetup != null && !snapshot.PageSetup.DifferentFirstPageHeaderFooter)
                    {
                        issues.Add(new ProofingIssue
                        {
                            RuleId = "FMT_PAGE_NUMBER_FIRST_PAGE",
                            Category = IssueCategory.DocumentStandardRule,
                            Severity = IssueSeverity.Warning,
                            ParagraphIndex = 0,
                            Message = "Chưa bật 'Different First Page' để ẩn số trang ở trang thứ nhất.",
                            StandardReference = profile.LegalReference,
                            CanAutoFix = false
                        });
                    }
                }
            }

            // 3. Kiểm tra từng đoạn: bảng mã, font, cỡ chữ, giãn dòng, đoạn trống dư thừa
            int consecutiveEmpty = 0;
            foreach (ParagraphSnapshot p in snapshot.Paragraphs)
            {
                if (string.IsNullOrWhiteSpace(p.Text))
                {
                    if (!p.IsInTable)
                    {
                        consecutiveEmpty++;
                        if (consecutiveEmpty == 2)
                        {
                            issues.Add(new ProofingIssue
                            {
                                RuleId = "FMT_CONSECUTIVE_EMPTY_LINES",
                                Category = IssueCategory.FormattingAndLayout,
                                Severity = IssueSeverity.Warning,
                                ParagraphIndex = p.Index,
                                OriginalText = "(Dòng trống liên tiếp)",
                                Message = "Có nhiều dòng trống (Enter) liên tiếp. Nên dùng khoảng cách đoạn (Spacing Before/After) thay vì nhấn Enter nhiều lần.",
                                StandardReference = profile.LegalReference,
                                CanAutoFix = false
                            });
                        }
                    }
                    continue;
                }

                consecutiveEmpty = 0;

                // Kiểm tra bảng mã cũ TCVN3 / VNI
                var legacyEnc = VietnameseEncodingConverter.DetectByFontName(p.FontName);
                if (legacyEnc != LegacyVietnameseEncoding.Unicode)
                {
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "ENC_LEGACY_FONT",
                        Category = IssueCategory.Encoding,
                        Severity = IssueSeverity.Error,
                        ParagraphIndex = p.Index,
                        StartOffset = 0,
                        Length = Math.Min(p.Text.Length, 40),
                        OriginalText = p.Text.Substring(0, Math.Min(p.Text.Length, 40)),
                        Message = $"Đoạn đang sử dụng font bảng mã cũ '{p.FontName}' ({legacyEnc}). Quy định bắt buộc dùng bảng mã Unicode (TCVN 6909:2001), font Times New Roman.",
                        StandardReference = profile.LegalReference,
                        CanAutoFix = false
                    });
                    continue;
                }

                // Kiểm tra phông chữ Times New Roman
                if (!string.IsNullOrWhiteSpace(p.FontName) &&
                    !string.Equals(p.FontName.Trim(), profile.FontFamily, StringComparison.OrdinalIgnoreCase))
                {
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "FMT_FONT_FAMILY",
                        Category = IssueCategory.FormattingAndLayout,
                        Severity = IssueSeverity.Error,
                        ParagraphIndex = p.Index,
                        StartOffset = 0,
                        Length = Math.Min(p.Text.Length, 40),
                        OriginalText = p.Text.Substring(0, Math.Min(p.Text.Length, 40)),
                        Message = $"Phông chữ hiện tại là '{p.FontName}', không đúng quy định bắt buộc '{profile.FontFamily}'.",
                        StandardReference = profile.LegalReference,
                        CanAutoFix = false
                    });
                }

                // Bỏ qua kiểm tra cỡ chữ nội dung & giãn dòng đối với bảng tiêu đề / bảng chữ ký đầu cuối
                if (p.IsInTable)
                {
                    continue;
                }

                // Kiểm tra cỡ chữ đoạn nội dung (bỏ qua dòng ngắn tiêu đề/tên loại hoặc dòng rất ngắn)
                bool looksLikeBodyParagraph = p.Text.Length >= 40 && !p.IsBold && p.Alignment != 1;
                if (looksLikeBodyParagraph && p.FontSizePt > 0)
                {
                    if (p.FontSizePt < profile.BodyFontSizeMinPt - 0.1 || p.FontSizePt > profile.BodyFontSizeMaxPt + 0.1)
                    {
                        issues.Add(new ProofingIssue
                        {
                            RuleId = "FMT_BODY_FONT_SIZE",
                            Category = IssueCategory.FormattingAndLayout,
                            Severity = IssueSeverity.Error,
                            ParagraphIndex = p.Index,
                            StartOffset = 0,
                            Length = Math.Min(p.Text.Length, 40),
                            OriginalText = p.Text.Substring(0, Math.Min(p.Text.Length, 40)),
                            Message = $"Cỡ chữ nội dung hiện là {p.FontSizePt:0.#}pt, ngoài phạm vi quy định ({profile.BodyFontSizeMinPt:0.#}pt - {profile.BodyFontSizeMaxPt:0.#}pt).",
                            StandardReference = profile.LegalReference,
                            CanAutoFix = false
                        });
                    }

                    // Kiểm tra giãn dòng theo Hướng dẫn 05-HD/VPTW (Exactly 18pt - 22pt) hoặc Nghị định 30 (1.0 - 1.5 dòng)
                    if (profile.UseExactLineSpacing && p.LineSpacingPt > 0)
                    {
                        if (!p.IsLineSpacingExactly ||
                            p.LineSpacingPt < profile.ExactLineSpacingMinPt - 0.5 ||
                            p.LineSpacingPt > profile.ExactLineSpacingMaxPt + 0.5)
                        {
                            issues.Add(new ProofingIssue
                            {
                                RuleId = "FMT_HD05_LINE_SPACING",
                                Category = IssueCategory.DocumentStandardRule,
                                Severity = IssueSeverity.Warning,
                                ParagraphIndex = p.Index,
                                StartOffset = 0,
                                Length = Math.Min(p.Text.Length, 40),
                                OriginalText = p.Text.Substring(0, Math.Min(p.Text.Length, 40)),
                                Message = $"Theo Hướng dẫn 05-HD/VPTW, khoảng cách dòng nội dung phải đặt 'Exactly' từ {profile.ExactLineSpacingMinPt:0}pt đến {profile.ExactLineSpacingMaxPt:0}pt.",
                                StandardReference = profile.LegalReference,
                                CanAutoFix = false
                            });
                        }
                    }
                    else if (!profile.UseExactLineSpacing && !p.IsLineSpacingExactly && p.LineSpacingMultiple > 0)
                    {
                        if (p.LineSpacingMultiple < profile.MultipleLineSpacingMin - 0.02 ||
                            p.LineSpacingMultiple > profile.MultipleLineSpacingMax + 0.02)
                        {
                            issues.Add(new ProofingIssue
                            {
                                RuleId = "FMT_ND30_LINE_SPACING",
                                Category = IssueCategory.DocumentStandardRule,
                                Severity = IssueSeverity.Warning,
                                ParagraphIndex = p.Index,
                                StartOffset = 0,
                                Length = Math.Min(p.Text.Length, 40),
                                OriginalText = p.Text.Substring(0, Math.Min(p.Text.Length, 40)),
                                Message = $"Khoảng cách dòng hiện là {p.LineSpacingMultiple:0.##} dòng, ngoài quy định Nghị định 30/2020/NĐ-CP (từ đơn 1,0 đến 1,5 dòng).",
                                StandardReference = profile.LegalReference,
                                CanAutoFix = false
                            });
                        }
                    }

                    // Kiểm tra khoảng cách đoạn tối thiểu 6pt
                    if (p.SpaceBeforePt + p.SpaceAfterPt < profile.MinParagraphSpacingPt - 0.5)
                    {
                        issues.Add(new ProofingIssue
                        {
                            RuleId = "FMT_PARAGRAPH_SPACING",
                            Category = IssueCategory.FormattingAndLayout,
                            Severity = IssueSeverity.Info,
                            ParagraphIndex = p.Index,
                            StartOffset = 0,
                            Length = Math.Min(p.Text.Length, 40),
                            OriginalText = p.Text.Substring(0, Math.Min(p.Text.Length, 40)),
                            Message = $"Khoảng cách giữa các đoạn ({p.SpaceBeforePt + p.SpaceAfterPt:0.#}pt) nhỏ hơn mức tối thiểu {profile.MinParagraphSpacingPt:0}pt.",
                            StandardReference = profile.LegalReference,
                            CanAutoFix = false
                        });
                    }
                }
            }

            return issues;
        }

        private static void CheckPageSetup(
            PageSetupSnapshot ps,
            FormatProfile profile,
            PrintDuplexMode duplexMode,
            List<ProofingIssue> issues)
        {
            double expectedW = ps.IsLandscape ? profile.PageHeightMm : profile.PageWidthMm;
            double expectedH = ps.IsLandscape ? profile.PageWidthMm : profile.PageHeightMm;

            if (Math.Abs(ps.PageWidthMm - expectedW) > PageSizeToleranceMm ||
                Math.Abs(ps.PageHeightMm - expectedH) > PageSizeToleranceMm)
            {
                issues.Add(new ProofingIssue
                {
                    RuleId = "FMT_PAGE_SIZE_A4",
                    Category = IssueCategory.DocumentStandardRule,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = 0,
                    Message = $"Khổ giấy hiện tại ({ps.PageWidthMm:0.#}mm x {ps.PageHeightMm:0.#}mm) không phải khổ A4 (210mm x 297mm).",
                    StandardReference = profile.LegalReference,
                    CanAutoFix = false
                });
            }

            if (!ps.IsLandscape)
            {
                CheckMargin("Lề trên", ps.TopMarginMm, profile.TopMarginMinMm, profile.TopMarginMaxMm, profile, issues);
                CheckMargin("Lề dưới", ps.BottomMarginMm, profile.BottomMarginMinMm, profile.BottomMarginMaxMm, profile, issues);
                CheckMargin("Lề trái", ps.LeftMarginMm, profile.LeftMarginMinMm, profile.LeftMarginMaxMm, profile, issues);
                CheckMargin("Lề phải", ps.RightMarginMm, profile.RightMarginMinMm, profile.RightMarginMaxMm, profile, issues);

                if (profile.Standard == DocumentStandard.HuongDan05Vptw &&
                    duplexMode == PrintDuplexMode.DoubleSidedMirror &&
                    !ps.MirrorMargins)
                {
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "FMT_HD05_MIRROR_MARGINS",
                        Category = IssueCategory.DocumentStandardRule,
                        Severity = IssueSeverity.Warning,
                        ParagraphIndex = 0,
                        Message = "Chế độ in 2 mặt theo Hướng dẫn 05-HD/VPTW yêu cầu bật 'Mirror Margins' (mặt sau đảo lề trái 15mm, lề phải 30mm).",
                        StandardReference = profile.LegalReference,
                        CanAutoFix = false
                    });
                }
            }
        }

        private static void CheckMargin(
            string label,
            double actualMm,
            double minMm,
            double maxMm,
            FormatProfile profile,
            List<ProofingIssue> issues)
        {
            if (actualMm < minMm - MarginToleranceMm || actualMm > maxMm + MarginToleranceMm)
            {
                string rangeText = Math.Abs(minMm - maxMm) < 0.01
                    ? $"{minMm:0.#}mm"
                    : $"{minMm:0.#}mm - {maxMm:0.#}mm";

                issues.Add(new ProofingIssue
                {
                    RuleId = "FMT_MARGIN_" + label.ToUpperInvariant(),
                    Category = IssueCategory.DocumentStandardRule,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = 0,
                    Message = $"{label} hiện tại là {actualMm:0.#}mm, sai so với quy định ({rangeText}).",
                    StandardReference = profile.LegalReference,
                    CanAutoFix = false
                });
            }
        }
    }
}
