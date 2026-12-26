using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Proofing
{
    /// <summary>
    /// Bộ kiểm tra lỗi trình bày văn bản: dấu câu, khoảng trắng, dấu ngoặc, lặp từ,
    /// định dạng ngày tháng, số ký hiệu, chữ ký theo NĐ 30/2020/NĐ-CP và HD 05-HD/VPTW.
    /// </summary>
    public static class PresentationRuleChecker
    {
        private static readonly Regex MultipleSpacesRegex = new Regex(@"(?<!^)[ ]{2,}", RegexOptions.Compiled);
        private static readonly Regex LeadingSpacesRegex = new Regex(@"^[ ]{2,}(?=\S)", RegexOptions.Compiled);
        private static readonly Regex SpaceBeforePunctuationRegex = new Regex(@"[ ]+([,.;:!?\)])", RegexOptions.Compiled);
        private static readonly Regex SpaceAfterOpenBracketRegex = new Regex(@"([\(\[])[ ]+", RegexOptions.Compiled);
        private static readonly Regex MissingSpaceAfterPunctuationRegex = new Regex(@"([,;:!?])([^\s\d\)\]\""'”’.,;:])", RegexOptions.Compiled);
        private static readonly Regex MissingSpaceAfterPeriodRegex = new Regex(@"(?<=[\p{Ll}])\.([\p{Lu}][\p{Ll}])", RegexOptions.Compiled);
        private static readonly Regex DuplicateWordRegex = new Regex(@"\b([\p{L}]{2,})\s+\1\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DateDaySingleDigitRegex = new Regex(@"\b(ngày\s+)([1-9])(?=\s+tháng\b)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DateMonthSingleDigitRegex = new Regex(@"\b(tháng\s+)([1-2])(?=\s+năm\b)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex LowercaseAfterSentenceEndRegex = new Regex(@"(?<=[\.\!\?]\s+)([\p{Ll}])", RegexOptions.Compiled);

        // Số và ký hiệu văn bản
        private static readonly Regex Nd30MissingColonNumberRegex = new Regex(@"^\s*Số\s+(\d+|\.\.\.)\/", RegexOptions.Compiled);
        private static readonly Regex PartyExtraColonNumberRegex = new Regex(@"^\s*Số:\s*(\d+|\.\.\.)-", RegexOptions.Compiled);
        private static readonly Regex PartySingleDigitNumberRegex = new Regex(@"^\s*Số\s+([1-9])-", RegexOptions.Compiled);

        // Thẩm quyền ký
        private static readonly Regex PartyWrongTmRegex = new Regex(@"^\s*TM\.\s+", RegexOptions.Compiled);
        private static readonly Regex Nd30WrongTmRegex = new Regex(@"^\s*T/M\s+", RegexOptions.Compiled);

        public static List<ProofingIssue> CheckParagraph(ParagraphSnapshot paragraph, DocumentStandard standard)
        {
            var issues = new List<ProofingIssue>();
            if (paragraph == null || string.IsNullOrEmpty(paragraph.Text))
            {
                return issues;
            }

            string text = paragraph.Text;

            // 1. Thụt đầu dòng bằng nhiều dấu cách
            var leadingMatch = LeadingSpacesRegex.Match(text);
            if (leadingMatch.Success)
            {
                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_LEADING_SPACES",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Warning,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = leadingMatch.Index,
                    Length = leadingMatch.Length,
                    OriginalText = leadingMatch.Value,
                    SuggestedReplacement = string.Empty,
                    Message = "Dùng nhiều dấu cách để thụt đầu dòng. Nên xóa và dùng thụt lề First Line Indent chuẩn (10mm / 12,7mm).",
                    StandardReference = standard == DocumentStandard.HuongDan05Vptw ? "HD 05-HD/VPTW" : "NĐ 30/2020/NĐ-CP",
                    CanAutoFix = true
                });
            }

            // 2. Nhiều khoảng trắng liên tiếp
            foreach (Match m in MultipleSpacesRegex.Matches(text))
            {
                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_DOUBLE_SPACE",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Warning,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = " ",
                    Message = $"Có {m.Length} khoảng trắng liên tiếp.",
                    StandardReference = "Quy tắc soạn thảo văn bản",
                    CanAutoFix = true
                });
            }

            // 3. Khoảng trắng trước dấu câu
            foreach (Match m in SpaceBeforePunctuationRegex.Matches(text))
            {
                string punct = m.Groups[1].Value;
                // Cho phép dấu chấm lửng dạng "Số: .../" hoặc "ngày ... tháng"
                if (punct == "." && m.Index + m.Length < text.Length && text[m.Index + m.Length] == '.')
                {
                    continue;
                }

                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_SPACE_BEFORE",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = punct,
                    Message = $"Dư khoảng trắng trước dấu '{punct}'.",
                    StandardReference = "Quy tắc dấu câu tiếng Việt",
                    CanAutoFix = true
                });
            }

            // 4. Khoảng trắng ngay sau dấu mở ngoặc
            foreach (Match m in SpaceAfterOpenBracketRegex.Matches(text))
            {
                string bracket = m.Groups[1].Value;
                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_SPACE_AFTER_OPEN_BRACKET",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Warning,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = bracket,
                    Message = $"Dư khoảng trắng ngay sau dấu '{bracket}'.",
                    StandardReference = "Quy tắc dấu câu tiếng Việt",
                    CanAutoFix = true
                });
            }

            // 5. Thiếu khoảng trắng sau dấu câu (, ; : ! ?)
            foreach (Match m in MissingSpaceAfterPunctuationRegex.Matches(text))
            {
                // Bỏ qua URL (http://, https://) và email/giờ
                string punct = m.Groups[1].Value;
                string next = m.Groups[2].Value;
                if (punct == ":" && m.Index + 2 < text.Length && text.Substring(m.Index, 3) == "://")
                {
                    continue;
                }

                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_MISSING_SPACE_AFTER",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = punct + " " + next,
                    Message = $"Thiếu khoảng trắng sau dấu '{punct}'.",
                    StandardReference = "Quy tắc dấu câu tiếng Việt",
                    CanAutoFix = true
                });
            }

            // 6. Thiếu khoảng trắng sau dấu chấm kết thúc câu (chữ thường + '.' + chữ hoa)
            foreach (Match m in MissingSpaceAfterPeriodRegex.Matches(text))
            {
                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_MISSING_SPACE_AFTER_PERIOD",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Warning,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = ". " + m.Groups[1].Value,
                    Message = "Thiếu khoảng trắng sau dấu chấm câu.",
                    StandardReference = "Quy tắc dấu câu tiếng Việt",
                    CanAutoFix = true
                });
            }

            // 7. Lặp từ liên tiếp
            foreach (Match m in DuplicateWordRegex.Matches(text))
            {
                string singleWord = m.Groups[1].Value;
                issues.Add(new ProofingIssue
                {
                    RuleId = "TEXT_DUPLICATE_WORD",
                    Category = IssueCategory.Spelling,
                    Severity = IssueSeverity.Warning,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = singleWord,
                    Message = $"Lặp từ liên tiếp: '{m.Value}'.",
                    StandardReference = "Kiểm tra chính tả & biên tập",
                    CanAutoFix = true
                });
            }

            // 8. Kiểm tra dấu ngoặc đơn/ngoặc kép chưa đóng mở đủ cặp
            CheckUnmatchedBrackets(paragraph, issues);

            // 9. Kiểm tra định dạng ngày (1-9) và tháng (1-2) phải thêm số 0 phía trước
            foreach (Match m in DateDaySingleDigitRegex.Matches(text))
            {
                string fixedDate = $"{m.Groups[1].Value}0{m.Groups[2].Value}";
                issues.Add(new ProofingIssue
                {
                    RuleId = "STD_DATE_DAY_ZERO",
                    Category = IssueCategory.DocumentStandardRule,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = fixedDate,
                    Message = $"Ngày từ 01 đến 09 phải ghi thêm số 0 phía trước (nên viết '{fixedDate}').",
                    StandardReference = standard == DocumentStandard.HuongDan05Vptw
                        ? "Hướng dẫn 05-HD/VPTW (Mục 4, Phần II)"
                        : "Phụ lục I, Nghị định 30/2020/NĐ-CP",
                    CanAutoFix = true
                });
            }

            foreach (Match m in DateMonthSingleDigitRegex.Matches(text))
            {
                string fixedMonth = $"{m.Groups[1].Value}0{m.Groups[2].Value}";
                issues.Add(new ProofingIssue
                {
                    RuleId = "STD_DATE_MONTH_ZERO",
                    Category = IssueCategory.DocumentStandardRule,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = m.Value,
                    SuggestedReplacement = fixedMonth,
                    Message = $"Tháng 01 và tháng 02 phải ghi thêm số 0 phía trước (nên viết '{fixedMonth}').",
                    StandardReference = standard == DocumentStandard.HuongDan05Vptw
                        ? "Hướng dẫn 05-HD/VPTW (Mục 4, Phần II)"
                        : "Phụ lục I, Nghị định 30/2020/NĐ-CP",
                    CanAutoFix = true
                });
            }

            // 10. Kiểm tra định dạng Số và ký hiệu văn bản theo đúng chuẩn
            if (standard == DocumentStandard.NghiDinh30)
            {
                var mNd30 = Nd30MissingColonNumberRegex.Match(text);
                if (mNd30.Success)
                {
                    string fixedNum = mNd30.Value.Replace("Số ", "Số: ");
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "STD_ND30_NUMBER_COLON",
                        Category = IssueCategory.DocumentStandardRule,
                        Severity = IssueSeverity.Error,
                        ParagraphIndex = paragraph.Index,
                        StartOffset = mNd30.Index,
                        Length = mNd30.Length,
                        OriginalText = mNd30.Value,
                        SuggestedReplacement = fixedNum,
                        Message = "Theo Nghị định 30/2020/NĐ-CP, sau chữ 'Số' phải có dấu hai chấm (':').",
                        StandardReference = "Phụ lục I, Nghị định 30/2020/NĐ-CP",
                        CanAutoFix = true
                    });
                }

                var mTmNd30 = Nd30WrongTmRegex.Match(text);
                if (mTmNd30.Success)
                {
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "STD_ND30_SIGNER_TM",
                        Category = IssueCategory.DocumentStandardRule,
                        Severity = IssueSeverity.Warning,
                        ParagraphIndex = paragraph.Index,
                        StartOffset = mTmNd30.Index,
                        Length = mTmNd30.Length,
                        OriginalText = mTmNd30.Value,
                        SuggestedReplacement = "TM. ",
                        Message = "Trong văn bản hành chính Nhà nước (NĐ 30), ký thay mặt viết 'TM.' thay vì 'T/M'.",
                        StandardReference = "Phụ lục I, Nghị định 30/2020/NĐ-CP",
                        CanAutoFix = true
                    });
                }
            }
            else if (standard == DocumentStandard.HuongDan05Vptw)
            {
                var mPartyColon = PartyExtraColonNumberRegex.Match(text);
                if (mPartyColon.Success)
                {
                    string fixedNum = mPartyColon.Value.Replace("Số:", "Số");
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "STD_HD05_NUMBER_NO_COLON",
                        Category = IssueCategory.DocumentStandardRule,
                        Severity = IssueSeverity.Error,
                        ParagraphIndex = paragraph.Index,
                        StartOffset = mPartyColon.Index,
                        Length = mPartyColon.Length,
                        OriginalText = mPartyColon.Value,
                        SuggestedReplacement = fixedNum,
                        Message = "Theo Hướng dẫn 05-HD/VPTW, văn bản của Đảng KHÔNG dùng dấu hai chấm sau chữ 'Số' (ví dụ: Số 05-HD/VPTW).",
                        StandardReference = "Hướng dẫn 05-HD/VPTW (Mục 3, Phần II)",
                        CanAutoFix = true
                    });
                }

                var mPartyDigit = PartySingleDigitNumberRegex.Match(text);
                if (mPartyDigit.Success)
                {
                    string digit = mPartyDigit.Groups[1].Value;
                    string fixedNum = mPartyDigit.Value.Replace($" {digit}-", $" 0{digit}-");
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "STD_HD05_NUMBER_ZERO",
                        Category = IssueCategory.DocumentStandardRule,
                        Severity = IssueSeverity.Error,
                        ParagraphIndex = paragraph.Index,
                        StartOffset = mPartyDigit.Index,
                        Length = mPartyDigit.Length,
                        OriginalText = mPartyDigit.Value,
                        SuggestedReplacement = fixedNum,
                        Message = $"Theo Hướng dẫn 05-HD/VPTW, số văn bản nhỏ hơn 10 phải ghi số 0 phía trước ('{fixedNum}').",
                        StandardReference = "Hướng dẫn 05-HD/VPTW (Mục 3, Phần II)",
                        CanAutoFix = true
                    });
                }

                var mTmParty = PartyWrongTmRegex.Match(text);
                if (mTmParty.Success)
                {
                    issues.Add(new ProofingIssue
                    {
                        RuleId = "STD_HD05_SIGNER_TM",
                        Category = IssueCategory.DocumentStandardRule,
                        Severity = IssueSeverity.Warning,
                        ParagraphIndex = paragraph.Index,
                        StartOffset = mTmParty.Index,
                        Length = mTmParty.Length,
                        OriginalText = mTmParty.Value,
                        SuggestedReplacement = "T/M ",
                        Message = "Trong văn bản của Đảng (Hướng dẫn 05-HD/VPTW), ký thay mặt viết 'T/M' thay vì 'TM.'.",
                        StandardReference = "Hướng dẫn 05-HD/VPTW (Phụ lục 2)",
                        CanAutoFix = true
                    });
                }
            }

            // 11. Không viết hoa sau dấu kết thúc câu (. ! ?)
            foreach (Match m in LowercaseAfterSentenceEndRegex.Matches(text))
            {
                // Bỏ qua các trường hợp viết tắt như "TP. hồ", "v.v.", "tr. 12"
                if (m.Index >= 3)
                {
                    string before = text.Substring(Math.Max(0, m.Index - 5), Math.Min(5, m.Index));
                    if (before.IndexOf("v.v.", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        before.IndexOf("tr.", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        before.IndexOf("Stt.", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        continue;
                    }
                }

                string ch = m.Groups[1].Value;
                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_CAPITALIZE_SENTENCE",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Warning,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = 1,
                    OriginalText = ch,
                    SuggestedReplacement = ch.ToUpperInvariant(),
                    Message = $"Chữ đầu câu sau dấu kết thúc câu nên viết hoa ('{ch.ToUpperInvariant()}').",
                    StandardReference = "Quy tắc chính tả tiếng Việt",
                    CanAutoFix = false
                });
            }

            return issues;
        }

        private static void CheckUnmatchedBrackets(ParagraphSnapshot paragraph, List<ProofingIssue> issues)
        {
            string text = paragraph.Text;
            int parenBalance = 0;
            int lastOpenParen = -1;
            int straightQuoteCount = 0;
            int curlyQuoteBalance = 0;

            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '(')
                {
                    // Bỏ qua danh mục điểm kiểu "a)", "b)" không có '('
                    parenBalance++;
                    lastOpenParen = i;
                }
                else if (ch == ')')
                {
                    // Nếu là đánh mục đầu dòng dạng "a)" hoặc "1)" thì bỏ qua
                    if (parenBalance == 0 && i <= 3)
                    {
                        continue;
                    }
                    parenBalance--;
                    if (parenBalance < 0)
                    {
                        issues.Add(new ProofingIssue
                        {
                            RuleId = "PUNC_UNMATCHED_PAREN",
                            Category = IssueCategory.PunctuationAndSpacing,
                            Severity = IssueSeverity.Error,
                            ParagraphIndex = paragraph.Index,
                            StartOffset = i,
                            Length = 1,
                            OriginalText = ")",
                            Message = "Dư dấu đóng ngoặc đơn ')' không có dấu mở tương ứng.",
                            StandardReference = "Quy tắc dấu câu",
                            CanAutoFix = false
                        });
                        parenBalance = 0;
                    }
                }
                else if (ch == '"')
                {
                    straightQuoteCount++;
                }
                else if (ch == '“')
                {
                    curlyQuoteBalance++;
                }
                else if (ch == '”')
                {
                    curlyQuoteBalance--;
                }
            }

            if (parenBalance > 0 && lastOpenParen >= 0)
            {
                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_UNMATCHED_PAREN",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = lastOpenParen,
                    Length = 1,
                    OriginalText = "(",
                    Message = "Thiếu dấu đóng ngoặc đơn ')' tương ứng.",
                    StandardReference = "Quy tắc dấu câu",
                    CanAutoFix = false
                });
            }

            if (straightQuoteCount % 2 != 0 || curlyQuoteBalance != 0)
            {
                issues.Add(new ProofingIssue
                {
                    RuleId = "PUNC_UNMATCHED_QUOTE",
                    Category = IssueCategory.PunctuationAndSpacing,
                    Severity = IssueSeverity.Warning,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = 0,
                    Length = Math.Min(text.Length, 30),
                    OriginalText = text.Substring(0, Math.Min(text.Length, 30)),
                    Message = "Số lượng dấu ngoặc kép đóng/mở trong đoạn không cân bằng.",
                    StandardReference = "Quy tắc dấu câu",
                    CanAutoFix = false
                });
            }
        }

        /// <summary>
        /// Sửa tự động an toàn các lỗi dấu câu, khoảng trắng, ngày tháng và số ký hiệu trong một đoạn văn bản.
        /// </summary>
        public static string AutoFixText(string text, DocumentStandard standard)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }

            string result = text;
            result = LeadingSpacesRegex.Replace(result, string.Empty);
            result = MultipleSpacesRegex.Replace(result, " ");
            result = SpaceBeforePunctuationRegex.Replace(result, m =>
            {
                // Bảo vệ dấu "..."
                if (m.Groups[1].Value == "." && m.Index + m.Length < result.Length && result[m.Index + m.Length] == '.')
                {
                    return m.Value;
                }
                return m.Groups[1].Value;
            });
            result = SpaceAfterOpenBracketRegex.Replace(result, "$1");
            result = MissingSpaceAfterPunctuationRegex.Replace(result, m =>
            {
                if (m.Groups[1].Value == ":" && m.Index + 2 < result.Length && result.Substring(m.Index, 3) == "://")
                {
                    return m.Value;
                }
                return m.Groups[1].Value + " " + m.Groups[2].Value;
            });
            result = MissingSpaceAfterPeriodRegex.Replace(result, ". $1");
            result = DuplicateWordRegex.Replace(result, "$1");
            result = DateDaySingleDigitRegex.Replace(result, "${1}0${2}");
            result = DateMonthSingleDigitRegex.Replace(result, "${1}0${2}");

            if (standard == DocumentStandard.NghiDinh30)
            {
                result = Nd30MissingColonNumberRegex.Replace(result, m => m.Value.Replace("Số ", "Số: "));
                result = Nd30WrongTmRegex.Replace(result, "TM. ");
            }
            else if (standard == DocumentStandard.HuongDan05Vptw)
            {
                result = PartyExtraColonNumberRegex.Replace(result, m => m.Value.Replace("Số:", "Số"));
                result = PartySingleDigitNumberRegex.Replace(result, m => m.Value.Replace($" {m.Groups[1].Value}-", $" 0{m.Groups[1].Value}-"));
                result = PartyWrongTmRegex.Replace(result, "T/M ");
            }

            return result;
        }
    }
}
