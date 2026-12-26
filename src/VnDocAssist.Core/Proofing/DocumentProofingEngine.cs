using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using VnDocAssist.Core.Encoding;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Proofing
{
    /// <summary>
    /// Một phép sửa cục bộ an toàn cho đúng một đoạn con trong đoạn văn bản (tránh ghi đè cả đoạn làm mất định dạng/hình/field).
    /// </summary>
    public sealed class SafeTextEdit
    {
        public int StartOffset { get; set; }
        public int Length { get; set; }
        public string OriginalText { get; set; }
        public string Replacement { get; set; }
    }

    /// <summary>
    /// Bộ máy soát lỗi toàn diện (100% offline): kết hợp kiểm tra thể thức, lỗi trình bày,
    /// lỗi cụm từ chính tả phổ biến, cấu tạo âm tiết tiếng Việt và tính nhất quán quy tắc dấu thanh.
    /// Đã tối ưu Regex biên dịch sẵn để xử lý nhanh và nhẹ trên tài liệu dài.
    /// </summary>
    public sealed class DocumentProofingEngine
    {
        private static readonly Regex WordTokenRegex = new Regex(@"\b[\p{L}]+\b", RegexOptions.Compiled);
        private static readonly Regex UrlOrEmailRegex = new Regex(@"(https?://\S+|www\.\S+|\S+@\S+\.\S+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // Gộp toàn bộ cụm từ sai phổ biến vào 1 Regex biên dịch lười (Lazy) duy nhất -> quét 1 lượt O(N) thay vì lặp qua từng cụm từ
        private static readonly Lazy<Regex> CombinedCommonPhraseRegex = new Lazy<Regex>(() =>
        {
            var keys = VietnameseSpellDictionary.CommonPhraseMistakes
                .Where(kv => !string.Equals(kv.Key, kv.Value.Correct, StringComparison.OrdinalIgnoreCase))
                .Select(kv => kv.Key)
                .OrderByDescending(k => k.Length)
                .Select(Regex.Escape);

            string pattern = $@"(?<!\p{{L}})({string.Join("|", keys)})(?!\p{{L}})";
            return new Regex(pattern, RegexOptions.IgnoreCase | RegexOptions.Compiled);
        });

        public List<ProofingIssue> Analyze(
            DocumentSnapshot snapshot,
            DocumentStandard standard,
            AgencySettings settings = null,
            ProofingMode mode = ProofingMode.All)
        {
            var allIssues = new List<ProofingIssue>();
            if (snapshot == null)
            {
                return allIssues;
            }

            settings = settings ?? new AgencySettings();

            bool runSpelling = mode == ProofingMode.All || mode == ProofingMode.SpellingOnly;
            bool runPresentation = mode == ProofingMode.All || mode == ProofingMode.PresentationAndFormatOnly;

            // 1. Kiểm tra thể thức & trình bày cấp tài liệu và đoạn
            if (runPresentation)
            {
                allIssues.AddRange(FormatComplianceChecker.CheckDocument(snapshot, standard, settings.DefaultDuplexMode));
            }

            var oldStyleToneHits = new List<(int ParagraphIndex, int Offset, int Length, string Word)>();
            var newStyleToneHits = new List<(int ParagraphIndex, int Offset, int Length, string Word)>();
            var paragraphPhraseSpans = new List<(int Start, int End)>();

            // 2. Kiểm tra từng đoạn văn bản
            foreach (ParagraphSnapshot p in snapshot.Paragraphs)
            {
                if (string.IsNullOrWhiteSpace(p.Text))
                {
                    continue;
                }

                // Nếu đoạn đang dùng bảng mã cũ TCVN3/VNI thì bỏ qua soát chính tả Unicode cho đoạn đó
                if (VietnameseEncodingConverter.DetectByFontName(p.FontName) != LegacyVietnameseEncoding.Unicode)
                {
                    continue;
                }

                // 2a. Lỗi trình bày, dấu câu, khoảng trắng, ngày tháng, số ký hiệu
                if (runPresentation)
                {
                    var presIssues = PresentationRuleChecker.CheckParagraph(p, standard);
                    foreach (ProofingIssue pi in presIssues)
                    {
                        if (string.IsNullOrEmpty(pi.ContextSnippet) && pi.Length > 0)
                        {
                            pi.ContextSnippet = BuildContextSnippet(p.Text, pi.StartOffset, pi.Length);
                        }
                        allIssues.Add(pi);
                    }
                }

                // 2b & 2c. Lỗi chính tả tiếng Việt (cụm từ phổ biến + âm tiết + dấu thanh)
                if (runSpelling)
                {
                    paragraphPhraseSpans.Clear();
                    CheckCommonPhrases(p, allIssues, paragraphPhraseSpans);
                    CheckVietnameseWords(p, settings, allIssues, paragraphPhraseSpans, oldStyleToneHits, newStyleToneHits);
                }
            }

            // 3. Nếu người dùng chọn chế độ TonePlacementStyle.ConsistentOnly mà văn bản trộn cả 2 kiểu (hòa và hoà)
            if (runSpelling &&
                settings.ToneStyle == TonePlacementStyle.ConsistentOnly &&
                oldStyleToneHits.Count > 0 && newStyleToneHits.Count > 0)
            {
                var minority = oldStyleToneHits.Count <= newStyleToneHits.Count ? oldStyleToneHits : newStyleToneHits;
                string majorityLabel = oldStyleToneHits.Count <= newStyleToneHits.Count ? "kiểu mới (hoà, uý)" : "kiểu cũ (hòa, úy)";
                foreach (var hit in minority)
                {
                    allIssues.Add(new ProofingIssue
                    {
                        RuleId = "SPELL_TONE_CONSISTENCY",
                        Category = IssueCategory.Spelling,
                        Severity = IssueSeverity.Info,
                        ParagraphIndex = hit.ParagraphIndex,
                        StartOffset = hit.Offset,
                        Length = hit.Length,
                        OriginalText = hit.Word,
                        Message = $"Văn bản đang trộn lẫn hai kiểu đặt dấu thanh. Phần lớn văn bản dùng {majorityLabel}, riêng từ '{hit.Word}' dùng kiểu còn lại.",
                        StandardReference = "Thống nhất chính tả trong cùng văn bản",
                        CanAutoFix = false
                    });
                }
            }

            return allIssues
                .OrderBy(i => i.ParagraphIndex)
                .ThenBy(i => i.StartOffset)
                .ToList();
        }

        private static void CheckCommonPhrases(
            ParagraphSnapshot paragraph,
            List<ProofingIssue> issues,
            List<(int Start, int End)> coveredSpans)
        {
            string text = paragraph.Text;
            foreach (Match m in CombinedCommonPhraseRegex.Value.Matches(text))
            {
                string key = m.Value.ToLowerInvariant();
                if (!VietnameseSpellDictionary.CommonPhraseMistakes.TryGetValue(key, out var entry))
                {
                    continue;
                }

                string originalSlice = m.Value;
                string suggested = VietnameseSyllableValidator.PreserveCasing(originalSlice, entry.Correct);
                coveredSpans.Add((m.Index, m.Index + m.Length));

                issues.Add(new ProofingIssue
                {
                    RuleId = "SPELL_COMMON_PHRASE",
                    Category = IssueCategory.Spelling,
                    Severity = IssueSeverity.Error,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = originalSlice,
                    ContextSnippet = BuildContextSnippet(text, m.Index, m.Length),
                    SuggestedReplacement = suggested,
                    Suggestions = new List<string> { suggested },
                    Message = $"Lỗi chính tả phổ biến: '{originalSlice}' → '{suggested}'. {entry.Explanation}",
                    StandardReference = "Chuẩn chính tả văn bản hành chính & Đảng",
                    CanAutoFix = true
                });
            }
        }

        private static void CheckVietnameseWords(
            ParagraphSnapshot paragraph,
            AgencySettings settings,
            List<ProofingIssue> issues,
            List<(int Start, int End)> coveredPhraseSpans,
            List<(int, int, int, string)> oldStyleToneHits,
            List<(int, int, int, string)> newStyleToneHits)
        {
            string text = paragraph.Text;

            // Chỉ chạy Regex URL/Email nếu đoạn thực sự có dấu hiệu chứa link/email (tăng tốc rõ rệt)
            List<(int Start, int End)> excludedRanges = null;
            if (text.IndexOf('@') >= 0 || text.IndexOf("://", StringComparison.Ordinal) >= 0 || text.IndexOf("www.", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                excludedRanges = new List<(int Start, int End)>();
                foreach (Match u in UrlOrEmailRegex.Matches(text))
                {
                    excludedRanges.Add((u.Index, u.Index + u.Length));
                }
            }

            MatchCollection matches = WordTokenRegex.Matches(text);
            for (int mi = 0; mi < matches.Count; mi++)
            {
                Match m = matches[mi];
                if (excludedRanges != null && IsInsideRanges(m.Index, m.Length, excludedRanges))
                {
                    continue;
                }

                if (coveredPhraseSpans.Count > 0 && IsInsideRanges(m.Index, m.Length, coveredPhraseSpans))
                {
                    continue;
                }

                string word = m.Value;
                if (word.Length <= 1)
                {
                    continue;
                }

                if (VietnameseSpellDictionary.IsIgnoredTerm(word, settings.CustomDictionary))
                {
                    continue;
                }

                var result = VietnameseSyllableValidator.Validate(word, settings.ToneStyle);

                if (result.IsValid)
                {
                    if (result.DetectedToneStyle == TonePlacementStyle.OldStyle)
                    {
                        oldStyleToneHits.Add((paragraph.Index, m.Index, m.Length, word));
                    }
                    else if (result.DetectedToneStyle == TonePlacementStyle.NewStyle)
                    {
                        newStyleToneHits.Add((paragraph.Index, m.Index, m.Length, word));
                    }
                    continue;
                }

                string suggestion = result.SuggestedFix;
                if (string.IsNullOrEmpty(suggestion) &&
                    VietnameseSpellDictionary.CommonSingleWordFixes.TryGetValue(word, out string dictFix))
                {
                    suggestion = VietnameseSyllableValidator.PreserveCasing(word, dictFix);
                }

                if (string.IsNullOrEmpty(suggestion))
                {
                    string prevWord = mi > 0 ? matches[mi - 1].Value : string.Empty;
                    string nextWord = mi + 1 < matches.Count ? matches[mi + 1].Value : string.Empty;
                    string ctxFix = TrySuggestByContextAndStopCoda(word, prevWord, nextWord);
                    if (!string.IsNullOrEmpty(ctxFix))
                    {
                        suggestion = VietnameseSyllableValidator.PreserveCasing(word, ctxFix);
                    }
                }

                var issue = new ProofingIssue
                {
                    RuleId = result.IsTonePlacementIssue ? "SPELL_TONE_STYLE" : "SPELL_INVALID_SYLLABLE",
                    Category = IssueCategory.Spelling,
                    Severity = result.IsTonePlacementIssue ? IssueSeverity.Warning : IssueSeverity.Error,
                    ParagraphIndex = paragraph.Index,
                    StartOffset = m.Index,
                    Length = m.Length,
                    OriginalText = word,
                    ContextSnippet = BuildContextSnippet(text, m.Index, m.Length),
                    SuggestedReplacement = suggestion,
                    Message = result.Reason,
                    StandardReference = "Cấu tạo âm tiết & chính tả tiếng Việt",
                    CanAutoFix = !string.IsNullOrEmpty(suggestion)
                };

                if (!string.IsNullOrEmpty(suggestion))
                {
                    issue.Suggestions.Add(suggestion);
                }

                issues.Add(issue);
            }
        }

        private static readonly Dictionary<string, string> ContextualPairWordFixes =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                // (prev|wrong) hoặc (wrong|next)
                { "quyet|định", "quyết" },
                { "nghị|quyet", "quyết" },
                { "thưc|hiện", "thực" },
                { "thuc|hiện", "thực" },
                { "kêt|quả", "kết" },
                { "kêt|luận", "kết" },
                { "kêt|thúc", "kết" },
                { "lâp|kế", "lập" },
                { "lâp|biên", "lập" },
                { "lâp|hồ", "lập" },
                { "thành|lâp", "lập" },
                { "độc|lâp", "lập" },
                { "hoăc|các", "hoặc" },
                { "câp|ủy", "cấp" },
                { "câp|trên", "cấp" },
                { "tâp|thể", "tập" },
                { "hơp|tác", "hợp" },
                { "phối|hơp", "hợp" },
                { "tổng|hơp", "hợp" },
                { "chưc|vụ", "chức" },
                { "tổ|chưc", "chức" },
                { "khăc|phục", "khắc" },
                { "khắc|phuc", "phục" },
                { "trưc|thuộc", "trực" },
                { "trưc|tiếp", "trực" },
                { "tiêp|tục", "tiếp" },
                { "muc|đích", "mục" },
                { "mục|đich", "đích" },
                { "phap|luật", "pháp" },
                { "pháp|luât", "luật" },
                { "trach|nhiệm", "trách" },
                { "kế|hoach", "hoạch" },
                { "giám|sat", "sát" },
                { "chủ|tich", "tịch" },
                { "đồng|chi", "chí" },
                { "báo|cao", "cáo" },
                { "nhât|trí", "nhất" },
                { "thống|nhât", "nhất" },
                { "chât|lượng", "chất" },
                { "xuât|sắc", "xuất" },
                { "đê|xuât", "xuất" },
                { "đề|xuât", "xuất" }
            };

        private static readonly Dictionary<string, string> CommonStopCodaAndTelexFixes =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "quyet", "quyết" },
                { "quyeets", "quyết" },
                { "hoac", "hoặc" },
                { "hoăc", "hoặc" },
                { "thưc", "thực" },
                { "thuwcj", "thực" },
                { "lâp", "lập" },
                { "kêt", "kết" },
                { "keets", "kết" },
                { "truwong", "trương" },
                { "truwowng", "trương" },
                { "nghij", "nghị" },
                { "hieenj", "hiện" },
                { "câp", "cấp" },
                { "tâp", "tập" },
                { "hơp", "hợp" },
                { "chưc", "chức" },
                { "trưc", "trực" },
                { "tiêp", "tiếp" },
                { "khăc", "khắc" },
                { "nhât", "nhất" },
                { "chât", "chất" },
                { "luât", "luật" },
                { "xuât", "xuất" },
                { "môt", "một" },
                { "tôt", "tốt" },
                { "viêt", "viết" },
                { "biêt", "biết" },
                { "đôc", "độc" },
                { "phap", "pháp" },
                { "hoach", "hoạch" },
                { "trach", "trách" }
            };

        private static string TrySuggestByContextAndStopCoda(string wrongWord, string prevWord, string nextWord)
        {
            if (string.IsNullOrWhiteSpace(wrongWord))
            {
                return null;
            }

            if (!string.IsNullOrWhiteSpace(nextWord) &&
                ContextualPairWordFixes.TryGetValue(wrongWord + "|" + nextWord, out string nextHit))
            {
                return nextHit;
            }

            if (!string.IsNullOrWhiteSpace(prevWord) &&
                ContextualPairWordFixes.TryGetValue(prevWord + "|" + wrongWord, out string prevHit))
            {
                return prevHit;
            }

            if (CommonStopCodaAndTelexFixes.TryGetValue(wrongWord, out string singleHit))
            {
                return singleHit;
            }

            return null;
        }

        private static string BuildContextSnippet(string text, int startOffset, int length)
        {
            if (string.IsNullOrEmpty(text) || startOffset < 0 || startOffset >= text.Length)
            {
                return string.Empty;
            }

            int safeLen = Math.Max(0, Math.Min(length, text.Length - startOffset));
            int left = Math.Max(0, startOffset - 28);
            int right = Math.Min(text.Length, startOffset + safeLen + 28);

            // Cắt gọn ở biên khoảng trắng nếu có thể
            if (left > 0)
            {
                int sp = text.IndexOf(' ', left);
                if (sp > left && sp < startOffset) left = sp + 1;
            }
            if (right < text.Length)
            {
                int sp = text.LastIndexOf(' ', right);
                if (sp > startOffset + safeLen) right = sp;
            }

            string before = text.Substring(left, startOffset - left);
            string target = text.Substring(startOffset, safeLen);
            string after = text.Substring(startOffset + safeLen, right - (startOffset + safeLen));

            return (left > 0 ? "..." : string.Empty) +
                   before + "【" + target + "】" + after +
                   (right < text.Length ? "..." : string.Empty);
        }

        private static bool IsInsideRanges(int index, int length, List<(int Start, int End)> ranges)
        {
            int end = index + length;
            for (int i = 0; i < ranges.Count; i++)
            {
                var r = ranges[i];
                if (index >= r.Start && end <= r.End)
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Trả về danh sách các phép thay thế cục bộ, không chồng lấn, sắp xếp từ cuối đoạn lên đầu đoạn
        /// để sửa trực tiếp trên Word Range mà tuyệt đối không làm mất định dạng, hình ảnh, liên kết hay văn bản xung quanh.
        /// </summary>
        public List<SafeTextEdit> FindSafeAutoFixEditsForParagraph(
            string text,
            DocumentStandard standard,
            ProofingMode mode = ProofingMode.All)
        {
            var edits = new List<SafeTextEdit>();
            if (string.IsNullOrEmpty(text))
            {
                return edits;
            }

            var rawCandidates = new List<SafeTextEdit>();
            bool fixPresentation = mode == ProofingMode.All || mode == ProofingMode.PresentationAndFormatOnly;
            bool fixSpelling = mode == ProofingMode.All || mode == ProofingMode.SpellingOnly;

            if (fixPresentation)
            {
                var para = new ParagraphSnapshot { Index = 1, Text = text };
                foreach (ProofingIssue issue in PresentationRuleChecker.CheckParagraph(para, standard))
                {
                    if (!issue.CanAutoFix || issue.SuggestedReplacement == null || issue.Length <= 0)
                    {
                        continue;
                    }

                    // Không bao giờ thay bằng chuỗi rỗng trừ lỗi xóa khoảng trắng đầu dòng
                    if (issue.SuggestedReplacement.Length == 0 && issue.RuleId != "PUNC_LEADING_SPACES")
                    {
                        continue;
                    }

                    if (!string.Equals(issue.OriginalText, issue.SuggestedReplacement, StringComparison.Ordinal))
                    {
                        rawCandidates.Add(new SafeTextEdit
                        {
                            StartOffset = issue.StartOffset,
                            Length = issue.Length,
                            OriginalText = issue.OriginalText,
                            Replacement = issue.SuggestedReplacement
                        });
                    }
                }
            }

            if (fixSpelling)
            {
                var phraseSpans = new List<(int Start, int End)>();
                foreach (Match m in CombinedCommonPhraseRegex.Value.Matches(text))
                {
                    string key = m.Value.ToLowerInvariant();
                    if (VietnameseSpellDictionary.CommonPhraseMistakes.TryGetValue(key, out var entry))
                    {
                        string replacement = VietnameseSyllableValidator.PreserveCasing(m.Value, entry.Correct);
                        if (!string.IsNullOrEmpty(replacement) && !string.Equals(m.Value, replacement, StringComparison.Ordinal))
                        {
                            phraseSpans.Add((m.Index, m.Index + m.Length));
                            rawCandidates.Add(new SafeTextEdit
                            {
                                StartOffset = m.Index,
                                Length = m.Length,
                                OriginalText = m.Value,
                                Replacement = replacement
                            });
                        }
                    }
                }

                foreach (Match m in WordTokenRegex.Matches(text))
                {
                    if (phraseSpans.Count > 0 && IsInsideRanges(m.Index, m.Length, phraseSpans))
                    {
                        continue;
                    }

                    if (VietnameseSpellDictionary.CommonSingleWordFixes.TryGetValue(m.Value, out string fix) &&
                        !string.IsNullOrEmpty(fix) &&
                        !string.Equals(m.Value, fix, StringComparison.OrdinalIgnoreCase))
                    {
                        string replacement = VietnameseSyllableValidator.PreserveCasing(m.Value, fix);
                        rawCandidates.Add(new SafeTextEdit
                        {
                            StartOffset = m.Index,
                            Length = m.Length,
                            OriginalText = m.Value,
                            Replacement = replacement
                        });
                    }
                }
            }

            if (rawCandidates.Count == 0)
            {
                return edits;
            }

            // Loại bỏ các vùng chồng lấn (ưu tiên vùng bắt đầu trước & dài hơn), sau đó sắp xếp giảm dần theo StartOffset
            rawCandidates.Sort((a, b) =>
            {
                int cmp = a.StartOffset.CompareTo(b.StartOffset);
                return cmp != 0 ? cmp : b.Length.CompareTo(a.Length);
            });

            int lastEnd = -1;
            foreach (SafeTextEdit c in rawCandidates)
            {
                if (c.StartOffset >= lastEnd)
                {
                    edits.Add(c);
                    lastEnd = c.StartOffset + c.Length;
                }
            }

            edits.Sort((a, b) => b.StartOffset.CompareTo(a.StartOffset));
            return edits;
        }

        /// <summary>
        /// Tự động sửa an toàn cho một đoạn văn bản theo chế độ chọn (trình bày/dấu câu, chính tả phổ biến, hoặc cả hai).
        /// </summary>
        public string AutoFixParagraph(
            string text,
            DocumentStandard standard,
            AgencySettings settings = null,
            ProofingMode mode = ProofingMode.All)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }

            bool fixPresentation = mode == ProofingMode.All || mode == ProofingMode.PresentationAndFormatOnly;
            bool fixSpelling = mode == ProofingMode.All || mode == ProofingMode.SpellingOnly;

            string fixedText = fixPresentation
                ? PresentationRuleChecker.AutoFixText(text, standard)
                : text;

            if (fixSpelling)
            {
                fixedText = CombinedCommonPhraseRegex.Value.Replace(fixedText, m =>
                {
                    string key = m.Value.ToLowerInvariant();
                    if (VietnameseSpellDictionary.CommonPhraseMistakes.TryGetValue(key, out var entry))
                    {
                        return VietnameseSyllableValidator.PreserveCasing(m.Value, entry.Correct);
                    }
                    return m.Value;
                });

                fixedText = WordTokenRegex.Replace(fixedText, m =>
                {
                    if (VietnameseSpellDictionary.CommonSingleWordFixes.TryGetValue(m.Value, out string fix) &&
                        !string.Equals(m.Value, fix, StringComparison.OrdinalIgnoreCase))
                    {
                        return VietnameseSyllableValidator.PreserveCasing(m.Value, fix);
                    }
                    return m.Value;
                });
            }

            return fixedText;
        }
    }
}
