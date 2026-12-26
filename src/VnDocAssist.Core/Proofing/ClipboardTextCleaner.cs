using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Proofing
{
    /// <summary>
    /// Làm sạch văn bản thô từ Clipboard (sao chép từ PDF, Website, Zalo, Mail...)
    /// trước khi dán vào Microsoft Word theo chuẩn NĐ 30/2020/NĐ-CP hoặc 05-HD/VPTW.
    /// Tự động nối dòng gãy từ PDF và tách các từ tiếng Việt bị dính chữ khi copy từ PDF.
    /// </summary>
    public static class ClipboardTextCleaner
    {
        private static readonly Regex MultiSpaceRegex = new Regex(@"[ \t]+", RegexOptions.Compiled);
        private static readonly Regex SpaceBeforePunctRegex = new Regex(@"\s+([,;:.!?])", RegexOptions.Compiled);
        private static readonly Regex SpaceInsideParensOpenRegex = new Regex(@"\(\s+", RegexOptions.Compiled);
        private static readonly Regex SpaceInsideParensCloseRegex = new Regex(@"\s+\)", RegexOptions.Compiled);

        // Chèn khoảng trắng sau dấu phẩy/chấm phẩy/chấm than/hỏi/ngoặc đóng khi PDF làm dính chữ: "văn bản,cơ quan" -> "văn bản, cơ quan"
        private static readonly Regex MissingSpaceAfterPunctRegex = new Regex(@"([,;!?\)”»])(?=\p{L})", RegexOptions.Compiled);
        // Dấu chấm hoặc hai chấm dính ngay trước chữ cái tiếng Việt (tránh phá URL/viết tắt như Tp.HCM hoặc số thập phân 1.5)
        private static readonly Regex MissingSpaceAfterColonRegex = new Regex(@":(?=\p{L})", RegexOptions.Compiled);
        private static readonly Regex MissingSpaceAfterPeriodSentenceRegex = new Regex(@"(?<=\p{Ll}{2})\.(?=\p{Lu}\p{Ll})", RegexOptions.Compiled);
        // Chữ thường dính ngay trước ngoặc mở: "công tác(theo" -> "công tác (theo"
        private static readonly Regex MissingSpaceBeforeOpenParenRegex = new Regex(@"(?<=\p{L})\((?=\p{L})", RegexOptions.Compiled);
        // Chữ thường dính trực tiếp vào chữ hoa từ cột/dòng PDF: "xãHàm Thạnh" -> "xã Hàm Thạnh"
        private static readonly Regex LowerToUpperGlueRegex = new Regex(@"(?<=\p{Ll})(?=\p{Lu})", RegexOptions.Compiled);
        // Số dính trước chữ thường tiếng Việt (vd: "15tháng" -> "15 tháng", "1.Nội" -> "1. Nội", tránh "NĐ30" / "A4")
        private static readonly Regex DigitToLowerWordGlueRegex = new Regex(@"(?<=\d)(?=\p{Ll}{2,})", RegexOptions.Compiled);
        private static readonly Regex LowerWordToDigitGlueRegex = new Regex(@"(?<=\p{Ll}{2})(?=\d{2,})", RegexOptions.Compiled);
        private static readonly Regex NumberDotToWordGlueRegex = new Regex(@"(?<=^\d+(?:\.\d+){0,2})\.(?=\p{L})", RegexOptions.Compiled);

        private static readonly Regex WordTokenRegex = new Regex(@"\b\p{L}{4,}\b", RegexOptions.Compiled);

        private static readonly HashSet<string> CommonVietnameseSyllables = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "ban", "bản", "báo", "biên", "bộ", "bổ", "cá", "các", "cán", "cáo", "cấp", "cầu", "chấp", "chất",
            "chi", "chỉ", "chính", "chỉnh", "cho", "chống", "chủ", "chức", "chương", "cơ", "công", "của", "cực",
            "dẫn", "dự", "dung", "đã", "đảng", "đạo", "đề", "địa", "điểm", "điều", "định", "đích", "đơn", "được",
            "giải", "giám", "gian", "giáo", "gửi", "hành", "hiện", "hiệu", "hoạch", "hoàn", "hội", "hợp", "hướng",
            "huyện", "kế", "kết", "khai", "kiểm", "kính", "kỷ", "làm", "lập", "lệ", "liên", "loại", "luận", "luật",
            "lượng", "lưu", "lý", "mục", "năm", "ngày", "nghị", "nghiêm", "người", "nhà", "nhân", "nhận", "nhất",
            "nhiệm", "nhiều", "như", "những", "nhũng", "nội", "nơi", "phải", "phân", "phần", "pháp", "phát", "phê",
            "phòng", "phố", "phối", "phụ", "quả", "quản", "quan", "quy", "quyết", "sát", "sở", "sung", "tác", "tại",
            "tập", "tháng", "thành", "thảo", "theo", "thi", "thông", "thời", "thực", "thường", "tiến", "tiếp", "tiêu",
            "tình", "tỉnh", "tờ", "tổ", "tổng", "tốt", "tra", "trên", "trị", "triển", "trình", "trong", "trực",
            "trung", "tuyên", "ủy", "văn", "về", "vị", "việc", "viên", "với", "vụ", "xã", "xác", "xây", "xem",
            "xét", "xử", "xuất", "yêu"
        };

        // Các dòng mở đầu đề mục, gạch đầu dòng hoặc công thức văn bản hành chính/Đảng không được ghép lên dòng trước
        private static readonly Regex StructuralLineStartRegex = new Regex(
            @"^(?:[-+•▪–—*]\s+|" +
            @"(?:Phần|Chương|Mục|Điều|Khoản)\s+[0-9IVXLCDMivxlcdm]+[\.\:\-\s]|" +
            @"[IVXLCDM]{1,5}[\.\-\)]\s+|" +
            @"\d+(?:\.\d+){0,3}[\.\)]\s+|" +
            @"[a-zđ]\)\s+|" +
            @"(?:Căn\s+cứ|Xét\s+đề\s+nghị|Theo\s+đề\s+nghị|Kính\s+gửi|Kính\s+trình|Nơi\s+nhận|PHỤ\s+LỤC|QUYẾT\s+ĐỊNH|NGHỊ\s+QUYẾT|KẾ\s+HOẠCH|BÁO\s+CÁO|THÔNG\s+BÁO|TỜ\s+TRÌNH|BIÊN\s+BẢN)\b)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// Làm sạch văn bản Clipboard thành danh sách các đoạn sạch, tự nối dòng gãy PDF và tách chữ bị dính.
        /// </summary>
        public static List<string> CleanPastedText(string rawText, bool mergeBrokenPdfLines = true)
        {
            var paragraphs = new List<string>();
            if (string.IsNullOrWhiteSpace(rawText))
            {
                return paragraphs;
            }

            // Chuẩn hóa ký tự xuống dòng và đổi tất cả khoảng trắng đặc biệt của PDF (thin space, NBSP, vertical tab...) thành dấu cách chuẩn
            string normalized = rawText
                .Replace("\r\n", "\n")
                .Replace("\r", "\n")
                .Replace('\u00A0', ' ')
                .Replace('\u2000', ' ')
                .Replace('\u2001', ' ')
                .Replace('\u2002', ' ')
                .Replace('\u2003', ' ')
                .Replace('\u2004', ' ')
                .Replace('\u2005', ' ')
                .Replace('\u2006', ' ')
                .Replace('\u2007', ' ')
                .Replace('\u2008', ' ')
                .Replace('\u2009', ' ')
                .Replace('\u200A', ' ')
                .Replace('\u202F', ' ')
                .Replace('\u205F', ' ')
                .Replace('\u3000', ' ')
                .Replace('\v', ' ')
                .Replace('\f', '\n')
                .Replace("\u200B", string.Empty)
                .Replace("\u200C", string.Empty)
                .Replace("\u200D", string.Empty)
                .Replace("\uFEFF", string.Empty)
                .Replace("\u00AD", string.Empty);

            string[] rawLines = normalized.Split('\n');

            if (!mergeBrokenPdfLines)
            {
                foreach (string rawLine in rawLines)
                {
                    string cleaned = CleanSingleLine(rawLine);
                    if (!string.IsNullOrEmpty(cleaned))
                    {
                        paragraphs.Add(cleaned);
                    }
                }
                return paragraphs;
            }

            // Chế độ nối dòng gãy từ PDF thông minh
            var current = new StringBuilder();
            string lastAppendedLine = string.Empty;

            foreach (string rawLine in rawLines)
            {
                string line = CleanSingleLine(rawLine);

                // Dòng trống -> kết thúc đoạn hiện tại
                if (string.IsNullOrEmpty(line))
                {
                    FlushCurrentParagraph(current, paragraphs);
                    lastAppendedLine = string.Empty;
                    continue;
                }

                if (current.Length == 0)
                {
                    current.Append(line);
                    lastAppendedLine = line;
                    continue;
                }

                bool shouldBreakBeforeLine =
                    StartsNewStructuralBlock(line) ||
                    IsAllCapsHeading(line) ||
                    IsAllCapsHeading(lastAppendedLine) ||
                    EndsWithParagraphTerminator(lastAppendedLine);

                if (shouldBreakBeforeLine)
                {
                    FlushCurrentParagraph(current, paragraphs);
                    current.Append(line);
                    lastAppendedLine = line;
                }
                else
                {
                    if (current[current.Length - 1] == '-' && current.Length >= 2 && char.IsLetter(current[current.Length - 2]))
                    {
                        current.Length--;
                        current.Append(line);
                    }
                    else
                    {
                        current.Append(' ').Append(line);
                    }
                    lastAppendedLine = line;
                }
            }

            FlushCurrentParagraph(current, paragraphs);
            return paragraphs;
        }

        private static void FlushCurrentParagraph(StringBuilder current, List<string> paragraphs)
        {
            if (current.Length == 0)
            {
                return;
            }

            string text = CleanSingleLine(current.ToString());
            if (!string.IsNullOrEmpty(text))
            {
                paragraphs.Add(text);
            }
            current.Clear();
        }

        private static string CleanSingleLine(string line)
        {
            if (string.IsNullOrWhiteSpace(line))
            {
                return string.Empty;
            }

            string cleaned = MultiSpaceRegex.Replace(line.Trim(), " ");
            cleaned = SpaceBeforePunctRegex.Replace(cleaned, "$1");
            cleaned = SpaceInsideParensOpenRegex.Replace(cleaned, "(");
            cleaned = SpaceInsideParensCloseRegex.Replace(cleaned, ")");

            // Tách các trường hợp dính chữ phổ biến khi copy từ file PDF
            cleaned = NumberDotToWordGlueRegex.Replace(cleaned, ". ");
            cleaned = MissingSpaceAfterPunctRegex.Replace(cleaned, "$1 ");
            cleaned = MissingSpaceAfterColonRegex.Replace(cleaned, ": ");
            cleaned = MissingSpaceAfterPeriodSentenceRegex.Replace(cleaned, ". ");
            cleaned = MissingSpaceBeforeOpenParenRegex.Replace(cleaned, " (");
            cleaned = LowerToUpperGlueRegex.Replace(cleaned, " ");
            cleaned = DigitToLowerWordGlueRegex.Replace(cleaned, " ");
            cleaned = LowerWordToDigitGlueRegex.Replace(cleaned, " ");

            // Tách các âm tiết tiếng Việt bị PDF dính liền nhau (vd: "thựchiện" -> "thực hiện", "vănbản" -> "văn bản")
            cleaned = SplitGluedVietnameseTokens(cleaned);

            cleaned = MultiSpaceRegex.Replace(cleaned, " ");
            return cleaned.Trim();
        }

        /// <summary>
        /// Tách các chuỗi dính nhiều âm tiết tiếng Việt (do lỗi bảng mã font/khoảng trắng của file PDF)
        /// bằng quy hoạch động dựa trên bộ kiểm tra cấu tạo âm tiết tiếng Việt chuẩn.
        /// Chỉ áp dụng cho chuỗi chứa dấu tiếng Việt và không chứa chữ cái ngoại lai (f, j, w, z)
        /// để tuyệt đối không làm tách nhầm từ tiếng Anh hay mã văn bản.
        /// </summary>
        private static string SplitGluedVietnameseTokens(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }

            return WordTokenRegex.Replace(text, match =>
            {
                string token = match.Value;

                // Bỏ qua từ viết hoa toàn bộ hoặc từ đã nằm trong danh mục ngoại lệ
                if (VietnameseSpellDictionary.IsIgnoredTerm(token, null))
                {
                    return token;
                }

                // Nếu đã là 1 âm tiết tiếng Việt hợp lệ -> giữ nguyên
                if (VietnameseSyllableValidator.Validate(token, TonePlacementStyle.ConsistentOnly).IsValid)
                {
                    return token;
                }

                // Phải có ít nhất 1 ký tự tiếng Việt có dấu và không chứa chữ ngoại lai f/j/w/z
                if (!HasVietnameseDiacritic(token) || HasForeignConsonant(token))
                {
                    return token;
                }

                string split = TrySegmentVietnameseSyllables(token);
                return split ?? token;
            });
        }

        private static string TrySegmentVietnameseSyllables(string token)
        {
            int n = token.Length;
            // dp[i] tối thiểu hóa chi phí: ít âm tiết nhất (100/âm tiết), thưởng (-10) cho âm tiết thông dụng,
            // ưu tiên tách âm tiết đầu dài hơn khi đồng điểm (vd: "thực hiện" thay vì "thự chiện").
            var bestCost = new int[n + 1];
            var syllableCount = new int[n + 1];
            var prev = new int[n + 1];
            for (int i = 1; i <= n; i++)
            {
                bestCost[i] = int.MaxValue;
                syllableCount[i] = int.MaxValue;
                prev[i] = -1;
            }
            bestCost[0] = 0;
            syllableCount[0] = 0;

            for (int i = 0; i < n; i++)
            {
                if (bestCost[i] == int.MaxValue) continue;

                // Âm tiết tiếng Việt dài từ 2 đến 7 ký tự (nghiêng = 7)
                int maxLen = Math.Min(7, n - i);
                for (int len = maxLen; len >= 2; len--)
                {
                    string part = token.Substring(i, len);
                    if (!VietnameseSyllableValidator.Validate(part, TonePlacementStyle.ConsistentOnly).IsValid)
                    {
                        continue;
                    }

                    int stepCost = CommonVietnameseSyllables.Contains(part) ? 90 : 100;
                    int candCost = bestCost[i] + stepCost;
                    int next = i + len;
                    if (candCost <= bestCost[next])
                    {
                        bestCost[next] = candCost;
                        syllableCount[next] = syllableCount[i] + 1;
                        prev[next] = i;
                    }
                }
            }

            if (bestCost[n] == int.MaxValue || syllableCount[n] < 2)
            {
                return null;
            }

            var parts = new List<string>();
            int cur = n;
            while (cur > 0)
            {
                int p = prev[cur];
                if (p < 0) return null;
                parts.Add(token.Substring(p, cur - p));
                cur = p;
            }
            parts.Reverse();
            return string.Join(" ", parts);
        }

        private static bool HasVietnameseDiacritic(string word)
        {
            foreach (char ch in word)
            {
                if (ch > 127)
                {
                    return true;
                }
            }
            return false;
        }

        private static bool HasForeignConsonant(string word)
        {
            foreach (char ch in word)
            {
                char lower = char.ToLowerInvariant(ch);
                if (lower == 'f' || lower == 'j' || lower == 'w' || lower == 'z')
                {
                    return true;
                }
            }
            return false;
        }

        private static bool StartsNewStructuralBlock(string line)
        {
            return StructuralLineStartRegex.IsMatch(line);
        }

        private static bool EndsWithParagraphTerminator(string line)
        {
            if (string.IsNullOrEmpty(line))
            {
                return true;
            }

            char last = line[line.Length - 1];
            if (last == '.' || last == ':' || last == ';' || last == '!' || last == '?' || last == '”' || last == '"')
            {
                return true;
            }

            if (line.EndsWith("./.", StringComparison.Ordinal))
            {
                return true;
            }

            return false;
        }

        private static bool IsAllCapsHeading(string line)
        {
            if (string.IsNullOrWhiteSpace(line) || line.Length > 120)
            {
                return false;
            }

            int letterCount = 0;
            int upperCount = 0;
            foreach (char ch in line)
            {
                if (char.IsLetter(ch))
                {
                    letterCount++;
                    if (char.IsUpper(ch))
                    {
                        upperCount++;
                    }
                }
            }

            return letterCount >= 4 && upperCount == letterCount;
        }
    }
}
