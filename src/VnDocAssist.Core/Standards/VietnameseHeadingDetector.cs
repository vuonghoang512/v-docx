using System;
using System.Text.RegularExpressions;

namespace VnDocAssist.Core.Standards
{
    /// <summary>
    /// Tùy chọn tạo và cập nhật Mục lục (Table of Contents) trong Microsoft Word.
    /// </summary>
    public sealed class TableOfContentsOptions
    {
        public string Title { get; set; } = "MỤC LỤC";
        public int MaxLevel { get; set; } = 3;
        public bool AutoDetectVietnameseHeadings { get; set; } = true;
        public bool InsertAtDocumentStart { get; set; } = false;
        public bool UseDotLeader { get; set; } = true;
        public bool UpdateExistingOnly { get; set; } = false;
    }

    /// <summary>
    /// Bộ nhận diện đề mục tiếng Việt chuẩn hành chính & văn bản Đảng (Phần, Chương, I., II., 1., 1.1., Điều...)
    /// phục vụ gắn OutlineLevel tự động khi tạo Mục lục mà không làm thay đổi định dạng chữ gốc.
    /// </summary>
    public static class VietnameseHeadingDetector
    {
        // Cấp 1: PHẦN I / Phần thứ nhất / CHƯƠNG I / I. ... / II. ... / A. ... / Điều 1. ...
        private static readonly Regex Level1PartChapterRegex = new Regex(
            @"^(PHẦN|CHƯƠNG|MỤC)\s+([IVXLC]+|\d+|THỨ\s+\S+)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex Level1RomanRegex = new Regex(
            @"^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII|XIII|XIV|XV)\.\s+\S",
            RegexOptions.Compiled);

        private static readonly Regex Level1ArticleRegex = new Regex(
            @"^Điều\s+\d+\.",
            RegexOptions.Compiled);

        // Cấp 2: 1. ... / 2. ... (không có tiểu mục 1.1.)
        private static readonly Regex Level2NumberRegex = new Regex(
            @"^(\d{1,2})\.\s+\S",
            RegexOptions.Compiled);

        // Cấp 3: 1.1. ... / 2.3. ... hoặc 1.1 ...
        private static readonly Regex Level3SubNumberRegex = new Regex(
            @"^(\d{1,2}\.\d{1,2})\.?\s+\S",
            RegexOptions.Compiled);

        // Cấp 3 bổ sung: a) ... / b) ... (chỉ tính nếu in đậm và ngắn gọn)
        private static readonly Regex Level3LetterRegex = new Regex(
            @"^[a-zđ]\)\s+\S",
            RegexOptions.Compiled);

        /// <summary>
        /// Xác định cấp đề mục (1..maxLevel) của một đoạn văn bản; trả về 0 nếu là đoạn nội dung thường.
        /// </summary>
        public static int DetectOutlineLevel(string text, bool isBold, bool isInTable, int maxLevel = 3)
        {
            if (isInTable || string.IsNullOrWhiteSpace(text) || maxLevel < 1)
            {
                return 0;
            }

            string trimmed = text.Trim();

            // Tiêu đề mục lục hoặc dòng quá dài (> 180 ký tự) không phải đề mục
            if (trimmed.Length < 3 || trimmed.Length > 180)
            {
                return 0;
            }

            if (string.Equals(trimmed, "MỤC LỤC", StringComparison.OrdinalIgnoreCase))
            {
                return 0;
            }

            // Loại trừ các dòng ngày tháng, số ký hiệu, kính gửi, nơi nhận
            if (trimmed.StartsWith("Số:", StringComparison.OrdinalIgnoreCase) ||
                trimmed.StartsWith("Số ", StringComparison.OrdinalIgnoreCase) ||
                trimmed.StartsWith("Kính gửi", StringComparison.OrdinalIgnoreCase) ||
                trimmed.StartsWith("Nơi nhận", StringComparison.OrdinalIgnoreCase))
            {
                return 0;
            }

            int detected = 0;

            if (Level1PartChapterRegex.IsMatch(trimmed) || Level1RomanRegex.IsMatch(trimmed))
            {
                detected = 1;
            }
            else if (Level1ArticleRegex.IsMatch(trimmed) && trimmed.Length <= 140)
            {
                detected = 1;
            }
            else if (Level3SubNumberRegex.IsMatch(trimmed))
            {
                // 1.1. có thể là cấp 2 nếu tài liệu không có cấp La Mã, nhưng chuẩn chung là cấp 3 (hoặc cấp 2 nếu maxLevel == 2)
                detected = maxLevel >= 3 ? 3 : 2;
            }
            else if (Level2NumberRegex.IsMatch(trimmed))
            {
                // Chỉ nhận "1. ..." làm đề mục nếu đoạn in đậm hoặc ngắn gọn không kết thúc bằng dấu chấm câu dài
                bool endsLikeLongSentence = trimmed.Length > 110 && (trimmed.EndsWith(".") || trimmed.EndsWith(";"));
                if (isBold || (!endsLikeLongSentence && trimmed.Length <= 110))
                {
                    detected = 2;
                }
            }
            else if (isBold && trimmed.Length <= 90 && Level3LetterRegex.IsMatch(trimmed))
            {
                detected = 3;
            }

            if (detected > maxLevel)
            {
                return 0;
            }

            return detected;
        }
    }
}
