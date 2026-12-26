using System;
using System.Collections.Generic;
using VnDocAssist.Core.Encoding;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Proofing;
using VnDocAssist.Core.Standards;
using Word = Microsoft.Office.Interop.Word;

namespace VnDocAssist.WordAddIn.Services
{
    /// <summary>
    /// Đọc tài liệu Word sang DocumentSnapshot (tối ưu O(N) giảm tối đa lời gọi COM),
    /// bôi đỏ trực tiếp lỗi chính tả, định vị & sửa lỗi an toàn không làm mất văn bản/định dạng,
    /// và chuyển bảng mã TCVN3/VNI sang Unicode.
    /// </summary>
    public sealed class WordDocumentScanner
    {
        public DocumentSnapshot CaptureSnapshot(Word.Document doc, ProofingMode mode = ProofingMode.All)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            bool needLayoutMetadata = mode != ProofingMode.SpellingOnly;
            var snapshot = new DocumentSnapshot
            {
                DocumentTitle = doc.Name
            };

            if (needLayoutMetadata)
            {
                // Thông số trang in của Section đầu tiên
                if (doc.Sections.Count > 0)
                {
                    Word.Section firstSection = doc.Sections[1];
                    Word.PageSetup ps = firstSection.PageSetup;
                    snapshot.PageSetup = new PageSetupSnapshot
                    {
                        PageWidthMm = FormatProfiles.PointsToMm(ps.PageWidth),
                        PageHeightMm = FormatProfiles.PointsToMm(ps.PageHeight),
                        TopMarginMm = FormatProfiles.PointsToMm(ps.TopMargin),
                        BottomMarginMm = FormatProfiles.PointsToMm(ps.BottomMargin),
                        LeftMarginMm = FormatProfiles.PointsToMm(ps.LeftMargin),
                        RightMarginMm = FormatProfiles.PointsToMm(ps.RightMargin),
                        HeaderDistanceMm = FormatProfiles.PointsToMm(ps.HeaderDistance),
                        MirrorMargins = ps.MirrorMargins != 0,
                        DifferentFirstPageHeaderFooter = ps.DifferentFirstPageHeaderFooter != 0,
                        IsLandscape = ps.Orientation == Word.WdOrientation.wdOrientLandscape
                    };

                    // Kiểm tra có đánh số trang trong Header và có căn giữa chuẩn không
                    try
                    {
                        Word.HeaderFooter primaryHeader = firstSection.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                        if (primaryHeader != null && primaryHeader.Exists)
                        {
                            bool hasPageNum = HasPageNumberInHeader(primaryHeader);
                            snapshot.HasPageNumbersInHeader = hasPageNum;
                            snapshot.IsPageNumberCentered = !hasPageNum || IsHeaderPageNumberCentered(primaryHeader, ps);
                        }
                    }
                    catch
                    {
                        snapshot.HasPageNumbersInHeader = false;
                        snapshot.IsPageNumberCentered = true;
                    }
                }

                // Số trang tài liệu
                try
                {
                    snapshot.PageCount = doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
                }
                catch
                {
                    snapshot.PageCount = 1;
                }
            }

            bool hasTables = needLayoutMetadata && doc.Tables.Count > 0;

            // Dùng foreach O(N) thay vì doc.Paragraphs[i] O(N^2) để tối ưu tốc độ trên tài liệu dài
            int idx = 0;
            foreach (Word.Paragraph para in doc.Paragraphs)
            {
                idx++;
                Word.Range range = para.Range;
                string rawText = range.Text ?? string.Empty;
                string cleanText = TrimWordParagraphMarkers(rawText);

                // Trong chế độ chỉ soát chính tả: bỏ qua hoàn toàn đoạn trống và không đọc các thuộc tính COM trình bày
                if (!needLayoutMetadata)
                {
                    if (string.IsNullOrWhiteSpace(cleanText))
                    {
                        continue;
                    }

                    snapshot.Paragraphs.Add(new ParagraphSnapshot
                    {
                        Index = idx,
                        Text = cleanText,
                        FontName = range.Font.Name ?? string.Empty
                    });
                    continue;
                }

                bool isInTable = hasTables && IsRangeInTable(range);

                if (string.IsNullOrWhiteSpace(cleanText))
                {
                    snapshot.Paragraphs.Add(new ParagraphSnapshot
                    {
                        Index = idx,
                        Text = string.Empty,
                        IsInTable = isInTable
                    });
                    continue;
                }

                Word.Font font = range.Font;
                double fontSize = font.Size;
                if (fontSize > 500 || fontSize <= 0)
                {
                    fontSize = 0;
                }

                double firstLineMm = Math.Abs(para.FirstLineIndent) < 5000
                    ? FormatProfiles.PointsToMm(para.FirstLineIndent)
                    : 0;

                double spaceBefore = para.SpaceBefore < 5000 ? para.SpaceBefore : 0;
                double spaceAfter = para.SpaceAfter < 5000 ? para.SpaceAfter : 0;
                double lineSpacing = para.LineSpacing < 5000 ? para.LineSpacing : 0;
                Word.WdLineSpacing lineRule = para.LineSpacingRule;

                snapshot.Paragraphs.Add(new ParagraphSnapshot
                {
                    Index = idx,
                    Text = cleanText,
                    FontName = font.Name ?? string.Empty,
                    FontSizePt = fontSize,
                    IsBold = font.Bold == -1,
                    IsItalic = font.Italic == -1,
                    IsUnderline = font.Underline != Word.WdUnderline.wdUnderlineNone,
                    IsInTable = isInTable,
                    FirstLineIndentMm = firstLineMm,
                    SpaceBeforePt = spaceBefore,
                    SpaceAfterPt = spaceAfter,
                    LineSpacingPt = lineSpacing,
                    LineSpacingMultiple = ExtractLineSpacingMultiple(lineRule, lineSpacing),
                    IsLineSpacingExactly = lineRule == Word.WdLineSpacing.wdLineSpaceExactly,
                    Alignment = MapAlignment(para.Alignment)
                });
            }

            return snapshot;
        }

        /// <summary>
        /// Bôi đỏ trực tiếp chữ tại các vị trí lỗi chính tả trong văn bản Word để người dùng nhận diện ngay.
        /// Duyệt 1 lượt O(N), chỉ bôi đúng chuỗi gốc đã xác minh, gói trong 1 UndoRecord.
        /// </summary>
        public int HighlightSpellingIssues(Word.Document doc, IList<ProofingIssue> issues)
        {
            if (doc == null || issues == null || issues.Count == 0)
            {
                return 0;
            }

            var byParagraph = new Dictionary<int, List<ProofingIssue>>();
            for (int i = 0; i < issues.Count; i++)
            {
                ProofingIssue issue = issues[i];
                if (issue.Category != IssueCategory.Spelling || issue.ParagraphIndex <= 0 || issue.Length <= 0 || string.IsNullOrEmpty(issue.OriginalText))
                {
                    continue;
                }

                if (!byParagraph.TryGetValue(issue.ParagraphIndex, out List<ProofingIssue> list))
                {
                    list = new List<ProofingIssue>();
                    byParagraph[issue.ParagraphIndex] = list;
                }
                list.Add(issue);
            }

            if (byParagraph.Count == 0)
            {
                return 0;
            }

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;
            int highlighted = 0;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Bôi đỏ lỗi chính tả");
            try
            {
                int idx = 0;
                foreach (Word.Paragraph para in doc.Paragraphs)
                {
                    idx++;
                    if (!byParagraph.TryGetValue(idx, out List<ProofingIssue> paraIssues))
                    {
                        continue;
                    }

                    Word.Range paraRange = para.Range;
                    foreach (ProofingIssue issue in paraIssues)
                    {
                        Word.Range target = ResolveExactRange(doc, paraRange, issue.StartOffset, issue.Length, issue.OriginalText);
                        if (target != null)
                        {
                            target.Font.Color = Word.WdColor.wdColorRed;
                            highlighted++;
                        }
                    }
                }
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }

            return highlighted;
        }

        /// <summary>
        /// Xóa màu chữ đỏ trên một vị trí lỗi cụ thể (khi người dùng bấm Bỏ qua hoặc Thêm vào từ điển).
        /// </summary>
        public void ClearHighlightForIssue(Word.Document doc, ProofingIssue issue)
        {
            if (doc == null || issue == null || issue.ParagraphIndex <= 0 || issue.ParagraphIndex > doc.Paragraphs.Count || issue.Length <= 0)
            {
                return;
            }

            try
            {
                Word.Range paraRange = doc.Paragraphs[issue.ParagraphIndex].Range;
                Word.Range target = ResolveExactRange(doc, paraRange, issue.StartOffset, issue.Length, issue.OriginalText);
                if (target != null && target.Font.Color == Word.WdColor.wdColorRed)
                {
                    target.Font.Color = Word.WdColor.wdColorBlack;
                }
            }
            catch
            {
                // Bỏ qua an toàn nếu đoạn vừa bị chỉnh sửa
            }
        }

        /// <summary>
        /// Xóa toàn bộ đánh dấu chữ đỏ lỗi chính tả trong văn bản về màu đen chuẩn bằng bộ tìm kiếm gốc C++ của Word (rất nhanh).
        /// </summary>
        public void ClearAllSpellingHighlights(Word.Document doc)
        {
            if (doc == null)
            {
                return;
            }

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Xóa bôi đỏ lỗi chính tả");
            try
            {
                Word.Range content = doc.Content.Duplicate;
                Word.Find find = content.Find;
                find.ClearFormatting();
                find.Replacement.ClearFormatting();
                find.Text = string.Empty;
                find.Font.Color = Word.WdColor.wdColorRed;
                find.Replacement.Text = string.Empty;
                find.Replacement.Font.Color = Word.WdColor.wdColorBlack;

                object replaceAll = Word.WdReplace.wdReplaceAll;
                object findWrap = Word.WdFindWrap.wdFindContinue;
                object format = true;
                find.Execute(
                    FindText: string.Empty,
                    MatchCase: false,
                    MatchWholeWord: false,
                    MatchWildcards: false,
                    MatchSoundsLike: false,
                    MatchAllWordForms: false,
                    Forward: true,
                    Wrap: findWrap,
                    Format: format,
                    ReplaceWith: string.Empty,
                    Replace: replaceAll);
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        /// <summary>
        /// Nhảy con trỏ Word tới đúng đoạn và bôi đen chính xác vị trí lỗi để người dùng kiểm tra trực tiếp.
        /// </summary>
        public bool SelectIssue(Word.Document doc, ProofingIssue issue)
        {
            if (doc == null || issue == null || issue.ParagraphIndex <= 0 || issue.ParagraphIndex > doc.Paragraphs.Count)
            {
                return false;
            }

            Word.Range paraRange = doc.Paragraphs[issue.ParagraphIndex].Range;
            Word.Range target = null;

            if (issue.Length > 0 && !string.IsNullOrEmpty(issue.OriginalText))
            {
                target = ResolveExactRange(doc, paraRange, issue.StartOffset, issue.Length, issue.OriginalText);
            }

            if (target == null)
            {
                int contentEnd = Math.Max(paraRange.Start, paraRange.End - GetTrailingMarkerLength(paraRange.Text));
                int start = Math.Min(paraRange.Start + Math.Max(0, issue.StartOffset), contentEnd);
                int end = issue.Length > 0 ? Math.Min(start + issue.Length, contentEnd) : contentEnd;
                target = doc.Range(start, Math.Max(start, end));
            }

            target.Select();
            doc.ActiveWindow.ScrollIntoView(target, true);
            return true;
        }

        /// <summary>
        /// Thay thế an toàn một lỗi cụ thể tại đúng chuỗi gốc đã xác minh, KHÔNG bao giờ làm mất văn bản xung quanh
        /// hoặc xóa nhầm từ khi ô thay thế đang để trống. Tự động trả chữ về màu đen và hỗ trợ Ctrl+Z.
        /// </summary>
        public bool ApplySingleFix(Word.Document doc, ProofingIssue issue, string replacement)
        {
            if (doc == null || issue == null || replacement == null)
            {
                return false;
            }

            if (issue.ParagraphIndex <= 0 || issue.ParagraphIndex > doc.Paragraphs.Count || issue.Length <= 0)
            {
                return false;
            }

            // Chặn tuyệt đối trường hợp xóa mất từ khi người dùng bấm Sửa mà chưa nhập nội dung thay thế
            bool isExplicitDeleteRule = issue.RuleId == "PUNC_LEADING_SPACES";
            if (replacement.Length == 0 && !isExplicitDeleteRule)
            {
                return false;
            }

            Word.Range paraRange = doc.Paragraphs[issue.ParagraphIndex].Range;
            Word.Range target = ResolveExactRange(doc, paraRange, issue.StartOffset, issue.Length, issue.OriginalText);
            if (target == null)
            {
                return false;
            }

            Word.UndoRecord undo = doc.Application.UndoRecord;
            undo.StartCustomRecord("V-docx - Sửa lỗi");
            try
            {
                target.Text = replacement;
                if (target.Font.Color == Word.WdColor.wdColorRed)
                {
                    target.Font.Color = Word.WdColor.wdColorBlack;
                }
                target.Select();
                return true;
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        /// <summary>
        /// Áp dụng hàng loạt các phép sửa đã được người dùng xác nhận trong 1 lần Undo duy nhất,
        /// xử lý từ cuối đoạn lên đầu đoạn (right-to-left) để không bao giờ lệch vị trí hay mất văn bản.
        /// </summary>
        public int ApplyBatchFixes(Word.Document doc, IList<(ProofingIssue Issue, string Replacement)> fixes)
        {
            if (doc == null || fixes == null || fixes.Count == 0)
            {
                return 0;
            }

            var byParagraph = new Dictionary<int, List<(ProofingIssue Issue, string Replacement)>>();
            for (int i = 0; i < fixes.Count; i++)
            {
                var item = fixes[i];
                if (item.Issue == null || item.Replacement == null) continue;
                if (item.Issue.ParagraphIndex <= 0 || item.Issue.Length <= 0) continue;

                bool isExplicitDeleteRule = item.Issue.RuleId == "PUNC_LEADING_SPACES";
                if (item.Replacement.Length == 0 && !isExplicitDeleteRule) continue;

                if (!byParagraph.TryGetValue(item.Issue.ParagraphIndex, out var list))
                {
                    list = new List<(ProofingIssue, string)>();
                    byParagraph[item.Issue.ParagraphIndex] = list;
                }
                list.Add(item);
            }

            if (byParagraph.Count == 0)
            {
                return 0;
            }

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;
            int appliedCount = 0;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Sửa lỗi theo ngữ cảnh");
            try
            {
                int paraCount = doc.Paragraphs.Count;
                foreach (var kv in byParagraph)
                {
                    int paraIdx = kv.Key;
                    if (paraIdx <= 0 || paraIdx > paraCount) continue;

                    // Sắp xếp từ phải sang trái để thay thế không làm dịch offset các lỗi phía trước
                    var paraFixes = kv.Value;
                    paraFixes.Sort((a, b) => b.Issue.StartOffset.CompareTo(a.Issue.StartOffset));

                    Word.Range paraRange = doc.Paragraphs[paraIdx].Range;
                    int lastStart = int.MaxValue;

                    foreach (var item in paraFixes)
                    {
                        int endOffset = item.Issue.StartOffset + item.Issue.Length;
                        if (endOffset > lastStart)
                        {
                            continue; // Tránh chồng lấn
                        }

                        Word.Range target = ResolveExactRange(
                            doc,
                            paraRange,
                            item.Issue.StartOffset,
                            item.Issue.Length,
                            item.Issue.OriginalText);

                        if (target != null)
                        {
                            target.Text = item.Replacement;
                            if (target.Font.Color == Word.WdColor.wdColorRed)
                            {
                                target.Font.Color = Word.WdColor.wdColorBlack;
                            }
                            lastStart = item.Issue.StartOffset;
                            appliedCount++;
                        }
                    }
                }

                return appliedCount;
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        /// <summary>
        /// Sửa hàng loạt các lỗi an toàn bằng cách thay thế CỤC BỘ từng vị trí từ cuối đoạn lên đầu đoạn
        /// (tuyệt đối không ghi đè cả đoạn, bảo toàn 100% hình ảnh, liên kết, field, chú thích và định dạng đậm/nghiêng).
        /// </summary>
        public int AutoFixDocumentText(
            Word.Document doc,
            DocumentProofingEngine engine,
            DocumentStandard standard,
            AgencySettings settings,
            ProofingMode mode = ProofingMode.All)
        {
            if (doc == null || engine == null)
            {
                return 0;
            }

            int changedParagraphs = 0;
            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            string undoTitle = mode == ProofingMode.SpellingOnly
                ? "V-docx - Sửa nhanh lỗi chính tả"
                : mode == ProofingMode.PresentationAndFormatOnly
                    ? "V-docx - Sửa nhanh lỗi trình bày"
                    : "V-docx - Sửa nhanh lỗi chính tả & trình bày";

            app.ScreenUpdating = false;
            undo.StartCustomRecord(undoTitle);
            try
            {
                foreach (Word.Paragraph para in doc.Paragraphs)
                {
                    Word.Range paraRange = para.Range;
                    string rawText = paraRange.Text ?? string.Empty;
                    string cleanText = TrimWordParagraphMarkers(rawText);

                    if (string.IsNullOrWhiteSpace(cleanText))
                    {
                        continue;
                    }

                    if (VietnameseEncodingConverter.DetectByFontName(paraRange.Font.Name) != LegacyVietnameseEncoding.Unicode)
                    {
                        continue;
                    }

                    // Lấy danh sách phép sửa cục bộ không chồng lấn (đã sắp từ phải sang trái)
                    List<SafeTextEdit> edits = engine.FindSafeAutoFixEditsForParagraph(cleanText, standard, mode);
                    if (edits.Count == 0)
                    {
                        continue;
                    }

                    bool paraModified = false;
                    foreach (SafeTextEdit edit in edits)
                    {
                        Word.Range target = ResolveExactRange(doc, paraRange, edit.StartOffset, edit.Length, edit.OriginalText);
                        if (target != null)
                        {
                            target.Text = edit.Replacement;
                            if (target.Font.Color == Word.WdColor.wdColorRed)
                            {
                                target.Font.Color = Word.WdColor.wdColorBlack;
                            }
                            paraModified = true;
                        }
                    }

                    if (paraModified)
                    {
                        changedParagraphs++;
                    }
                }
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }

            return changedParagraphs;
        }

        /// <summary>
        /// Chuyển đổi toàn bộ các đoạn dùng bảng mã cũ TCVN3 (.Vn*) hoặc VNI (VNI-*) sang Unicode Times New Roman.
        /// </summary>
        public int ConvertLegacyEncodingsToUnicode(Word.Document doc)
        {
            if (doc == null)
            {
                return 0;
            }

            int convertedCount = 0;
            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Chuyển mã sang Unicode");
            try
            {
                foreach (Word.Paragraph para in doc.Paragraphs)
                {
                    Word.Range paraRange = para.Range;
                    string fontName = paraRange.Font.Name ?? string.Empty;
                    LegacyVietnameseEncoding enc = VietnameseEncodingConverter.DetectByFontName(fontName);
                    if (enc == LegacyVietnameseEncoding.Unicode)
                    {
                        continue;
                    }

                    string rawText = paraRange.Text ?? string.Empty;
                    int markerLen = GetTrailingMarkerLength(rawText);
                    string cleanText = TrimWordParagraphMarkers(rawText);

                    if (!string.IsNullOrEmpty(cleanText))
                    {
                        bool allCaps = VietnameseEncodingConverter.IsAllCapsTcvn3Font(fontName);
                        string unicodeText = VietnameseEncodingConverter.ConvertToUnicode(cleanText, enc, allCaps);
                        Word.Range contentRange = doc.Range(paraRange.Start, Math.Max(paraRange.Start, paraRange.End - markerLen));
                        contentRange.Text = unicodeText;
                        contentRange.Font.Name = "Times New Roman";
                        convertedCount++;
                    }
                }
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }

            return convertedCount;
        }

        /// <summary>
        /// Xác định chính xác Word.Range khớp 100% với OriginalText trong đoạn văn bản.
        /// Nếu vị trí offset bị lệch do Field/Hyperlink/InlineShape/Footnote, tự động dò bằng Word.Find trong phạm vi đoạn.
        /// Trả về null nếu không khớp chính xác để tuyệt đối tránh ghi đè/làm mất văn bản.
        /// </summary>
        private static Word.Range ResolveExactRange(
            Word.Document doc,
            Word.Range paraRange,
            int startOffset,
            int length,
            string expectedText)
        {
            if (paraRange == null || length <= 0 || string.IsNullOrEmpty(expectedText))
            {
                return null;
            }

            int markerLen = GetTrailingMarkerLength(paraRange.Text);
            int contentEnd = Math.Max(paraRange.Start, paraRange.End - markerLen);

            // Bước 1: Thử định vị nhanh theo offset trực tiếp và đối chiếu nội dung khớp chính xác
            int candidateStart = paraRange.Start + Math.Max(0, startOffset);
            int candidateEnd = candidateStart + length;
            if (candidateStart >= paraRange.Start && candidateEnd <= contentEnd)
            {
                Word.Range direct = doc.Range(candidateStart, candidateEnd);
                if (string.Equals(direct.Text, expectedText, StringComparison.Ordinal))
                {
                    return direct;
                }
            }

            // Bước 2: Offset lệch do đoạn chứa Field/Hyperlink/Hình -> dùng Find an toàn trong đúng phạm vi đoạn này
            if (expectedText.Length <= 250)
            {
                Word.Range searchRange = doc.Range(paraRange.Start, contentEnd);
                Word.Find find = searchRange.Find;
                find.ClearFormatting();
                find.Text = expectedText;
                find.Forward = true;
                find.Wrap = Word.WdFindWrap.wdFindStop;
                find.Format = false;
                find.MatchCase = true;
                find.MatchWholeWord = false;
                find.MatchWildcards = false;

                Word.Range bestMatch = null;
                int bestDistance = int.MaxValue;
                int expectedPos = paraRange.Start + Math.Max(0, startOffset);

                while (find.Execute())
                {
                    if (searchRange.End > contentEnd)
                    {
                        break;
                    }

                    if (string.Equals(searchRange.Text, expectedText, StringComparison.Ordinal))
                    {
                        int dist = Math.Abs(searchRange.Start - expectedPos);
                        if (dist < bestDistance)
                        {
                            bestDistance = dist;
                            bestMatch = searchRange.Duplicate;
                            if (dist == 0)
                            {
                                break;
                            }
                        }
                    }

                    int nextStart = searchRange.End;
                    if (nextStart >= contentEnd)
                    {
                        break;
                    }
                    searchRange.SetRange(nextStart, contentEnd);
                }

                return bestMatch;
            }

            return null;
        }

        private static bool IsRangeInTable(Word.Range range)
        {
            try
            {
                return (bool)range.Information[Word.WdInformation.wdWithInTable];
            }
            catch
            {
                return false;
            }
        }

        private static bool HasPageNumberInHeader(Word.HeaderFooter header)
        {
            if (header == null)
            {
                return false;
            }

            try
            {
                if (ContainsPageField(header.Range))
                {
                    return true;
                }

                if (header.Shapes != null && header.Shapes.Count > 0)
                {
                    foreach (Word.Shape shape in header.Shapes)
                    {
                        try
                        {
                            if (shape.TextFrame != null && shape.TextFrame.HasText != 0 &&
                                ContainsPageField(shape.TextFrame.TextRange))
                            {
                                return true;
                            }
                        }
                        catch
                        {
                            // Bỏ qua shape không chứa văn bản
                        }
                    }
                }

                if (header.PageNumbers != null && header.PageNumbers.Count > 0)
                {
                    return true;
                }
            }
            catch
            {
                // Bỏ qua an toàn
            }

            return false;
        }

        private static bool ContainsPageField(Word.Range range)
        {
            if (range == null)
            {
                return false;
            }

            try
            {
                foreach (Word.Field field in range.Fields)
                {
                    if (field.Type == Word.WdFieldType.wdFieldPage)
                    {
                        return true;
                    }

                    string code = field.Code != null ? (field.Code.Text ?? string.Empty) : string.Empty;
                    if (code.IndexOf("PAGE", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return true;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu không đọc được Fields
            }

            return false;
        }

        private static bool IsHeaderPageNumberCentered(Word.HeaderFooter header, Word.PageSetup pageSetup)
        {
            if (header == null)
            {
                return true;
            }

            try
            {
                // Ưu tiên 1: Kiểm tra trực tiếp đoạn văn bản chứa trường { PAGE } trong Header
                // (tránh lỗi COM Word khi header.PageNumbers[1].Alignment trả về Left mặc dù đoạn đã căn giữa)
                foreach (Word.Paragraph para in header.Range.Paragraphs)
                {
                    if (!ContainsPageField(para.Range))
                    {
                        continue;
                    }

                    if (para.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter)
                    {
                        float left = Math.Abs(para.LeftIndent) < 5000f ? para.LeftIndent : 0f;
                        float right = Math.Abs(para.RightIndent) < 5000f ? para.RightIndent : 0f;
                        float first = Math.Abs(para.FirstLineIndent) < 5000f ? para.FirstLineIndent : 0f;
                        bool balancedIndent = Math.Abs(left - right) < 5.0f && Math.Abs(first) < 5.0f;
                        return balancedIndent;
                    }

                    // Trường hợp người dùng căn giữa số trang bằng 1 phím Tab (Center Tab mặc định của style Header)
                    string rawText = (para.Range.Text ?? string.Empty).TrimEnd('\r', '\n', '\a');
                    if (rawText.StartsWith("\t", StringComparison.Ordinal) &&
                        !rawText.Substring(1).Contains("\t"))
                    {
                        return true;
                    }

                    // Nếu đoạn chứa { PAGE } nằm trong Frame căn giữa
                    try
                    {
                        if (para.Range.Frames != null && para.Range.Frames.Count > 0)
                        {
                            Word.Frame frame = para.Range.Frames[1];
                            if (Math.Abs(frame.HorizontalPosition - (float)Word.WdFramePosition.wdFrameCenter) < 1.0f)
                            {
                                return true;
                            }
                        }
                    }
                    catch
                    {
                        // Bỏ qua nếu không có Frame
                    }

                    return false;
                }

                // Ưu tiên 2: Số trang do Word chèn bên trong TextBox / Shape (Top of Page -> Plain Number 2...)
                if (header.Shapes != null && header.Shapes.Count > 0)
                {
                    float printableWidth = pageSetup != null
                        ? (pageSetup.PageWidth - pageSetup.LeftMargin - pageSetup.RightMargin)
                        : 453f;

                    foreach (Word.Shape shape in header.Shapes)
                    {
                        try
                        {
                            if (shape.TextFrame != null && shape.TextFrame.HasText != 0 &&
                                ContainsPageField(shape.TextFrame.TextRange))
                            {
                                if (Math.Abs(shape.Left - (float)Word.WdShapePosition.wdShapeCenter) < 1.0f)
                                {
                                    return true;
                                }

                                // Kiểm tra tâm hình học của TextBox có nằm gần tâm vùng in không (sai số <= 20pt)
                                float shapeCenter = shape.Left + (shape.Width / 2f);
                                float pageCenter = printableWidth / 2f;
                                if (shape.Left >= 0f && Math.Abs(shapeCenter - pageCenter) <= 25f)
                                {
                                    return true;
                                }

                                // Hoặc TextBox trải rộng toàn bộ lề và đoạn bên trong căn giữa
                                if (shape.Width >= printableWidth * 0.7f &&
                                    shape.TextFrame.TextRange.ParagraphFormat.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter)
                                {
                                    return true;
                                }

                                return false;
                            }
                        }
                        catch
                        {
                            // Bỏ qua shape không chứa số trang
                        }
                    }
                }

                // Ưu tiên 3: Kiểm tra đối tượng PageNumbers cũ nếu không tìm thấy trực tiếp trong đoạn/Shape
                if (header.PageNumbers != null && header.PageNumbers.Count > 0)
                {
                    Word.PageNumber pn = header.PageNumbers[1];
                    return pn.Alignment == Word.WdPageNumberAlignment.wdAlignPageNumberCenter;
                }
            }
            catch
            {
                // Không làm gián đoạn quá trình quét nếu Header có cấu trúc COM đặc biệt
            }

            return true;
        }

        private static double ExtractLineSpacingMultiple(Word.WdLineSpacing rule, double lineSpacingPt)
        {
            switch (rule)
            {
                case Word.WdLineSpacing.wdLineSpaceSingle:
                    return 1.0;
                case Word.WdLineSpacing.wdLineSpace1pt5:
                    return 1.5;
                case Word.WdLineSpacing.wdLineSpaceDouble:
                    return 2.0;
                case Word.WdLineSpacing.wdLineSpaceMultiple:
                    return lineSpacingPt > 0 ? Math.Round(lineSpacingPt / 12.0, 2) : 0;
                default:
                    return 0;
            }
        }

        private static int GetTrailingMarkerLength(string rawText)
        {
            if (string.IsNullOrEmpty(rawText))
            {
                return 0;
            }

            int count = 0;
            for (int i = rawText.Length - 1; i >= 0; i--)
            {
                char ch = rawText[i];
                if (ch == '\r' || ch == '\a' || ch == '\n')
                {
                    count++;
                }
                else
                {
                    break;
                }
            }
            return count;
        }

        private static string TrimWordParagraphMarkers(string rawText)
        {
            int markerLen = GetTrailingMarkerLength(rawText);
            return markerLen > 0 ? rawText.Substring(0, rawText.Length - markerLen) : rawText;
        }

        private static int MapAlignment(Word.WdParagraphAlignment alignment)
        {
            switch (alignment)
            {
                case Word.WdParagraphAlignment.wdAlignParagraphCenter: return 1;
                case Word.WdParagraphAlignment.wdAlignParagraphRight: return 2;
                case Word.WdParagraphAlignment.wdAlignParagraphJustify: return 3;
                default: return 0;
            }
        }
    }
}
