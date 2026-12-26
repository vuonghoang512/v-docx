using System;
using System.Collections.Generic;
using System.IO;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Proofing;
using VnDocAssist.Core.Standards;
using OfficeCore = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace VnDocAssist.WordAddIn.Services
{
    /// <summary>
    /// Áp dụng trực tiếp quy chuẩn thể thức và kỹ thuật trình bày (khổ A4, lề 1 mặt/2 mặt,
    /// phông chữ Times New Roman, cỡ chữ, giãn dòng/đoạn, thụt đầu dòng, đánh số trang)
    /// theo Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW.
    /// </summary>
    public sealed class WordFormatApplier
    {
        /// <summary>
        /// Tự động nhận diện quy chuẩn văn bản đang mở (Nghị định 30/2020/NĐ-CP hay Hướng dẫn 05-HD/VPTW)
        /// rồi chuẩn hóa toàn bộ khổ giấy, lề, số trang căn giữa, phông chữ, tiêu đề, trích yếu, nội dung,
        /// giãn dòng, bảng đầu trang và khung Nơi nhận/Chữ ký cho cả văn bản đã đánh sẵn.
        /// </summary>
        public DocumentStandardDetectionResult ApplyStandardToDocumentWithAutoDetect(
            Word.Document doc,
            DocumentStandard fallbackStandard,
            PrintDuplexMode duplexMode,
            AgencySettings settings)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            var sampleTexts = new List<string>();
            int limit = Math.Min(doc.Paragraphs.Count, 80);
            int idx = 0;
            foreach (Word.Paragraph p in doc.Paragraphs)
            {
                idx++;
                string txt = (p.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                if (!string.IsNullOrEmpty(txt))
                {
                    sampleTexts.Add(txt);
                }
                if (idx >= limit && sampleTexts.Count >= 40)
                {
                    break;
                }
            }

            // Đọc thêm vài đoạn cuối (khu vực Nơi nhận / Chữ ký) để nhận diện TM. hay T/M
            if (doc.Paragraphs.Count > limit)
            {
                int tailStart = Math.Max(limit + 1, doc.Paragraphs.Count - 15);
                for (int i = tailStart; i <= doc.Paragraphs.Count; i++)
                {
                    string txt = (doc.Paragraphs[i].Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                    if (!string.IsNullOrEmpty(txt))
                    {
                        sampleTexts.Add(txt);
                    }
                }
            }

            DocumentStandardDetectionResult detection = DocumentAutoDetector.DetectStandard(sampleTexts, fallbackStandard);
            ApplyStandardToDocument(doc, detection.DetectedStandard, duplexMode, settings);
            return detection;
        }

        public void ApplyStandardToDocument(
            Word.Document doc,
            DocumentStandard standard,
            PrintDuplexMode duplexMode,
            AgencySettings settings)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            settings = settings ?? new AgencySettings();
            FormatProfile profile = FormatProfiles.Get(standard);

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord($"V-docx - Chuẩn hóa {profile.DisplayName}");
            try
            {
                ApplyPageSetup(doc, profile, duplexMode);
                ApplyStandardPageNumbersInternal(doc, profile);
                NormalizeStylesAndParagraphs(doc, profile, settings);
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        public void ApplyPageSetup(Word.Document doc, FormatProfile profile, PrintDuplexMode duplexMode)
        {
            foreach (Word.Section section in doc.Sections)
            {
                Word.PageSetup ps = section.PageSetup;
                ps.PaperSize = Word.WdPaperSize.wdPaperA4;

                if (ps.Orientation == Word.WdOrientation.wdOrientPortrait)
                {
                    ps.TopMargin = (float)FormatProfiles.MmToPoints(profile.TopMarginDefaultMm);
                    ps.BottomMargin = (float)FormatProfiles.MmToPoints(profile.BottomMarginDefaultMm);
                    ps.LeftMargin = (float)FormatProfiles.MmToPoints(profile.LeftMarginDefaultMm);
                    ps.RightMargin = (float)FormatProfiles.MmToPoints(profile.RightMarginDefaultMm);

                    // Hướng dẫn 05-HD/VPTW: khi in 2 mặt, mặt sau đảo lề trái 15mm, lề phải 30mm (Mirror Margins)
                    ps.MirrorMargins = duplexMode == PrintDuplexMode.DoubleSidedMirror ? -1 : 0;
                }

                ps.HeaderDistance = (float)FormatProfiles.MmToPoints(profile.HeaderDistanceMm);
                ps.FooterDistance = (float)FormatProfiles.MmToPoints(10.0);
                ps.DifferentFirstPageHeaderFooter = -1;
            }
        }

        public void ApplyStandardPageNumbers(Word.Document doc, DocumentStandard standard)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            FormatProfile profile = FormatProfiles.Get(standard);
            Word.UndoRecord undo = doc.Application.UndoRecord;
            undo.StartCustomRecord("V-docx - Đánh số trang chuẩn");
            try
            {
                ApplyStandardPageNumbersInternal(doc, profile);
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        internal void ApplyStandardPageNumbersInternal(Word.Document doc, FormatProfile profile)
        {
            int sectionIdx = 0;
            foreach (Word.Section section in doc.Sections)
            {
                sectionIdx++;
                section.PageSetup.DifferentFirstPageHeaderFooter = -1;
                section.PageSetup.OddAndEvenPagesHeaderFooter = 0;
                section.PageSetup.HeaderDistance = (float)FormatProfiles.MmToPoints(profile.HeaderDistanceMm);

                Word.HeaderFooter primaryHeader = section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];

                // Nếu Section >= 2 đang LinkToPrevious với Section 1 thì không xóa lại để tránh ghi đè Section 1
                if (sectionIdx > 1 && primaryHeader.LinkToPrevious)
                {
                    continue;
                }

                // Xóa sạch Header trang đầu (gồm cả Text, Shape, Frame, PageNumber cũ) để ẩn số trang ở trang 1
                Word.HeaderFooter firstHeader = section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                ClearHeaderFooterContent(firstHeader);

                // Xóa sạch Header trang chẵn phòng trường hợp tài liệu từng bật OddAndEvenPages
                try
                {
                    Word.HeaderFooter evenHeader = section.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages];
                    if (evenHeader != null && evenHeader.Exists)
                    {
                        ClearHeaderFooterContent(evenHeader);
                    }
                }
                catch
                {
                    // Bỏ qua nếu Word không có Header trang chẵn riêng
                }

                // Đặt số trang căn giữa chuẩn ở lề trên cho trang 2 trở đi
                ClearHeaderFooterContent(primaryHeader);

                Word.Range insertRange = primaryHeader.Range.Duplicate;
                insertRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                object fieldType = Word.WdFieldType.wdFieldPage;
                object preserveFormatting = false;
                primaryHeader.Range.Fields.Add(insertRange, ref fieldType, Type.Missing, ref preserveFormatting);

                // Căn giữa tuyệt đối SAU khi chèn trường PAGE, xóa sạch thụt lề & TabStops cũ của style Header
                primaryHeader.Range.ParagraphFormat.LeftIndent = 0f;
                primaryHeader.Range.ParagraphFormat.RightIndent = 0f;
                primaryHeader.Range.ParagraphFormat.FirstLineIndent = 0f;
                primaryHeader.Range.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                primaryHeader.Range.ParagraphFormat.CharacterUnitRightIndent = 0f;
                primaryHeader.Range.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                primaryHeader.Range.ParagraphFormat.SpaceBefore = 0f;
                primaryHeader.Range.ParagraphFormat.SpaceAfter = 0f;
                primaryHeader.Range.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                primaryHeader.Range.ParagraphFormat.TabStops.ClearAll();
                primaryHeader.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                foreach (Word.Paragraph headerPara in primaryHeader.Range.Paragraphs)
                {
                    headerPara.LeftIndent = 0f;
                    headerPara.RightIndent = 0f;
                    headerPara.FirstLineIndent = 0f;
                    headerPara.CharacterUnitLeftIndent = 0f;
                    headerPara.CharacterUnitRightIndent = 0f;
                    headerPara.CharacterUnitFirstLineIndent = 0f;
                    headerPara.SpaceBefore = 0f;
                    headerPara.SpaceAfter = 0f;
                    headerPara.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                    headerPara.TabStops.ClearAll();
                    headerPara.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                }

                primaryHeader.Range.Font.Name = profile.FontFamily;
                primaryHeader.Range.Font.Size = (float)profile.PageNumberFontSizePt;
                primaryHeader.Range.Font.Bold = 0;
                primaryHeader.Range.Font.Italic = 0;
                primaryHeader.Range.Font.Color = Word.WdColor.wdColorBlack;
                primaryHeader.Range.Fields.Update();
            }
        }

        private static void ClearHeaderFooterContent(Word.HeaderFooter headerFooter)
        {
            if (headerFooter == null)
            {
                return;
            }

            try
            {
                if (headerFooter.PageNumbers != null)
                {
                    for (int p = headerFooter.PageNumbers.Count; p >= 1; p--)
                    {
                        headerFooter.PageNumbers[p].Delete();
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu không có PageNumbers kiểu Frame cũ
            }

            try
            {
                for (int s = headerFooter.Shapes.Count; s >= 1; s--)
                {
                    headerFooter.Shapes[s].Delete();
                }
            }
            catch
            {
                // Bỏ qua nếu không có Shapes
            }

            try
            {
                for (int f = headerFooter.Range.Frames.Count; f >= 1; f--)
                {
                    headerFooter.Range.Frames[f].Delete();
                }
            }
            catch
            {
                // Bỏ qua nếu không có Frames
            }

            headerFooter.Range.Text = string.Empty;
            foreach (Word.Paragraph p in headerFooter.Range.Paragraphs)
            {
                p.LeftIndent = 0f;
                p.RightIndent = 0f;
                p.FirstLineIndent = 0f;
                p.CharacterUnitLeftIndent = 0f;
                p.CharacterUnitRightIndent = 0f;
                p.CharacterUnitFirstLineIndent = 0f;
                p.SpaceBefore = 0f;
                p.SpaceAfter = 0f;
                p.TabStops.ClearAll();
            }
        }

        /// <summary>
        /// Tạo mới hoặc cập nhật Mục lục tự động chuẩn văn bản Việt Nam (Times New Roman).
        /// Có thể tự động gắn OutlineLevel cho các đề mục (Phần, Chương, I., II., 1., 1.1., Điều...)
        /// mà vẫn giữ nguyên 100% phông chữ, cỡ chữ, in đậm gốc của đề mục.
        /// </summary>
        public (int DetectedHeadings, int TocCount) InsertOrUpdateTableOfContents(
            Word.Document doc,
            DocumentStandard standard,
            TableOfContentsOptions options)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            options = options ?? new TableOfContentsOptions();
            FormatProfile profile = FormatProfiles.Get(standard);
            int maxLevel = Math.Max(1, Math.Min(3, options.MaxLevel));

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;
            int detectedHeadings = 0;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Tạo / Cập nhật Mục lục");
            try
            {
                bool hasTables = doc.Tables.Count > 0;

                // Bước 1: Gắn OutlineLevel thông minh cho các đề mục tiếng Việt (không làm hỏng định dạng gốc)
                if (options.AutoDetectVietnameseHeadings)
                {
                    foreach (Word.Paragraph para in doc.Paragraphs)
                    {
                        if (para.OutlineLevel != Word.WdOutlineLevel.wdOutlineLevelBodyText)
                        {
                            // Đã có sẵn Heading / OutlineLevel -> giữ nguyên
                            detectedHeadings++;
                            continue;
                        }

                        Word.Range range = para.Range;
                        if (hasTables && IsRangeInTable(range))
                        {
                            continue;
                        }

                        string text = (range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                        if (text.Length < 3 || text.Length > 180)
                        {
                            continue;
                        }

                        bool isBold = range.Font.Bold == -1;
                        int level = VietnameseHeadingDetector.DetectOutlineLevel(text, isBold, isInTable: false, maxLevel: maxLevel);
                        if (level >= 1 && level <= 3)
                        {
                            para.OutlineLevel = (Word.WdOutlineLevel)level;
                            detectedHeadings++;
                        }
                    }
                }

                // Nếu chỉ cập nhật Mục lục đã có
                if (options.UpdateExistingOnly)
                {
                    int updated = 0;
                    foreach (Word.TableOfContents existingToc in doc.TablesOfContents)
                    {
                        existingToc.Update();
                        FormatTocRange(existingToc.Range, profile);
                        updated++;
                    }
                    return (detectedHeadings, updated);
                }

                // Bước 2: Chọn vị trí chèn Mục lục (đầu văn bản hoặc tại con trỏ hiện tại)
                Word.Range anchor;
                if (options.InsertAtDocumentStart)
                {
                    anchor = doc.Range(0, 0);
                }
                else if (app.Selection != null && app.Selection.Range != null)
                {
                    anchor = app.Selection.Range.Duplicate;
                    anchor.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                }
                else
                {
                    anchor = doc.Range(0, 0);
                }

                // Chèn tiêu đề "MỤC LỤC" nếu người dùng đặt
                string titleText = (options.Title ?? string.Empty).Trim();
                if (!string.IsNullOrEmpty(titleText))
                {
                    anchor.InsertBefore(titleText + "\r");
                    Word.Paragraph titlePara = anchor.Paragraphs[1];
                    titlePara.OutlineLevel = Word.WdOutlineLevel.wdOutlineLevelBodyText;
                    titlePara.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    titlePara.FirstLineIndent = 0f;
                    titlePara.LeftIndent = 0f;
                    titlePara.RightIndent = 0f;
                    titlePara.SpaceBefore = 6f;
                    titlePara.SpaceAfter = 8f;
                    titlePara.Range.Font.Name = profile.FontFamily;
                    titlePara.Range.Font.Size = (float)profile.DocumentTypeTitleFontSizePt;
                    titlePara.Range.Font.Bold = -1;
                    titlePara.Range.Font.Italic = 0;
                    titlePara.Range.Font.Color = Word.WdColor.wdColorBlack;

                    anchor = doc.Range(titlePara.Range.End, titlePara.Range.End);
                }

                // Chèn trường Mục lục chuẩn của Word
                Word.TableOfContents toc = doc.TablesOfContents.Add(
                    Range: anchor,
                    UseHeadingStyles: true,
                    UpperHeadingLevel: 1,
                    LowerHeadingLevel: maxLevel,
                    UseFields: false,
                    TableID: Type.Missing,
                    RightAlignPageNumbers: true,
                    IncludePageNumbers: true,
                    AddedStyles: Type.Missing,
                    UseHyperlinks: true,
                    HidePageNumbersInWeb: true,
                    UseOutlineLevels: true);

                toc.TabLeader = options.UseDotLeader
                    ? Word.WdTabLeader.wdTabLeaderDots
                    : Word.WdTabLeader.wdTabLeaderSpaces;

                toc.Update();
                FormatTocRange(toc.Range, profile);

                // Thêm 1 ngắt trang gọn gàng nếu chèn Mục lục ở đầu tài liệu
                if (options.InsertAtDocumentStart)
                {
                    Word.Range afterToc = doc.Range(toc.Range.End, toc.Range.End);
                    afterToc.InsertBreak(Word.WdBreakType.wdPageBreak);
                }

                return (detectedHeadings, doc.TablesOfContents.Count);
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        private static void FormatTocRange(Word.Range tocRange, FormatProfile profile)
        {
            if (tocRange == null)
            {
                return;
            }

            tocRange.Font.Name = profile.FontFamily;
            tocRange.Font.Size = (float)profile.BodyFontSizeMinPt;
            tocRange.Font.Color = Word.WdColor.wdColorBlack;
            tocRange.ParagraphFormat.SpaceBefore = 2f;
            tocRange.ParagraphFormat.SpaceAfter = 2f;
            tocRange.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }

        /// <summary>
        /// Canh khoảng cách giữa các dòng và giữa các đoạn theo chuẩn Nghị định 30,
        /// Hướng dẫn 05-HD/VPTW hoặc theo giá trị tùy chỉnh của người dùng.
        /// Hỗ trợ Ctrl+Z 1 lần hoàn tác toàn bộ.
        /// </summary>
        public int ApplyLineSpacing(Word.Document doc, LineSpacingOptions options)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }
            if (options == null)
            {
                throw new ArgumentNullException(nameof(options));
            }

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;
            int updatedCount = 0;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Canh khoảng cách dòng & đoạn");
            try
            {
                Word.Paragraphs targetParagraphs = options.ApplyToSelectionOnly &&
                                                   app.Selection != null &&
                                                   app.Selection.Paragraphs != null &&
                                                   app.Selection.Paragraphs.Count > 0
                    ? app.Selection.Paragraphs
                    : doc.Paragraphs;

                bool checkTables = options.SkipTables && !options.ApplyToSelectionOnly && doc.Tables.Count > 0;

                foreach (Word.Paragraph para in targetParagraphs)
                {
                    Word.Range range = para.Range;
                    if (checkTables && IsRangeInTable(range))
                    {
                        continue;
                    }

                    // Không áp giãn dòng Exactly lên đoạn chứa hình ảnh (tránh bị cắt xén ảnh)
                    if (range.InlineShapes != null && range.InlineShapes.Count > 0)
                    {
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        continue;
                    }

                    string clean = (range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                    if (string.IsNullOrEmpty(clean))
                    {
                        continue;
                    }

                    // Khi canh toàn văn bản: giữ nguyên giãn dòng chuẩn HD 05 cho tiêu đề tên loại/trích yếu căn giữa
                    if (!options.ApplyToSelectionOnly &&
                        para.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter &&
                        clean.Length <= 140)
                    {
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        continue;
                    }

                    ApplyParagraphLineSpacing(doc, para, options);
                    updatedCount++;
                }
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }

            return updatedCount;
        }

        /// <summary>
        /// Dán văn bản sạch từ Clipboard (bỏ toàn bộ font lạ, màu nền, định dạng Web/PDF/Zalo),
        /// tùy chọn tự động nối các dòng bị ngắt gãy khi copy từ PDF, rồi định dạng chuẩn Times New Roman.
        /// </summary>
        public int PasteCleanText(
            Word.Document doc,
            string clipboardText,
            DocumentStandard standard,
            AgencySettings settings,
            bool mergeBrokenPdfLines)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            List<string> paragraphs = ClipboardTextCleaner.CleanPastedText(clipboardText, mergeBrokenPdfLines);
            if (paragraphs.Count == 0)
            {
                return 0;
            }

            settings = settings ?? new AgencySettings();
            FormatProfile profile = FormatProfiles.Get(standard);
            double targetBodySize = profile.Standard == DocumentStandard.HuongDan05Vptw
                ? Clamp(settings.HuongDan05BodyFontSizePt, profile.BodyFontSizeMinPt, profile.BodyFontSizeMaxPt)
                : Clamp(settings.NghiDinh30BodyFontSizePt, profile.BodyFontSizeMinPt, profile.BodyFontSizeMaxPt);
            LineSpacingOptions spacing = FormatProfiles.GetDefaultLineSpacing(profile.Standard, settings);

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Dán văn bản sạch");
            try
            {
                Word.Range insertRange = (app.Selection != null && app.Selection.Range != null)
                    ? app.Selection.Range.Duplicate
                    : doc.Range(doc.Content.End - 1, doc.Content.End - 1);

                string joined = string.Join("\r", paragraphs);
                insertRange.Text = joined;

                // Xóa sạch định dạng cũ và áp Times New Roman chuẩn
                insertRange.Font.Name = profile.FontFamily;
                insertRange.Font.Size = (float)targetBodySize;
                insertRange.Font.Color = Word.WdColor.wdColorBlack;
                insertRange.Font.Bold = 0;
                insertRange.Font.Italic = 0;
                insertRange.Font.Underline = Word.WdUnderline.wdUnderlineNone;
                insertRange.HighlightColorIndex = Word.WdColorIndex.wdNoHighlight;
                insertRange.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;

                bool insideTable = IsRangeInTable(insertRange);
                foreach (Word.Paragraph para in insertRange.Paragraphs)
                {
                    para.LeftIndent = 0f;
                    para.RightIndent = 0f;
                    para.CharacterUnitLeftIndent = 0f;
                    para.CharacterUnitRightIndent = 0f;
                    para.CharacterUnitFirstLineIndent = 0f;

                    if (insideTable)
                    {
                        para.FirstLineIndent = 0f;
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                        para.SpaceBefore = 2f;
                        para.SpaceAfter = 2f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                    }
                    else
                    {
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                        para.FirstLineIndent = (float)FormatProfiles.MmToPoints(profile.FirstLineIndentMm);
                        ApplyParagraphLineSpacing(doc, para, spacing);
                    }
                }

                // Đặt con trỏ ngay sau đoạn vừa dán
                Word.Range endCursor = doc.Range(insertRange.End, insertRange.End);
                endCursor.Select();

                return paragraphs.Count;
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        /// <summary>
        /// Chuẩn hóa bảng biểu (AutoFit vừa khổ giấy A4, lặp dòng tiêu đề khi sang trang,
        /// không tách đôi dòng, Times New Roman, viền rõ nét). Tự động bỏ qua các bảng bố cục không viền
        /// như Quốc hiệu/Tiêu đề, Nơi nhận/Chữ ký, bảng lưới ảnh và khung dấu Khẩn/Mật.
        /// </summary>
        public (int NormalizedCount, int SkippedLayoutTables) NormalizeTables(
            Word.Document doc,
            DocumentStandard standard,
            bool selectedTableOnly)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            FormatProfile profile = FormatProfiles.Get(standard);
            float tableFontSize = standard == DocumentStandard.HuongDan05Vptw ? 13f : 12f;

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;
            int normalizedCount = 0;
            int skippedCount = 0;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Chuẩn hóa Bảng biểu");
            try
            {
                var targets = new List<Word.Table>();
                if (selectedTableOnly && app.Selection != null && app.Selection.Tables != null && app.Selection.Tables.Count > 0)
                {
                    targets.Add(app.Selection.Tables[1]);
                }
                else
                {
                    foreach (Word.Table t in doc.Tables)
                    {
                        if (IsLayoutOrSpecialTable(t))
                        {
                            skippedCount++;
                            continue;
                        }
                        targets.Add(t);
                    }
                }

                foreach (Word.Table table in targets)
                {
                    NormalizeSingleDataTable(table, profile.FontFamily, tableFontSize);
                    normalizedCount++;
                }

                return (normalizedCount, skippedCount);
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        private static bool IsLayoutOrSpecialTable(Word.Table table)
        {
            if (table == null)
            {
                return true;
            }

            try
            {
                string descr = table.Descr ?? string.Empty;
                if (descr.StartsWith("V-DOCX-", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
            catch
            {
                // Bỏ qua nếu không đọc được Descr
            }

            try
            {
                // Bỏ qua bảng không viền (Quốc hiệu/Tiêu đề, Nơi nhận/Chữ ký, lưới ảnh)
                if (table.Borders.Enable == 0)
                {
                    return true;
                }

                bool noOuterBorders =
                    table.Borders[Word.WdBorderType.wdBorderTop].LineStyle == Word.WdLineStyle.wdLineStyleNone &&
                    table.Borders[Word.WdBorderType.wdBorderBottom].LineStyle == Word.WdLineStyle.wdLineStyleNone &&
                    table.Borders[Word.WdBorderType.wdBorderLeft].LineStyle == Word.WdLineStyle.wdLineStyleNone &&
                    table.Borders[Word.WdBorderType.wdBorderRight].LineStyle == Word.WdLineStyle.wdLineStyleNone;

                if (noOuterBorders)
                {
                    return true;
                }
            }
            catch
            {
                // Tiếp tục kiểm tra nội dung
            }

            try
            {
                if (table.Rows.Count == 1 && table.Columns.Count == 1)
                {
                    // Bảng 1 ô thường là hộp dấu KHẨN / MẬT
                    string text = (table.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ');
                    if (text.Length <= 20)
                    {
                        return true;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu ô bị gộp phức tạp
            }

            return false;
        }

        private static void NormalizeSingleDataTable(Word.Table table, string fontFamily, float fontSizePt)
        {
            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
            table.TopPadding = 3f;
            table.BottomPadding = 3f;
            table.LeftPadding = 5f;
            table.RightPadding = 5f;

            // Viền mảnh đen chuẩn
            table.Borders.Enable = 1;
            Word.WdBorderType[] borderTypes =
            {
                Word.WdBorderType.wdBorderTop,
                Word.WdBorderType.wdBorderBottom,
                Word.WdBorderType.wdBorderLeft,
                Word.WdBorderType.wdBorderRight,
                Word.WdBorderType.wdBorderHorizontal,
                Word.WdBorderType.wdBorderVertical
            };
            foreach (Word.WdBorderType bt in borderTypes)
            {
                try
                {
                    Word.Border b = table.Borders[bt];
                    b.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
                    b.LineWidth = Word.WdLineWidth.wdLineWidth050pt;
                    b.Color = Word.WdColor.wdColorBlack;
                }
                catch
                {
                    // Bỏ qua với bảng 1 hàng / 1 cột không có viền trong
                }
            }

            // Phông chữ và giãn dòng trong toàn bảng
            table.Range.Font.Name = fontFamily;
            table.Range.Font.Size = fontSizePt;
            table.Range.Font.Color = Word.WdColor.wdColorBlack;

            foreach (Word.Paragraph p in table.Range.Paragraphs)
            {
                p.FirstLineIndent = 0f;
                p.LeftIndent = 0f;
                p.RightIndent = 0f;
                p.SpaceBefore = 2f;
                p.SpaceAfter = 2f;
                p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
            }

            // Không cho tách đôi 1 hàng sang 2 trang
            try
            {
                table.Rows.AllowBreakAcrossPages = 0;
            }
            catch
            {
                // Bỏ qua nếu có ô gộp dọc phức tạp
            }

            // Lặp dòng tiêu đề đầu tiên khi bảng dài sang trang sau + in đậm, căn giữa
            try
            {
                if (table.Rows.Count >= 1)
                {
                    Word.Row headerRow = table.Rows[1];
                    headerRow.HeadingFormat = -1;
                    headerRow.AllowBreakAcrossPages = 0;
                    headerRow.Range.Font.Bold = -1;
                    headerRow.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    foreach (Word.Cell cell in headerRow.Cells)
                    {
                        cell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                    }
                }
            }
            catch
            {
                // Trường hợp bảng có ô gộp dọc ở cột đầu làm Rows[1] không truy cập trực tiếp được
            }
        }

        /// <summary>
        /// Chống rớt trang "mồ côi" khung Nơi nhận &amp; Chữ ký:
        /// khóa chặt khung chữ ký không bị tách đôi, dính liền 1–2 đoạn cuối với khung chữ ký,
        /// và co nhẹ giãn dòng trong giới hạn hợp lệ của NĐ 30 / HD 05 nếu khung chữ ký đang nằm trơ trọi ở trang cuối.
        /// </summary>
        public string PreventOrphanSignature(Word.Document doc, DocumentStandard standard)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Chống rớt trang khung Chữ ký");
            try
            {
                int pagesBefore = doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);

                // Xác định khung chữ ký ở cuối văn bản (bảng 2 cột không viền hoặc 3–5 đoạn cuối)
                Word.Table sigTable = FindSignatureTableAtDocumentEnd(doc);
                int sigStartPos = -1;
                int lastBodyParaIndex = -1;

                if (sigTable != null)
                {
                    try
                    {
                        sigTable.Rows.AllowBreakAcrossPages = 0;
                    }
                    catch
                    {
                        // Bỏ qua nếu bảng có ô gộp
                    }

                    foreach (Word.Paragraph p in sigTable.Range.Paragraphs)
                    {
                        p.KeepTogether = -1;
                    }

                    sigStartPos = sigTable.Range.Start;
                    lastBodyParaIndex = FindPrecedingBodyParagraphsAndGlue(doc, sigStartPos, countToGlue: 2);
                }
                else
                {
                    // Tài liệu không dùng bảng chữ ký -> khóa 4 đoạn không rỗng cuối cùng đi liền nhau
                    var tailParas = new List<Word.Paragraph>();
                    for (int i = doc.Paragraphs.Count; i >= 1 && tailParas.Count < 5; i--)
                    {
                        Word.Paragraph p = doc.Paragraphs[i];
                        string txt = (p.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                        if (!string.IsNullOrEmpty(txt))
                        {
                            tailParas.Add(p);
                        }
                    }

                    // tailParas[0] là dòng cuối nhất (tên người ký); khóa các dòng phía trên nó KeepWithNext = -1
                    for (int k = 0; k < tailParas.Count; k++)
                    {
                        tailParas[k].KeepTogether = -1;
                        if (k > 0)
                        {
                            tailParas[k].KeepWithNext = -1;
                        }
                    }

                    if (tailParas.Count > 0)
                    {
                        sigStartPos = tailParas[tailParas.Count - 1].Range.Start;
                    }
                }

                // Kiểm tra xem khung chữ ký có đang bị rớt trơ trọi sang trang cuối hay không
                int pagesAfterLock = doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
                bool tightened = false;

                if (pagesAfterLock > 1 && sigStartPos >= 0 && IsSignatureOrphanOnLastPage(doc, sigStartPos, lastBodyParaIndex, pagesAfterLock))
                {
                    // Co nhẹ giãn dòng / giãn đoạn trong đúng phạm vi cho phép của quy chuẩn
                    LineSpacingOptions[] steps = standard == DocumentStandard.HuongDan05Vptw
                        ? new[]
                        {
                            new LineSpacingOptions { Mode = LineSpacingMode.Exactly, LineSpacingValue = 18.5, SpaceBeforePt = 4, SpaceAfterPt = 4 },
                            new LineSpacingOptions { Mode = LineSpacingMode.Exactly, LineSpacingValue = 18.0, SpaceBeforePt = 3, SpaceAfterPt = 3 }
                        }
                        : new[]
                        {
                            new LineSpacingOptions { Mode = LineSpacingMode.Multiple, LineSpacingValue = 1.08, SpaceBeforePt = 4, SpaceAfterPt = 4 },
                            new LineSpacingOptions { Mode = LineSpacingMode.Multiple, LineSpacingValue = 1.0, SpaceBeforePt = 3, SpaceAfterPt = 3 }
                        };

                    foreach (LineSpacingOptions step in steps)
                    {
                        TightenBodyParagraphsBeforePosition(doc, sigStartPos, step);
                        tightened = true;
                        int newPages = doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
                        if (newPages < pagesAfterLock)
                        {
                            return $"Đã kéo gọn khung Chữ ký lên trang trên ({pagesAfterLock} trang → {newPages} trang) và khóa dính với đoạn cuối văn bản (vẫn đúng giới hạn quy chuẩn).";
                        }
                    }
                }

                int pagesFinal = doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
                if (tightened)
                {
                    return $"Đã khóa chặt khung Chữ ký với đoạn cuối và tối ưu giãn dòng (hiện {pagesFinal} trang; nếu văn bản vẫn dài hơn 1 trang, bạn có thể rút gọn nhẹ 1–2 dòng nội dung).";
                }

                return sigTable != null
                    ? $"Đã khóa chặt bảng Nơi nhận & Chữ ký không bị tách đôi và gắn liền với đoạn nội dung cuối cùng (tổng {pagesFinal} trang; trước đó {pagesBefore} trang)."
                    : $"Đã khóa liền khối các dòng chữ ký cuối văn bản để không bị rớt trang lẻ (tổng {pagesFinal} trang).";
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        private static Word.Table FindSignatureTableAtDocumentEnd(Word.Document doc)
        {
            if (doc.Tables == null || doc.Tables.Count == 0)
            {
                return null;
            }

            Word.Table lastTable = doc.Tables[doc.Tables.Count];
            try
            {
                string descr = lastTable.Descr ?? string.Empty;
                if (descr.StartsWith("V-DOCX-IMAGE", StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }

                // Bảng chữ ký thường ở gần cuối tài liệu và không viền (hoặc 2 cột chứa "Nơi nhận" / "TM." / "T/M")
                int remainingChars = doc.Content.End - lastTable.Range.End;
                string txt = lastTable.Range.Text ?? string.Empty;
                bool looksLikeSig =
                    lastTable.Borders.Enable == 0 ||
                    txt.IndexOf("Nơi nhận", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    txt.IndexOf("Ký và ghi rõ", StringComparison.OrdinalIgnoreCase) >= 0;

                if (remainingChars <= 120 && looksLikeSig)
                {
                    return lastTable;
                }
            }
            catch
            {
                // Bỏ qua nếu không kiểm tra được
            }

            return null;
        }

        private static int FindPrecedingBodyParagraphsAndGlue(Word.Document doc, int beforePos, int countToGlue)
        {
            int glued = 0;
            int lastFoundIndex = -1;
            bool hasTables = doc.Tables.Count > 0;

            for (int i = doc.Paragraphs.Count; i >= 1 && glued < countToGlue; i--)
            {
                Word.Paragraph para = doc.Paragraphs[i];
                if (para.Range.Start >= beforePos)
                {
                    continue;
                }

                if (hasTables && IsRangeInTable(para.Range))
                {
                    break;
                }

                string clean = (para.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                if (string.IsNullOrEmpty(clean))
                {
                    // Dòng trống đệm ngay trước bảng chữ ký cũng giữ dính với bảng
                    para.KeepWithNext = -1;
                    continue;
                }

                para.KeepWithNext = -1;
                para.KeepTogether = -1;
                if (lastFoundIndex < 0)
                {
                    lastFoundIndex = i;
                }
                glued++;
            }

            return lastFoundIndex;
        }

        private static bool IsSignatureOrphanOnLastPage(Word.Document doc, int sigStartPos, int lastBodyParaIndex, int totalPages)
        {
            try
            {
                Word.Range sigRange = doc.Range(sigStartPos, Math.Min(sigStartPos + 1, doc.Content.End));
                int sigPage = (int)sigRange.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber];
                if (sigPage < totalPages)
                {
                    return false;
                }

                // Kiểm tra đoạn văn bản trước đó vài đoạn có nằm ở trang trước hay không
                if (lastBodyParaIndex > 2)
                {
                    Word.Paragraph earlierPara = doc.Paragraphs[Math.Max(1, lastBodyParaIndex - 2)];
                    int earlierPage = (int)earlierPara.Range.Information[Word.WdInformation.wdActiveEndAdjustedPageNumber];
                    return earlierPage < sigPage;
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void TightenBodyParagraphsBeforePosition(Word.Document doc, int beforePos, LineSpacingOptions step)
        {
            bool hasTables = doc.Tables.Count > 0;
            foreach (Word.Paragraph para in doc.Paragraphs)
            {
                if (para.Range.Start >= beforePos)
                {
                    break;
                }

                Word.Range range = para.Range;
                if (hasTables && IsRangeInTable(range))
                {
                    continue;
                }

                if (range.InlineShapes != null && range.InlineShapes.Count > 0)
                {
                    continue;
                }

                string clean = (range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                if (string.IsNullOrEmpty(clean))
                {
                    continue;
                }

                ApplyParagraphLineSpacing(doc, para, step);
            }
        }

        /// <summary>
        /// Chèn nhanh khung dấu Độ khẩn (KHẨN, THƯỢNG KHẨN, HỎA TỐC), Độ mật (MẬT, TỐI MẬT, TUYỆT MẬT)
        /// hoặc tiêu đề trang PHỤ LỤC chuẩn thể thức NĐ 30 &amp; 05-HD/VPTW.
        /// </summary>
        public void InsertDocumentStamp(Word.Document doc, DocumentStandard standard, DocumentStampType stampType)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            FormatProfile profile = FormatProfiles.Get(standard);
            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Chèn dấu Độ khẩn / Độ mật / Phụ lục");
            try
            {
                Word.Range anchor = (app.Selection != null && app.Selection.Range != null)
                    ? app.Selection.Range.Duplicate
                    : doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                anchor.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                if (stampType == DocumentStampType.PhuLuc)
                {
                    if (anchor.Start > 1)
                    {
                        anchor.InsertBreak(Word.WdBreakType.wdPageBreak);
                        anchor = app.Selection != null && app.Selection.Range != null
                            ? app.Selection.Range.Duplicate
                            : doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                        anchor.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    }

                    string[] lines =
                    {
                        "PHỤ LỤC",
                        "[TÊN PHỤ LỤC]",
                        "(Kèm theo ... số ... ngày ... tháng ... năm ... của ...)",
                        ""
                    };
                    string joined = string.Join("\r", lines);
                    anchor.Text = joined;

                    int idx = 0;
                    foreach (Word.Paragraph p in anchor.Paragraphs)
                    {
                        p.Range.Font.Name = profile.FontFamily;
                        p.Range.Font.Color = Word.WdColor.wdColorBlack;
                        p.LeftIndent = 0f;
                        p.RightIndent = 0f;
                        p.FirstLineIndent = 0f;
                        p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

                        if (idx == 0)
                        {
                            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                            p.SpaceBefore = 0f;
                            p.SpaceAfter = 2f;
                            p.Range.Font.Size = 14f;
                            p.Range.Font.Bold = -1;
                            p.Range.Font.Italic = 0;
                        }
                        else if (idx == 1)
                        {
                            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                            p.SpaceBefore = 0f;
                            p.SpaceAfter = 4f;
                            p.Range.Font.Size = 14f;
                            p.Range.Font.Bold = -1;
                            p.Range.Font.Italic = 0;
                        }
                        else if (idx == 2)
                        {
                            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                            p.SpaceBefore = 0f;
                            p.SpaceAfter = 12f;
                            p.Range.Font.Size = (float)profile.BodyFontSizeMinPt;
                            p.Range.Font.Bold = 0;
                            p.Range.Font.Italic = -1;
                        }
                        else
                        {
                            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                            p.FirstLineIndent = (float)FormatProfiles.MmToPoints(profile.FirstLineIndentMm);
                            p.Range.Font.Size = (float)profile.BodyFontSizeMinPt;
                            p.Range.Font.Bold = 0;
                            p.Range.Font.Italic = 0;
                        }
                        idx++;
                    }
                    return;
                }

                // Chèn khung dấu hình chữ nhật viền đỏ cố định (bảng 1x1 không nhảy lung tung)
                string label;
                float boxWidthMm;
                switch (stampType)
                {
                    case DocumentStampType.Khan:
                        label = "KHẨN";
                        boxWidthMm = 32f;
                        break;
                    case DocumentStampType.ThuongKhan:
                        label = "THƯỢNG KHẨN";
                        boxWidthMm = 48f;
                        break;
                    case DocumentStampType.HoaToc:
                        label = "HỎA TỐC";
                        boxWidthMm = 38f;
                        break;
                    case DocumentStampType.Mat:
                        label = "MẬT";
                        boxWidthMm = 30f;
                        break;
                    case DocumentStampType.ToiMat:
                        label = "TỐI MẬT";
                        boxWidthMm = 38f;
                        break;
                    default:
                        label = "TUYỆT MẬT";
                        boxWidthMm = 44f;
                        break;
                }

                Word.Table stampTable = doc.Tables.Add(anchor, 1, 1);
                stampTable.AllowAutoFit = false;
                stampTable.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                stampTable.PreferredWidth = (float)FormatProfiles.MmToPoints(boxWidthMm);
                stampTable.TopPadding = 3f;
                stampTable.BottomPadding = 3f;
                stampTable.LeftPadding = 6f;
                stampTable.RightPadding = 6f;
                try { stampTable.Descr = "V-DOCX-STAMP"; } catch { }

                Word.WdBorderType[] outerBorders =
                {
                    Word.WdBorderType.wdBorderTop,
                    Word.WdBorderType.wdBorderBottom,
                    Word.WdBorderType.wdBorderLeft,
                    Word.WdBorderType.wdBorderRight
                };
                foreach (Word.WdBorderType bt in outerBorders)
                {
                    Word.Border b = stampTable.Borders[bt];
                    b.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
                    b.LineWidth = Word.WdLineWidth.wdLineWidth150pt;
                    b.Color = Word.WdColor.wdColorRed;
                }

                Word.Cell cell = stampTable.Cell(1, 1);
                cell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
                cell.Range.Text = label;
                cell.Range.Font.Name = profile.FontFamily;
                cell.Range.Font.Size = 14f;
                cell.Range.Font.Bold = -1;
                cell.Range.Font.Italic = 0;
                cell.Range.Font.Color = Word.WdColor.wdColorRed;
                foreach (Word.Paragraph p in cell.Range.Paragraphs)
                {
                    p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    p.FirstLineIndent = 0f;
                    p.LeftIndent = 0f;
                    p.RightIndent = 0f;
                    p.SpaceBefore = 0f;
                    p.SpaceAfter = 0f;
                    p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                }
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        /// <summary>
        /// Chèn 1 hoặc nhiều hình ảnh ở chế độ Cố định (InlineShape trong dòng hoặc trong bảng khóa không viền 1–2 cột),
        /// tự đặt giãn dòng Single (không bị cắt ảnh dưới chuẩn 05-HD/VPTW), giữ tỷ lệ khung hình, nhúng ảnh vào file .docx
        /// và khóa dính chú thích bên dưới để hình ảnh và văn bản tuyệt đối không bị nhảy lung tung.
        /// </summary>
        public int InsertLockedImages(Word.Document doc, DocumentStandard standard, LockedImageOptions options)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }
            if (options == null || options.ImagePaths == null || options.ImagePaths.Count == 0)
            {
                return 0;
            }

            var validPaths = new List<string>();
            foreach (string path in options.ImagePaths)
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                {
                    validPaths.Add(path);
                }
            }

            if (validPaths.Count == 0)
            {
                return 0;
            }

            FormatProfile profile = FormatProfiles.Get(standard);
            int cols = options.ColumnsPerRow == 2 && validPaths.Count >= 2 ? 2 : 1;
            float widthRatio = (float)Clamp(options.WidthPercent, 30, 100) / 100f;
            float printableWidthPt = GetPrintablePageWidthPt(doc);
            float maxHeightPt = GetPrintablePageHeightPt(doc) * 0.65f;

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Chèn hình ảnh cố định");
            try
            {
                Word.Range anchor = (app.Selection != null && app.Selection.Range != null)
                    ? app.Selection.Range.Duplicate
                    : doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                anchor.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                int rows = (int)Math.Ceiling((double)validPaths.Count / cols);
                Word.Table grid = doc.Tables.Add(anchor, rows, cols);
                grid.Borders.Enable = 0;
                grid.AllowAutoFit = false;
                grid.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                grid.PreferredWidth = printableWidthPt;
                grid.TopPadding = 4f;
                grid.BottomPadding = 4f;
                grid.LeftPadding = 4f;
                grid.RightPadding = 4f;
                try { grid.Descr = "V-DOCX-IMAGE-GRID"; } catch { }

                float colWidthPt = printableWidthPt / cols;
                for (int c = 1; c <= cols; c++)
                {
                    grid.Columns[c].PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;
                    grid.Columns[c].PreferredWidth = colWidthPt;
                }

                try
                {
                    grid.Rows.AllowBreakAcrossPages = 0;
                }
                catch
                {
                    // Bỏ qua nếu không đặt được
                }

                float maxImageWidthPt = Math.Max(60f, (colWidthPt - 10f) * widthRatio);
                string baseCaption = (options.CaptionText ?? string.Empty).Trim();

                int inserted = 0;
                for (int i = 0; i < validPaths.Count; i++)
                {
                    int r = (i / cols) + 1;
                    int c = (i % cols) + 1;
                    Word.Cell cell = grid.Cell(r, c);
                    cell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
                    cell.Range.Text = string.Empty;

                    Word.Paragraph imgPara = cell.Range.Paragraphs[1];
                    FormatImageHostParagraph(imgPara, keepWithNext: options.AddCaption);

                    Word.Range picRange = imgPara.Range.Duplicate;
                    picRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);

                    object linkToFile = false;
                    object saveWithDocument = true;
                    object targetRange = picRange;
                    Word.InlineShape pic = doc.InlineShapes.AddPicture(validPaths[i], ref linkToFile, ref saveWithDocument, ref targetRange);
                    ScaleInlineImageSafely(pic, maxImageWidthPt, maxHeightPt);

                    // Đảm bảo lại giãn dòng Single sau khi Word vừa chèn ảnh
                    FormatImageHostParagraph(imgPara, keepWithNext: options.AddCaption);

                    if (options.AddCaption)
                    {
                        string captionLine = BuildCaptionText(baseCaption, i + 1, validPaths.Count);
                        Word.Range endOfCell = doc.Range(cell.Range.End - 1, cell.Range.End - 1);
                        endOfCell.InsertBefore("\r" + captionLine);

                        Word.Paragraph capPara = cell.Range.Paragraphs[cell.Range.Paragraphs.Count];
                        capPara.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        capPara.FirstLineIndent = 0f;
                        capPara.LeftIndent = 0f;
                        capPara.RightIndent = 0f;
                        capPara.SpaceBefore = 3f;
                        capPara.SpaceAfter = 4f;
                        capPara.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        capPara.KeepTogether = -1;
                        capPara.Range.Font.Name = profile.FontFamily;
                        capPara.Range.Font.Size = standard == DocumentStandard.HuongDan05Vptw ? 13f : 12f;
                        capPara.Range.Font.Italic = -1;
                        capPara.Range.Font.Bold = 0;
                        capPara.Range.Font.Color = Word.WdColor.wdColorBlack;
                    }

                    inserted++;
                }

                // Đưa con trỏ xuống ngay sau bảng ảnh để người dùng gõ tiếp tự nhiên
                Word.Range afterGrid = doc.Range(grid.Range.End, grid.Range.End);
                afterGrid.InsertParagraphAfter();
                Word.Range nextPos = doc.Range(grid.Range.End + 1, grid.Range.End + 1);
                nextPos.Select();

                return inserted;
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        /// <summary>
        /// Quét toàn bộ tài liệu: chuyển mọi ảnh đang trôi nổi (Floating Shape) về chế độ cố định Inline With Text,
        /// đặt giãn dòng Single (hết lỗi ảnh bị cắt mất nửa đầu), căn giữa và thu gọn ảnh tràn lề.
        /// </summary>
        public (int ConvertedFloating, int FixedInline) LockAllExistingImages(Word.Document doc)
        {
            if (doc == null)
            {
                throw new ArgumentNullException(nameof(doc));
            }

            float printableWidthPt = GetPrintablePageWidthPt(doc);
            float maxHeightPt = GetPrintablePageHeightPt(doc) * 0.75f;

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;
            int convertedFloating = 0;
            int fixedInline = 0;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Cố định toàn bộ hình ảnh trong văn bản");
            try
            {
                // Bước 1: Chuyển tất cả ảnh trôi nổi (Shapes dạng Picture) thành InlineShape
                for (int i = doc.Shapes.Count; i >= 1; i--)
                {
                    try
                    {
                        Word.Shape shape = doc.Shapes[i];
                        if (shape.Type == OfficeCore.MsoShapeType.msoPicture ||
                            shape.Type == OfficeCore.MsoShapeType.msoLinkedPicture)
                        {
                            shape.ConvertToInlineShape();
                            convertedFloating++;
                        }
                    }
                    catch
                    {
                        // Bỏ qua các đối tượng vẽ/khung không hỗ trợ chuyển đổi
                    }
                }

                // Bước 2: Cố định giãn dòng Single, căn giữa và giới hạn chiều rộng hợp lệ cho mọi InlineShape
                foreach (Word.InlineShape inline in doc.InlineShapes)
                {
                    try
                    {
                        inline.LockAspectRatio = OfficeCore.MsoTriState.msoTrue;

                        bool inTable = IsRangeInTable(inline.Range);
                        if (!inTable && inline.Width > printableWidthPt)
                        {
                            ScaleInlineImageSafely(inline, printableWidthPt * 0.95f, maxHeightPt);
                        }
                        else if (inline.Height > maxHeightPt)
                        {
                            ScaleInlineImageSafely(inline, inline.Width, maxHeightPt);
                        }

                        if (inline.Range != null && inline.Range.Paragraphs.Count > 0)
                        {
                            Word.Paragraph hostPara = inline.Range.Paragraphs[1];
                            FormatImageHostParagraph(hostPara, keepWithNext: false);
                        }

                        fixedInline++;
                    }
                    catch
                    {
                        // Bỏ qua đối tượng InlineShape không phải ảnh thường (biểu đồ/OLE đặc biệt)
                    }
                }

                return (convertedFloating, fixedInline);
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        private static void FormatImageHostParagraph(Word.Paragraph para, bool keepWithNext)
        {
            para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            para.FirstLineIndent = 0f;
            para.LeftIndent = 0f;
            para.RightIndent = 0f;
            para.CharacterUnitFirstLineIndent = 0f;
            para.CharacterUnitLeftIndent = 0f;
            para.CharacterUnitRightIndent = 0f;
            para.SpaceBefore = 4f;
            para.SpaceAfter = 2f;
            para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
            para.KeepTogether = -1;
            para.KeepWithNext = keepWithNext ? -1 : 0;
        }

        private static void ScaleInlineImageSafely(Word.InlineShape pic, float targetWidthPt, float maxHeightPt)
        {
            pic.LockAspectRatio = OfficeCore.MsoTriState.msoTrue;
            if (pic.Width > 0f && targetWidthPt > 20f)
            {
                pic.Width = targetWidthPt;
            }
            if (pic.Height > maxHeightPt && maxHeightPt > 40f)
            {
                pic.Height = maxHeightPt;
            }
        }

        private static string BuildCaptionText(string baseCaption, int index, int total)
        {
            if (string.IsNullOrWhiteSpace(baseCaption))
            {
                return $"Hình {index}";
            }

            if (total > 1)
            {
                return $"Hình {index}. {baseCaption}";
            }

            return baseCaption.StartsWith("Hình", StringComparison.OrdinalIgnoreCase)
                ? baseCaption
                : $"Hình 1. {baseCaption}";
        }

        private static float GetPrintablePageWidthPt(Word.Document doc)
        {
            try
            {
                Word.PageSetup ps = doc.Sections[1].PageSetup;
                float width = ps.PageWidth - ps.LeftMargin - ps.RightMargin;
                return width > 100f ? width : 453f;
            }
            catch
            {
                return 453f;
            }
        }

        private static float GetPrintablePageHeightPt(Word.Document doc)
        {
            try
            {
                Word.PageSetup ps = doc.Sections[1].PageSetup;
                float height = ps.PageHeight - ps.TopMargin - ps.BottomMargin;
                return height > 150f ? height : 700f;
            }
            catch
            {
                return 700f;
            }
        }

        internal static void ApplyParagraphLineSpacing(Word.Document doc, Word.Paragraph para, LineSpacingOptions options)
        {
            para.SpaceBefore = (float)Math.Max(0.0, options.SpaceBeforePt);
            para.SpaceAfter = (float)Math.Max(0.0, options.SpaceAfterPt);

            switch (options.Mode)
            {
                case LineSpacingMode.Exactly:
                    para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                    para.LineSpacing = (float)Math.Max(1.0, options.LineSpacingValue);
                    break;

                case LineSpacingMode.AtLeast:
                    para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceAtLeast;
                    para.LineSpacing = (float)Math.Max(1.0, options.LineSpacingValue);
                    break;

                default:
                    para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                    para.LineSpacing = doc.Application.LinesToPoints((float)Math.Max(0.5, options.LineSpacingValue));
                    break;
            }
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

        private static void NormalizeStylesAndParagraphs(Word.Document doc, FormatProfile profile, AgencySettings settings)
        {
            double targetBodySize = profile.Standard == DocumentStandard.HuongDan05Vptw
                ? Clamp(settings.HuongDan05BodyFontSizePt, profile.BodyFontSizeMinPt, profile.BodyFontSizeMaxPt)
                : Clamp(settings.NghiDinh30BodyFontSizePt, profile.BodyFontSizeMinPt, profile.BodyFontSizeMaxPt);

            LineSpacingOptions spacing = FormatProfiles.GetDefaultLineSpacing(profile.Standard, settings);
            bool hasTables = doc.Tables.Count > 0;

            // 1. Chuẩn hóa Normal style mặc định
            Word.Style normalStyle = doc.Styles[Word.WdBuiltinStyle.wdStyleNormal];
            normalStyle.Font.Name = profile.FontFamily;
            normalStyle.Font.Size = (float)targetBodySize;
            normalStyle.Font.Color = Word.WdColor.wdColorBlack;

            // Đưa toàn bộ văn bản về font Times New Roman, màu đen
            doc.Content.Font.Name = profile.FontFamily;
            doc.Content.Font.Color = Word.WdColor.wdColorBlack;

            // 2. Đọc nhanh toàn bộ đoạn 1 lượt O(N) để tự nhận diện cấu trúc văn bản đã đánh sẵn
            var paraList = new List<Word.Paragraph>();
            var paraTexts = new List<string>();
            var paraInTable = new List<bool>();

            foreach (Word.Paragraph p in doc.Paragraphs)
            {
                Word.Range r = p.Range;
                bool inTable = hasTables && IsRangeInTable(r);
                string clean = (r.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                paraList.Add(p);
                paraTexts.Add(clean);
                paraInTable.Add(inTable);
            }

            DetectedParagraphRole[] roles = DocumentAutoDetector.ClassifyParagraphs(paraTexts, paraInTable);
            float indentPt = (float)FormatProfiles.MmToPoints(profile.FirstLineIndentMm);

            // 3. Duyệt từ cuối lên đầu để xóa dòng trống dư thừa an toàn và áp dụng đúng thể thức từng vai trò đoạn
            int consecutiveEmpty = 0;
            for (int idx = paraList.Count - 1; idx >= 0; idx--)
            {
                Word.Paragraph para = paraList[idx];
                Word.Range range = para.Range;
                DetectedParagraphRole role = roles[idx];

                if (role == DetectedParagraphRole.InTable)
                {
                    consecutiveEmpty = 0;
                    continue;
                }

                // Bảo vệ đoạn chứa hình ảnh: luôn giữ giãn dòng Single và căn giữa (không bị Exactly 18pt cắt ảnh)
                if (range.InlineShapes != null && range.InlineShapes.Count > 0)
                {
                    consecutiveEmpty = 0;
                    FormatImageHostParagraph(para, keepWithNext: false);
                    continue;
                }

                if (role == DetectedParagraphRole.Empty)
                {
                    consecutiveEmpty++;
                    if (consecutiveEmpty >= 2 && doc.Paragraphs.Count > 1)
                    {
                        range.Delete();
                    }
                    continue;
                }

                consecutiveEmpty = 0;
                string clean = paraTexts[idx];

                switch (role)
                {
                    case DetectedParagraphRole.HeaderStandalone:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 0f;
                        para.SpaceAfter = 2f;
                        if (clean.IndexOf("ĐẢNG CỘNG SẢN VIỆT NAM", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            range.Font.Size = (float)profile.RightTitleFontSizePt;
                            range.Font.Bold = -1;
                            range.Font.Italic = 0;
                        }
                        else if (clean.IndexOf("CỘNG HÒA XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                 clean.IndexOf("CỘNG HOÀ XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            range.Font.Size = (float)profile.RightTitleFontSizePt;
                            range.Font.Bold = -1;
                            range.Font.Italic = 0;
                        }
                        else if (clean.IndexOf("Độc lập - Tự do - Hạnh phúc", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            range.Font.Size = (float)profile.RightSubtitleFontSizePt;
                            range.Font.Bold = -1;
                            range.Font.Italic = 0;
                        }
                        else if (clean.IndexOf(", ngày ", StringComparison.OrdinalIgnoreCase) > 0)
                        {
                            range.Font.Size = (float)profile.DateLineFontSizePt;
                            range.Font.Bold = 0;
                            range.Font.Italic = -1;
                        }
                        else
                        {
                            range.Font.Size = (float)profile.DocumentNumberFontSizePt;
                        }
                        break;

                    case DetectedParagraphRole.DocumentTypeTitle:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 12f;
                        para.SpaceAfter = 2f;
                        range.Font.Size = (float)profile.DocumentTypeTitleFontSizePt;
                        range.Font.Bold = -1;
                        range.Font.Italic = 0;
                        break;

                    case DetectedParagraphRole.DocumentSummary:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 0f;
                        para.SpaceAfter = 6f;
                        range.Font.Size = (float)profile.DocumentSummaryFontSizePt;
                        range.Font.Bold = -1;
                        range.Font.Italic = 0;
                        break;

                    case DetectedParagraphRole.SeparatorRule:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 0f;
                        para.SpaceAfter = 6f;
                        break;

                    case DetectedParagraphRole.Salutation:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 6f;
                        para.SpaceAfter = 8f;
                        range.Font.Size = (float)targetBodySize;
                        range.Font.Bold = 0;
                        range.Font.Italic = 0;
                        if (profile.Standard == DocumentStandard.HuongDan05Vptw)
                        {
                            int colonIdx = clean.IndexOf(':');
                            if (colonIdx > 0)
                            {
                                try
                                {
                                    Word.Range prefixRange = doc.Range(range.Start, Math.Min(range.End - 1, range.Start + colonIdx + 1));
                                    prefixRange.Font.Italic = -1;
                                }
                                catch { }
                            }
                        }
                        break;

                    case DetectedParagraphRole.LegalBasis:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                        para.FirstLineIndent = indentPt;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        range.Font.Size = (float)targetBodySize;
                        range.Font.Bold = 0;
                        range.Font.Italic = profile.Standard == DocumentStandard.NghiDinh30 ? -1 : 0;
                        ApplyParagraphLineSpacing(doc, para, spacing);
                        break;

                    case DetectedParagraphRole.CenteredDecisionKeyword:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 6f;
                        para.SpaceAfter = 6f;
                        range.Font.Size = (float)targetBodySize;
                        range.Font.Bold = -1;
                        range.Font.Italic = 0;
                        break;

                    case DetectedParagraphRole.SectionHeading:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                        para.FirstLineIndent = indentPt;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        range.Font.Size = (float)targetBodySize;
                        range.Font.Bold = -1;
                        range.Font.Italic = 0;
                        ApplyParagraphLineSpacing(doc, para, spacing);
                        break;

                    case DetectedParagraphRole.ArticleHeading:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                        para.FirstLineIndent = indentPt;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        range.Font.Size = (float)targetBodySize;
                        range.Font.Italic = 0;
                        ApplyParagraphLineSpacing(doc, para, spacing);
                        int dotIdx = clean.IndexOf('.');
                        if (dotIdx > 0)
                        {
                            try
                            {
                                Word.Range artPrefix = doc.Range(range.Start, Math.Min(range.End - 1, range.Start + dotIdx + 1));
                                artPrefix.Font.Bold = -1;
                            }
                            catch { }
                        }
                        break;

                    case DetectedParagraphRole.RecipientsHeading:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 6f;
                        para.SpaceAfter = 2f;
                        range.Font.Size = (float)profile.RecipientsHeadingFontSizePt;
                        range.Font.Bold = profile.RecipientsHeadingBold ? -1 : 0;
                        range.Font.Italic = profile.RecipientsHeadingItalic ? -1 : 0;
                        range.Font.Underline = profile.RecipientsHeadingUnderline
                            ? Word.WdUnderline.wdUnderlineSingle
                            : Word.WdUnderline.wdUnderlineNone;
                        break;

                    case DetectedParagraphRole.RecipientsItem:
                        para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                        para.FirstLineIndent = 0f;
                        para.LeftIndent = 0f;
                        para.RightIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 0f;
                        para.SpaceAfter = 1f;
                        range.Font.Size = (float)profile.RecipientsItemFontSizePt;
                        range.Font.Bold = 0;
                        range.Font.Italic = 0;
                        break;

                    case DetectedParagraphRole.SignerAuthorityOrTitle:
                        if (para.Alignment != Word.WdParagraphAlignment.wdAlignParagraphRight)
                        {
                            para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        }
                        para.FirstLineIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 2f;
                        para.SpaceAfter = 2f;
                        bool isAuthority = clean.StartsWith("TM.", StringComparison.OrdinalIgnoreCase) ||
                                           clean.StartsWith("T/M", StringComparison.OrdinalIgnoreCase) ||
                                           clean.StartsWith("KT.", StringComparison.OrdinalIgnoreCase) ||
                                           clean.StartsWith("K/T", StringComparison.OrdinalIgnoreCase) ||
                                           clean.StartsWith("TL.", StringComparison.OrdinalIgnoreCase) ||
                                           clean.StartsWith("T/L", StringComparison.OrdinalIgnoreCase) ||
                                           clean.StartsWith("TUQ.", StringComparison.OrdinalIgnoreCase);
                        range.Font.Size = (float)(isAuthority ? profile.SignerAuthorityFontSizePt : profile.SignerTitleFontSizePt);
                        range.Font.Bold = (isAuthority || profile.SignerTitleBold) ? -1 : 0;
                        range.Font.Italic = 0;
                        break;

                    case DetectedParagraphRole.SignerName:
                        if (para.Alignment != Word.WdParagraphAlignment.wdAlignParagraphRight)
                        {
                            para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        }
                        para.FirstLineIndent = 0f;
                        para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        para.SpaceBefore = 0f;
                        para.SpaceAfter = 0f;
                        range.Font.Size = (float)profile.SignerNameFontSizePt;
                        range.Font.Bold = -1;
                        range.Font.Italic = 0;
                        break;

                    default:
                        // Nếu người dùng đã chủ ý căn giữa một dòng tiêu đề ngắn (như tên chương, phụ lục) thì giữ căn giữa & Single
                        if (para.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter && clean.Length <= 120)
                        {
                            para.FirstLineIndent = 0f;
                            para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                            range.Font.Size = (float)targetBodySize;
                        }
                        else
                        {
                            para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                            para.FirstLineIndent = indentPt;
                            para.LeftIndent = 0f;
                            para.RightIndent = 0f;
                            range.Font.Size = (float)targetBodySize;
                            ApplyParagraphLineSpacing(doc, para, spacing);
                        }
                        break;
                }
            }

            // 4. Chuẩn hóa bảng Quốc hiệu/Tiêu đề và bảng Nơi nhận/Chữ ký nếu văn bản đã đánh sẵn trong bảng 2 cột
            if (hasTables)
            {
                FormatExistingHeaderAndSignatureTables(doc, profile);
            }
        }

        private static void FormatExistingHeaderAndSignatureTables(Word.Document doc, FormatProfile profile)
        {
            if (doc.Tables == null || doc.Tables.Count == 0)
            {
                return;
            }

            // Bảng đầu trang (Quốc hiệu / ĐẢNG CỘNG SẢN VIỆT NAM)
            try
            {
                Word.Table first = doc.Tables[1];
                if (first.Rows.Count == 1 && first.Columns.Count == 2 && first.Range.Start <= 25)
                {
                    string txt = first.Range.Text ?? string.Empty;
                    if (txt.IndexOf("CỘNG HÒA XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        txt.IndexOf("CỘNG HOÀ XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        txt.IndexOf("ĐẢNG CỘNG SẢN", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        txt.IndexOf("Số", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        first.Borders.Enable = 0;
                        foreach (Word.Paragraph p in first.Range.Paragraphs)
                        {
                            string line = (p.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                            if (string.IsNullOrEmpty(line)) continue;

                            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                            p.FirstLineIndent = 0f;
                            p.LeftIndent = 0f;
                            p.RightIndent = 0f;
                            p.SpaceBefore = 0f;
                            p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                            p.Range.Font.Name = profile.FontFamily;
                            p.Range.Font.Color = Word.WdColor.wdColorBlack;

                            if (line.IndexOf("ĐẢNG CỘNG SẢN", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                line.IndexOf("CỘNG HÒA XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                line.IndexOf("CỘNG HOÀ XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                p.Range.Font.Size = (float)profile.RightTitleFontSizePt;
                                p.Range.Font.Bold = -1;
                                p.Range.Font.Italic = 0;
                            }
                            else if (line.IndexOf("Độc lập - Tự do", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                p.Range.Font.Size = (float)profile.RightSubtitleFontSizePt;
                                p.Range.Font.Bold = -1;
                                p.Range.Font.Italic = 0;
                            }
                            else if (line.IndexOf(", ngày ", StringComparison.OrdinalIgnoreCase) > 0)
                            {
                                p.Range.Font.Size = (float)profile.DateLineFontSizePt;
                                p.Range.Font.Bold = 0;
                                p.Range.Font.Italic = -1;
                            }
                            else if (line.StartsWith("Số", StringComparison.OrdinalIgnoreCase))
                            {
                                p.Range.Font.Size = (float)profile.DocumentNumberFontSizePt;
                                p.Range.Font.Bold = 0;
                                p.Range.Font.Italic = 0;
                            }
                            else if (line.StartsWith("V/v", StringComparison.OrdinalIgnoreCase) ||
                                     line.StartsWith("về việc", StringComparison.OrdinalIgnoreCase))
                            {
                                p.Range.Font.Size = (float)profile.CongVanSummaryFontSizePt;
                                p.Range.Font.Bold = 0;
                                p.Range.Font.Italic = profile.CongVanSummaryItalic ? -1 : 0;
                            }
                            else
                            {
                                p.Range.Font.Size = (float)profile.AgencyNameFontSizePt;
                            }
                        }
                    }
                }
            }
            catch
            {
                // Bỏ qua an toàn nếu bảng đầu có ô gộp đặc biệt
            }

            // Bảng cuối trang (Nơi nhận & Chữ ký)
            try
            {
                Word.Table last = doc.Tables[doc.Tables.Count];
                if (last.Rows.Count == 1 && last.Columns.Count == 2)
                {
                    string txt = last.Range.Text ?? string.Empty;
                    if (txt.IndexOf("Nơi nhận", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        last.Borders.Enable = 0;
                        Word.Cell leftCell = last.Cell(1, 1);
                        foreach (Word.Paragraph p in leftCell.Range.Paragraphs)
                        {
                            string line = (p.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                            if (string.IsNullOrEmpty(line)) continue;

                            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                            p.FirstLineIndent = 0f;
                            p.LeftIndent = 0f;
                            p.RightIndent = 0f;
                            p.SpaceBefore = 0f;
                            p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                            p.Range.Font.Name = profile.FontFamily;
                            p.Range.Font.Color = Word.WdColor.wdColorBlack;

                            if (line.StartsWith("Nơi nhận", StringComparison.OrdinalIgnoreCase))
                            {
                                p.Range.Font.Size = (float)profile.RecipientsHeadingFontSizePt;
                                p.Range.Font.Bold = profile.RecipientsHeadingBold ? -1 : 0;
                                p.Range.Font.Italic = profile.RecipientsHeadingItalic ? -1 : 0;
                                p.Range.Font.Underline = profile.RecipientsHeadingUnderline
                                    ? Word.WdUnderline.wdUnderlineSingle
                                    : Word.WdUnderline.wdUnderlineNone;
                            }
                            else
                            {
                                p.Range.Font.Size = (float)profile.RecipientsItemFontSizePt;
                                p.Range.Font.Bold = 0;
                                p.Range.Font.Italic = 0;
                            }
                        }

                        Word.Cell rightCell = last.Cell(1, 2);
                        foreach (Word.Paragraph p in rightCell.Range.Paragraphs)
                        {
                            string line = (p.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                            p.FirstLineIndent = 0f;
                            p.LeftIndent = 0f;
                            p.RightIndent = 0f;
                            p.SpaceBefore = 0f;
                            p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                            p.Range.Font.Name = profile.FontFamily;
                            p.Range.Font.Color = Word.WdColor.wdColorBlack;

                            if (!string.IsNullOrEmpty(line))
                            {
                                p.Range.Font.Size = (float)profile.SignerNameFontSizePt;
                            }
                        }
                    }
                }
            }
            catch
            {
                // Bỏ qua an toàn nếu bảng cuối có ô gộp đặc biệt
            }
        }

        private static double Clamp(double value, double min, double max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }
    }
}
