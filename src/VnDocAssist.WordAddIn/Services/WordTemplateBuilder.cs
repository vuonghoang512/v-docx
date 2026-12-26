using System;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Standards;
using OfficeCore = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace VnDocAssist.WordAddIn.Services
{
    /// <summary>
    /// Dựng hoàn chỉnh một BuiltDocumentModel thành văn bản Word đúng chuẩn thể thức
    /// Nghị định 30/2020/NĐ-CP hoặc Hướng dẫn 05-HD/VPTW (bảng tiêu đề không viền,
    /// đường kẻ ngang chuẩn / dấu *, nội dung văn bản, bảng Nơi nhận & Chữ ký, đánh số trang).
    /// </summary>
    public sealed class WordTemplateBuilder
    {
        private readonly WordFormatApplier _formatApplier;

        public WordTemplateBuilder(WordFormatApplier formatApplier)
        {
            _formatApplier = formatApplier ?? throw new ArgumentNullException(nameof(formatApplier));
        }

        public void BuildIntoDocument(Word.Document doc, BuiltDocumentModel model, AgencySettings settings)
        {
            if (doc == null) throw new ArgumentNullException(nameof(doc));
            if (model == null) throw new ArgumentNullException(nameof(model));

            settings = settings ?? new AgencySettings();
            FormatProfile profile = FormatProfiles.Get(model.Standard);

            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Khởi tạo mẫu văn bản");
            try
            {
                _formatApplier.ApplyPageSetup(doc, profile, model.DuplexMode);
                _formatApplier.ApplyStandardPageNumbersInternal(doc, profile);

                // Đưa con trỏ xuống cuối tài liệu
                Word.Range endRange = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                InsertHeaderTable(doc, endRange, model, profile);

                // Thêm các khối nội dung thân văn bản
                foreach (DocumentTextBlock block in model.BodyBlocks)
                {
                    AppendBodyBlock(doc, block, profile, settings);
                }

                // Bảng Nơi nhận và Chữ ký ở cuối văn bản
                Word.Range footerAnchor = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                footerAnchor.InsertParagraphAfter();
                footerAnchor = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                InsertSignatureTable(doc, footerAnchor, model, profile);
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        public void InsertHeaderTableAtSelection(Word.Document doc, BuiltDocumentModel model)
        {
            FormatProfile profile = FormatProfiles.Get(model.Standard);
            Word.UndoRecord undo = doc.Application.UndoRecord;
            undo.StartCustomRecord("V-docx - Chèn Quốc hiệu / Tiêu đề");
            try
            {
                InsertHeaderTable(doc, doc.Application.Selection.Range, model, profile);
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        public void InsertSignatureTableAtSelection(Word.Document doc, BuiltDocumentModel model)
        {
            FormatProfile profile = FormatProfiles.Get(model.Standard);
            Word.UndoRecord undo = doc.Application.UndoRecord;
            undo.StartCustomRecord("V-docx - Chèn Nơi nhận & Chữ ký");
            try
            {
                InsertSignatureTable(doc, doc.Application.Selection.Range, model, profile);
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        /// <summary>
        /// Kiểm tra nhanh tài liệu đang mở có chứa bảng Quốc hiệu/Tiêu đề hoặc bảng Nơi nhận/Chữ ký hay không.
        /// </summary>
        public bool HasHeaderOrSignatureTable(Word.Document doc)
        {
            if (doc == null || doc.Tables == null || doc.Tables.Count == 0)
            {
                return false;
            }

            return FindExistingHeaderTable(doc) != null || FindExistingSignatureTable(doc) != null;
        }

        /// <summary>
        /// Cập nhật trực tiếp bảng Tiêu đề (Cơ quan cấp trên, Cơ quan ban hành, Quốc hiệu/Đảng, Địa danh)
        /// và cột Chữ ký (Quyền hạn, Chức vụ, Họ tên người ký) trong tài liệu Word đang mở,
        /// đồng thời giữ nguyên số văn bản/trích yếu đã nhập và giữ nguyên danh sách Nơi nhận.
        /// </summary>
        public (bool HeaderUpdated, bool SignatureUpdated) UpdateHeaderAndSignatureInDocument(
            Word.Document doc,
            BuiltDocumentModel model)
        {
            if (doc == null) throw new ArgumentNullException(nameof(doc));
            if (model == null) throw new ArgumentNullException(nameof(model));

            FormatProfile profile = FormatProfiles.Get(model.Standard);
            Word.Application app = doc.Application;
            Word.UndoRecord undo = app.UndoRecord;
            bool oldScreenUpdating = app.ScreenUpdating;

            bool headerUpdated = false;
            bool signatureUpdated = false;

            app.ScreenUpdating = false;
            undo.StartCustomRecord("V-docx - Cập nhật Tiêu đề & Chữ ký theo hồ sơ đơn vị");
            try
            {
                Word.Table headerTable = FindExistingHeaderTable(doc);
                if (headerTable != null)
                {
                    string existingNumberLine = null;
                    string existingSummaryLine = null;
                    string existingDateLine = null;

                    ExtractExistingHeaderUserFields(
                        headerTable,
                        model.DocumentNumberLine,
                        model.LocationAndDateLine,
                        out existingNumberLine,
                        out existingSummaryLine,
                        out existingDateLine);

                    string numberToUse = !string.IsNullOrWhiteSpace(existingNumberLine)
                        ? existingNumberLine
                        : model.DocumentNumberLine;
                    string summaryToUse = !string.IsNullOrWhiteSpace(existingSummaryLine)
                        ? existingSummaryLine
                        : model.LeftHeaderCongVanSummary;
                    string dateToUse = !string.IsNullOrWhiteSpace(existingDateLine)
                        ? existingDateLine
                        : model.LocationAndDateLine;

                    PopulateHeaderTableCells(doc, headerTable, model, profile, numberToUse, summaryToUse, dateToUse);
                    headerUpdated = true;
                }

                Word.Table sigTable = FindExistingSignatureTable(doc);
                if (sigTable != null)
                {
                    // Giữ nguyên cột trái (Nơi nhận), chỉ cập nhật cột phải (Quyền hạn, Chức vụ, Họ tên người ký)
                    PopulateSignatureRightCell(sigTable.Cell(1, 2), model, profile);
                    signatureUpdated = true;
                }

                return (headerUpdated, signatureUpdated);
            }
            finally
            {
                undo.EndCustomRecord();
                app.ScreenUpdating = oldScreenUpdating;
            }
        }

        private static Word.Table FindExistingHeaderTable(Word.Document doc)
        {
            if (doc == null || doc.Tables == null || doc.Tables.Count == 0)
            {
                return null;
            }

            Word.Table first = doc.Tables[1];
            try
            {
                string descr = first.Descr ?? string.Empty;
                if (string.Equals(descr, "V-DOCX-HEADER", StringComparison.OrdinalIgnoreCase))
                {
                    return first;
                }

                if (first.Rows.Count == 1 && first.Columns.Count == 2 && first.Range.Start <= 20)
                {
                    string txt = first.Range.Text ?? string.Empty;
                    if (txt.IndexOf("CỘNG HÒA XÃ HỘI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        txt.IndexOf("ĐẢNG CỘNG SẢN", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        txt.IndexOf("Số:", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        txt.IndexOf("Số ", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return first;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu bảng đầu có cấu trúc đặc biệt
            }

            return null;
        }

        private static Word.Table FindExistingSignatureTable(Word.Document doc)
        {
            if (doc == null || doc.Tables == null || doc.Tables.Count == 0)
            {
                return null;
            }

            Word.Table last = doc.Tables[doc.Tables.Count];
            try
            {
                string descr = last.Descr ?? string.Empty;
                if (string.Equals(descr, "V-DOCX-SIGNATURE", StringComparison.OrdinalIgnoreCase))
                {
                    return last;
                }

                if (string.Equals(descr, "V-DOCX-HEADER", StringComparison.OrdinalIgnoreCase) ||
                    descr.StartsWith("V-DOCX-IMAGE", StringComparison.OrdinalIgnoreCase) ||
                    descr.StartsWith("V-DOCX-STAMP", StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }

                if (last.Rows.Count == 1 && last.Columns.Count == 2)
                {
                    string txt = last.Range.Text ?? string.Empty;
                    if (txt.IndexOf("Nơi nhận", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        txt.IndexOf("Ký và ghi rõ", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return last;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu bảng cuối có cấu trúc đặc biệt
            }

            return null;
        }

        private static void ExtractExistingHeaderUserFields(
            Word.Table headerTable,
            string newDefaultNumberLine,
            string newLocationAndDateLine,
            out string preservedNumberLine,
            out string preservedSummaryLine,
            out string preservedDateLine)
        {
            preservedNumberLine = null;
            preservedSummaryLine = null;
            preservedDateLine = null;

            try
            {
                // Quét cột trái để giữ lại Số văn bản đã gõ (nếu khác "...") và trích yếu Công văn (nếu có)
                Word.Cell leftCell = headerTable.Cell(1, 1);
                bool passedNumber = false;
                foreach (Word.Paragraph p in leftCell.Range.Paragraphs)
                {
                    string line = (p.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                    if (string.IsNullOrEmpty(line)) continue;

                    if (!passedNumber && line.StartsWith("Số", StringComparison.OrdinalIgnoreCase))
                    {
                        passedNumber = true;
                        // Nếu người dùng đã gõ số cụ thể (không chứa "..."), giữ lại phần số và cập nhật ký hiệu mới sau dấu '/'
                        if (line.IndexOf("...", StringComparison.Ordinal) < 0)
                        {
                            int oldSlash = line.LastIndexOf('/');
                            int newSlash = (newDefaultNumberLine ?? string.Empty).LastIndexOf('/');
                            if (oldSlash > 0 && newSlash > 0)
                            {
                                preservedNumberLine = line.Substring(0, oldSlash) + newDefaultNumberLine.Substring(newSlash);
                            }
                            else
                            {
                                preservedNumberLine = line;
                            }
                        }
                        continue;
                    }

                    if (passedNumber &&
                        (line.StartsWith("V/v", StringComparison.OrdinalIgnoreCase) ||
                         line.StartsWith("về việc", StringComparison.OrdinalIgnoreCase)))
                    {
                        preservedSummaryLine = line;
                    }
                }

                // Quét cột phải để giữ lại ngày tháng cũ nhưng luôn cập nhật Địa danh mới
                int newCommaIdx = (newLocationAndDateLine ?? string.Empty).IndexOf(", ngày ", StringComparison.OrdinalIgnoreCase);
                string newLocationPrefix = newCommaIdx > 0 ? newLocationAndDateLine.Substring(0, newCommaIdx) : null;

                Word.Cell rightCell = headerTable.Cell(1, 2);
                foreach (Word.Paragraph p in rightCell.Range.Paragraphs)
                {
                    string line = (p.Range.Text ?? string.Empty).Trim('\r', '\n', '\a', ' ', '\t');
                    int oldCommaIdx = line.IndexOf(", ngày ", StringComparison.OrdinalIgnoreCase);
                    if (oldCommaIdx > 0 && !string.IsNullOrWhiteSpace(newLocationPrefix))
                    {
                        preservedDateLine = newLocationPrefix + line.Substring(oldCommaIdx);
                        break;
                    }
                }
            }
            catch
            {
                // Bỏ qua nếu không trích xuất được
            }
        }

        private static void InsertHeaderTable(Word.Document doc, Word.Range anchor, BuiltDocumentModel model, FormatProfile profile)
        {
            Word.Table table = doc.Tables.Add(anchor, 1, 2);
            table.Borders.Enable = 0;
            table.AllowAutoFit = false;
            table.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
            table.PreferredWidth = 100f;
            try { table.Descr = "V-DOCX-HEADER"; } catch { }

            // Tỷ lệ cột chuẩn: Trái 42% (Tên cơ quan, số ký hiệu), Phải 58% (Quốc hiệu/Đảng, ngày tháng)
            table.Columns[1].PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
            table.Columns[1].PreferredWidth = 42f;
            table.Columns[2].PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
            table.Columns[2].PreferredWidth = 58f;

            PopulateHeaderTableCells(
                doc,
                table,
                model,
                profile,
                model.DocumentNumberLine,
                model.LeftHeaderCongVanSummary,
                model.LocationAndDateLine);

            // Chèn 1 đoạn trống sau bảng để viết nội dung
            Word.Range afterTable = doc.Range(table.Range.End, table.Range.End);
            afterTable.InsertParagraphAfter();
        }

        private static void PopulateHeaderTableCells(
            Word.Document doc,
            Word.Table table,
            BuiltDocumentModel model,
            FormatProfile profile,
            string numberLine,
            string congVanSummary,
            string locationAndDateLine)
        {
            // Xóa các Shape đường kẻ cũ neo trong bảng tiêu đề (tránh bị trùng khi cập nhật Đơn vị)
            RemoveLineShapesInRange(doc, table.Range);

            // Cột trái: Tên cơ quan cấp trên, tên cơ quan ban hành, dấu * (Đảng) hoặc gạch ngang Shape (NĐ 30), Số ký hiệu, Trích yếu CV (nếu có)
            Word.Cell leftCell = table.Cell(1, 1);
            leftCell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            leftCell.Range.Text = string.Empty;

            if (!string.IsNullOrWhiteSpace(model.LeftHeaderParentAgency))
            {
                AppendCellParagraph(leftCell, model.LeftHeaderParentAgency, profile.FontFamily, profile.AgencyNameFontSizePt, bold: false, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
            }

            AppendCellParagraph(leftCell, model.LeftHeaderIssuingAgency, profile.FontFamily, profile.AgencyNameFontSizePt, bold: true, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);

            if (model.LeftHeaderHasStar)
            {
                AppendCellParagraph(leftCell, "*", profile.FontFamily, profile.AgencyNameFontSizePt, bold: true, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 2);
            }
            else if (model.LeftHeaderHasUnderline)
            {
                // Đường kẻ ngang bằng Shape chuẩn NĐ 30 (1/3–1/2 độ dài tên cơ quan, nét liền 1pt)
                AppendCellLineShape(doc, leftCell, lineLengthPt: 72f, spaceAfterPt: 4f);
            }

            AppendCellParagraph(leftCell, numberLine, profile.FontFamily, profile.DocumentNumberFontSizePt, bold: false, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 2);

            if (!string.IsNullOrWhiteSpace(congVanSummary))
            {
                AppendCellParagraph(leftCell, congVanSummary, profile.FontFamily, profile.CongVanSummaryFontSizePt, bold: false, italic: profile.CongVanSummaryItalic, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
            }

            // Cột phải: Quốc hiệu & Tiêu ngữ (NĐ 30) hoặc ĐẢNG CỘNG SẢN VIỆT NAM (05-HD/VPTW) + đường kẻ ngang bằng Shape + Địa danh ngày tháng
            Word.Cell rightCell = table.Cell(1, 2);
            rightCell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            rightCell.Range.Text = string.Empty;

            AppendCellParagraph(rightCell, model.RightHeaderTitle, profile.FontFamily, profile.RightTitleFontSizePt, bold: true, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);

            if (!string.IsNullOrWhiteSpace(model.RightHeaderSubtitle))
            {
                AppendCellParagraph(rightCell, model.RightHeaderSubtitle, profile.FontFamily, profile.RightSubtitleFontSizePt, bold: true, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
                // Đường kẻ ngang bằng Shape dài bằng cụm "Độc lập - Tự do - Hạnh phúc"
                AppendCellLineShape(doc, rightCell, lineLengthPt: 152f, spaceAfterPt: 6f);
            }
            else if (model.RightHeaderHasUnderline)
            {
                // Hướng dẫn 05-HD/VPTW: đường kẻ ngang bằng Shape nét liền 1pt dài bằng cụm "ĐẢNG CỘNG SẢN VIỆT NAM" (15pt đậm ~ 198pt)
                AppendCellLineShape(doc, rightCell, lineLengthPt: 198f, spaceAfterPt: 6f);
            }

            AppendCellParagraph(rightCell, locationAndDateLine, profile.FontFamily, profile.DateLineFontSizePt, bold: false, italic: true, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
        }

        private static void RemoveLineShapesInRange(Word.Document doc, Word.Range targetRange)
        {
            if (doc == null || targetRange == null || doc.Shapes == null || doc.Shapes.Count == 0)
            {
                return;
            }

            try
            {
                int rangeStart = targetRange.Start;
                int rangeEnd = targetRange.End;
                for (int i = doc.Shapes.Count; i >= 1; i--)
                {
                    try
                    {
                        Word.Shape s = doc.Shapes[i];
                        if (s.Anchor != null && s.Anchor.Start >= rangeStart && s.Anchor.Start <= rangeEnd)
                        {
                            if (s.Type == OfficeCore.MsoShapeType.msoLine)
                            {
                                s.Delete();
                            }
                        }
                    }
                    catch
                    {
                        // Bỏ qua an toàn
                    }
                }
            }
            catch
            {
                // Bỏ qua an toàn
            }
        }

        private static void AppendCellLineShape(Word.Document doc, Word.Cell cell, float lineLengthPt, float spaceAfterPt)
        {
            // Tạo 1 đoạn đệm nhỏ ngay dưới dòng chữ để neo Shape đường kẻ thẳng cố định trong ô bảng
            Word.Paragraph p = cell.Range.Paragraphs.Add();
            p.Range.Font.Size = 4f;
            p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            p.FirstLineIndent = 0f;
            p.SpaceBefore = 2f;
            p.SpaceAfter = spaceAfterPt;
            p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            p.LineSpacing = 4f;

            try
            {
                object anchorObj = doc.Range(p.Range.Start, p.Range.Start);
                Word.Shape line = doc.Shapes.AddLine(0f, 0f, lineLengthPt, 0f, ref anchorObj);
                line.Line.Weight = 1.0f;
                line.Line.ForeColor.RGB = 0; // Màu đen thuần
                line.Line.DashStyle = OfficeCore.MsoLineDashStyle.msoLineSolid;
                line.WrapFormat.Type = Word.WdWrapType.wdWrapNone;
                line.LayoutInCell = -1;
                line.RelativeHorizontalPosition = Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionColumn;
                line.Left = (float)Word.WdShapePosition.wdShapeCenter;
                line.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph;
                line.Top = 2f;
                line.LockAnchor = -1;
            }
            catch
            {
                // Dự phòng hiếm gặp nếu COM từ chối tạo Shape: dùng Bottom Border của đoạn
                Word.Border b = p.Borders[Word.WdBorderType.wdBorderBottom];
                b.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
                b.LineWidth = Word.WdLineWidth.wdLineWidth100pt;
                b.Color = Word.WdColor.wdColorBlack;
            }
        }

        private static void AppendBodyBlock(Word.Document doc, DocumentTextBlock block, FormatProfile profile, AgencySettings settings)
        {
            Word.Range insertRange = doc.Range(doc.Content.End - 1, doc.Content.End - 1);

            // Đường kẻ ngang dưới Trích yếu nội dung: vẽ bằng Shape nét liền 1pt căn giữa thay vì gõ "-----"
            if (block.Role == BlockRole.SeparatorRule)
            {
                insertRange.Text = "\r";
                Word.Paragraph sepPara = insertRange.Paragraphs[1];
                sepPara.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                sepPara.FirstLineIndent = 0f;
                sepPara.LeftIndent = 0f;
                sepPara.RightIndent = 0f;
                sepPara.SpaceBefore = 2f;
                sepPara.SpaceAfter = 10f;
                sepPara.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                sepPara.LineSpacing = 5f;
                sepPara.Range.Font.Size = 4f;

                try
                {
                    object anchorObj = doc.Range(sepPara.Range.Start, sepPara.Range.Start);
                    Word.Shape line = doc.Shapes.AddLine(0f, 0f, 145f, 0f, ref anchorObj);
                    line.Line.Weight = 1.0f;
                    line.Line.ForeColor.RGB = 0;
                    line.Line.DashStyle = OfficeCore.MsoLineDashStyle.msoLineSolid;
                    line.WrapFormat.Type = Word.WdWrapType.wdWrapNone;
                    line.RelativeHorizontalPosition = Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionMargin;
                    line.Left = (float)Word.WdShapePosition.wdShapeCenter;
                    line.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionParagraph;
                    line.Top = 2f;
                    line.LockAnchor = -1;
                }
                catch
                {
                    sepPara.Range.Text = "_____\r";
                }
                return;
            }

            insertRange.Text = (block.Text ?? string.Empty) + "\r";
            Word.Paragraph para = insertRange.Paragraphs[1];
            para.Range.Font.Name = profile.FontFamily;
            para.Range.Font.Color = Word.WdColor.wdColorBlack;

            double bodySize = profile.Standard == DocumentStandard.HuongDan05Vptw
                ? settings.HuongDan05BodyFontSizePt
                : settings.NghiDinh30BodyFontSizePt;

            LineSpacingOptions defaultSpacing = FormatProfiles.GetDefaultLineSpacing(profile.Standard, settings);
            WordFormatApplier.ApplyParagraphLineSpacing(doc, para, defaultSpacing);

            switch (block.Role)
            {
                case BlockRole.DocumentTypeTitle:
                    // Tiêu đề Tên loại văn bản chuẩn Hướng dẫn 05: giãn dòng Single, Before 12pt, After 2pt
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    para.FirstLineIndent = 0f;
                    para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                    para.SpaceBefore = 12f;
                    para.SpaceAfter = 2f;
                    para.Range.Font.Size = (float)profile.DocumentTypeTitleFontSizePt;
                    para.Range.Font.Bold = -1;
                    para.Range.Font.Italic = 0;
                    break;

                case BlockRole.DocumentSummary:
                    // Trích yếu nội dung chuẩn Hướng dẫn 05: giãn dòng Single, Before 0pt, After 2pt
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    para.FirstLineIndent = 0f;
                    para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                    para.SpaceBefore = 0f;
                    para.SpaceAfter = 2f;
                    para.Range.Font.Size = (float)profile.DocumentSummaryFontSizePt;
                    para.Range.Font.Bold = -1;
                    para.Range.Font.Italic = 0;
                    break;

                case BlockRole.Salutation:
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    para.FirstLineIndent = 0f;
                    para.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                    para.SpaceBefore = 6f;
                    para.SpaceAfter = 8f;
                    para.Range.Font.Size = (float)bodySize;
                    para.Range.Font.Bold = 0;
                    // Hướng dẫn 05-HD/VPTW: từ "Kính gửi:" / "Kính trình:" in nghiêng 14pt, tên cơ quan sau đó đứng
                    para.Range.Font.Italic = 0;
                    int colonIdx = block.Text.IndexOf(':');
                    if (profile.Standard == DocumentStandard.HuongDan05Vptw && colonIdx > 0)
                    {
                        Word.Range prefixRange = doc.Range(para.Range.Start, para.Range.Start + colonIdx + 1);
                        prefixRange.Font.Italic = -1;
                    }
                    break;

                case BlockRole.LegalBasis:
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                    para.FirstLineIndent = (float)FormatProfiles.MmToPoints(profile.FirstLineIndentMm);
                    para.Range.Font.Size = (float)bodySize;
                    para.Range.Font.Bold = 0;
                    para.Range.Font.Italic = profile.Standard == DocumentStandard.NghiDinh30 ? -1 : 0;
                    break;

                case BlockRole.CenteredBold:
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    para.FirstLineIndent = 0f;
                    para.SpaceBefore = 6f;
                    para.SpaceAfter = 6f;
                    para.Range.Font.Size = (float)bodySize;
                    para.Range.Font.Bold = -1;
                    para.Range.Font.Italic = 0;
                    break;

                case BlockRole.HeadingBold:
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                    para.FirstLineIndent = (float)FormatProfiles.MmToPoints(profile.FirstLineIndentMm);
                    para.SpaceBefore = 6f;
                    para.Range.Font.Size = (float)bodySize;
                    para.Range.Font.Bold = -1;
                    para.Range.Font.Italic = 0;
                    break;

                case BlockRole.ArticleHeading:
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                    para.FirstLineIndent = (float)FormatProfiles.MmToPoints(profile.FirstLineIndentMm);
                    para.Range.Font.Size = (float)bodySize;
                    para.Range.Font.Bold = 0;
                    para.Range.Font.Italic = 0;
                    // In đậm cụm "Điều X."
                    int dotIdx = block.Text.IndexOf('.');
                    if (dotIdx > 0)
                    {
                        Word.Range articlePrefix = doc.Range(para.Range.Start, para.Range.Start + dotIdx + 1);
                        articlePrefix.Font.Bold = -1;
                    }
                    break;

                default:
                    para.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                    para.FirstLineIndent = (float)FormatProfiles.MmToPoints(profile.FirstLineIndentMm);
                    para.Range.Font.Size = (float)bodySize;
                    para.Range.Font.Bold = 0;
                    para.Range.Font.Italic = 0;
                    break;
            }
        }

        private static void InsertSignatureTable(Word.Document doc, Word.Range anchor, BuiltDocumentModel model, FormatProfile profile)
        {
            Word.Table table = doc.Tables.Add(anchor, 1, 2);
            table.Borders.Enable = 0;
            table.AllowAutoFit = false;
            table.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
            table.PreferredWidth = 100f;
            try { table.Descr = "V-DOCX-SIGNATURE"; } catch { }

            table.Columns[1].PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
            table.Columns[1].PreferredWidth = 48f;
            table.Columns[2].PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
            table.Columns[2].PreferredWidth = 52f;

            bool isBienBan = model.TemplateType == DocumentTemplateType.BienBan;

            // Cột trái: Nơi nhận (hoặc Thư ký nếu là Biên bản)
            Word.Cell leftCell = table.Cell(1, 1);
            leftCell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            leftCell.Range.Text = string.Empty;

            if (isBienBan)
            {
                AppendCellParagraph(leftCell, model.RecipientsHeading, profile.FontFamily, profile.SignerTitleFontSizePt, bold: true, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 2);
                foreach (string item in model.RecipientsItems)
                {
                    AppendCellParagraph(leftCell, item, profile.FontFamily, 12, bold: false, italic: true, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
                }
            }
            else
            {
                AppendCellParagraph(
                    leftCell,
                    model.RecipientsHeading,
                    profile.FontFamily,
                    profile.RecipientsHeadingFontSizePt,
                    bold: profile.RecipientsHeadingBold,
                    italic: profile.RecipientsHeadingItalic,
                    underline: profile.RecipientsHeadingUnderline,
                    Word.WdParagraphAlignment.wdAlignParagraphLeft,
                    spaceAfterPt: 2);

                foreach (string item in model.RecipientsItems)
                {
                    AppendCellParagraph(
                        leftCell,
                        item,
                        profile.FontFamily,
                        profile.RecipientsItemFontSizePt,
                        bold: false,
                        italic: false,
                        underline: false,
                        Word.WdParagraphAlignment.wdAlignParagraphLeft,
                        spaceAfterPt: 1);
                }
            }

            // Cột phải: Quyền hạn ký, Chức vụ ký, khoảng trống ký, Họ tên người ký
            PopulateSignatureRightCell(table.Cell(1, 2), model, profile);
        }

        private static void PopulateSignatureRightCell(Word.Cell rightCell, BuiltDocumentModel model, FormatProfile profile)
        {
            rightCell.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            rightCell.Range.Text = string.Empty;

            if (!string.IsNullOrWhiteSpace(model.SignerAuthority))
            {
                AppendCellParagraph(rightCell, model.SignerAuthority, profile.FontFamily, profile.SignerAuthorityFontSizePt, bold: true, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
            }

            if (!string.IsNullOrWhiteSpace(model.SignerTitle))
            {
                AppendCellParagraph(rightCell, model.SignerTitle, profile.FontFamily, profile.SignerTitleFontSizePt, bold: profile.SignerTitleBold, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
            }

            // Khoảng trống cho chữ ký và con dấu (3-4 dòng)
            AppendCellParagraph(rightCell, string.Empty, profile.FontFamily, 12, false, false, false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 42);

            if (!string.IsNullOrWhiteSpace(model.SignerName))
            {
                AppendCellParagraph(rightCell, model.SignerName, profile.FontFamily, profile.SignerNameFontSizePt, bold: true, italic: false, underline: false, Word.WdParagraphAlignment.wdAlignParagraphCenter, spaceAfterPt: 0);
            }
        }

        private static void AppendCellParagraph(
            Word.Cell cell,
            string text,
            string fontName,
            double fontSizePt,
            bool bold,
            bool italic,
            bool underline,
            Word.WdParagraphAlignment alignment,
            double spaceAfterPt)
        {
            bool isFirstEmpty = cell.Range.Paragraphs.Count == 1 &&
                                string.IsNullOrEmpty(cell.Range.Paragraphs[1].Range.Text.Trim('\r', '\a'));

            Word.Paragraph p = isFirstEmpty ? cell.Range.Paragraphs[1] : cell.Range.Paragraphs.Add();
            p.Range.Text = text;
            p.Range.Font.Name = fontName;
            p.Range.Font.Size = (float)fontSizePt;
            p.Range.Font.Bold = bold ? -1 : 0;
            p.Range.Font.Italic = italic ? -1 : 0;
            p.Range.Font.Underline = underline ? Word.WdUnderline.wdUnderlineSingle : Word.WdUnderline.wdUnderlineNone;
            p.Range.Font.Color = Word.WdColor.wdColorBlack;
            p.Alignment = alignment;
            p.FirstLineIndent = 0f;
            p.SpaceBefore = 0f;
            p.SpaceAfter = (float)spaceAfterPt;
            p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
        }
    }
}
