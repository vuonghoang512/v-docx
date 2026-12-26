using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Templates;
using VnDocAssist.WordAddIn.UI;
using Word = Microsoft.Office.Interop.Word;

namespace VnDocAssist.WordAddIn.Ribbon
{
    [ComVisible(true)]
    public class VnDocRibbon : IRibbonExtensibility
    {
        private readonly ThisAddIn _addIn;
        private IRibbonUI _ribbonUi;

        public VnDocRibbon(ThisAddIn addIn)
        {
            _addIn = addIn ?? throw new ArgumentNullException(nameof(addIn));
        }

        public string GetCustomUI(string ribbonId)
        {
            return GetResourceText("VnDocAssist.WordAddIn.Ribbon.VnDocRibbon.xml");
        }

        public void Ribbon_Load(IRibbonUI ribbonUI)
        {
            _ribbonUi = ribbonUI;
        }

        public int GetSelectedStandardIndex(IRibbonControl control)
        {
            return _addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? 1 : 0;
        }

        public void OnStandardChanged(IRibbonControl control, string selectedId, int selectedIndex)
        {
            DocumentStandard newStd = selectedIndex == 1
                ? DocumentStandard.HuongDan05Vptw
                : DocumentStandard.NghiDinh30;
            _addIn.ActiveStandard = newStd;
            _addIn.CurrentSettings.SwitchStandard(newStd);
            _addIn.SaveSettings();
            _ribbonUi?.Invalidate();
        }

        public bool GetDuplexMirrorPressed(IRibbonControl control)
        {
            return _addIn.ActiveDuplexMode == PrintDuplexMode.DoubleSidedMirror;
        }

        public void OnDuplexMirrorChanged(IRibbonControl control, bool isPressed)
        {
            _addIn.ActiveDuplexMode = isPressed
                ? PrintDuplexMode.DoubleSidedMirror
                : PrintDuplexMode.SingleSided;
            _addIn.CurrentSettings.DefaultDuplexMode = _addIn.ActiveDuplexMode;
            _addIn.SaveSettings();
        }

        // === Dropdown chọn nhanh Hồ sơ Cơ quan / Đơn vị ===
        public int GetProfileCount(IRibbonControl control)
        {
            _addIn.CurrentSettings.EnsureDefaults();
            return _addIn.CurrentSettings.SavedProfiles.Count;
        }

        public string GetProfileId(IRibbonControl control, int index)
        {
            return "prof_" + index;
        }

        public string GetProfileLabel(IRibbonControl control, int index)
        {
            _addIn.CurrentSettings.EnsureDefaults();
            var list = _addIn.CurrentSettings.SavedProfiles;
            return (index >= 0 && index < list.Count) ? list[index].ProfileName : string.Empty;
        }

        public int GetSelectedProfileIndex(IRibbonControl control)
        {
            _addIn.CurrentSettings.EnsureDefaults();
            var list = _addIn.CurrentSettings.SavedProfiles;
            int idx = list.FindIndex(p => string.Equals(p.Id, _addIn.CurrentSettings.ActiveProfileId, StringComparison.OrdinalIgnoreCase));
            return idx >= 0 ? idx : 0;
        }

        public void OnProfileSelected(IRibbonControl control, string selectedId, int selectedIndex)
        {
            _addIn.CurrentSettings.EnsureDefaults();
            var list = _addIn.CurrentSettings.SavedProfiles;
            if (selectedIndex >= 0 && selectedIndex < list.Count)
            {
                AgencyProfile selected = list[selectedIndex];
                _addIn.CurrentSettings.ApplyProfile(selected);
                _addIn.CurrentSettings.SyncSignerFromProfile(selected);
                _addIn.ActiveStandard = selected.Standard;
                _addIn.SaveSettings();
                _ribbonUi?.Invalidate();
            }
        }

        // === Dropdown chọn nhanh Người ký ===
        private List<SignerPreset> GetSignersForActiveStandard()
        {
            _addIn.CurrentSettings.EnsureDefaults();
            var filtered = _addIn.CurrentSettings.SavedSigners
                .Where(s => s.Standard == _addIn.ActiveStandard)
                .ToList();
            return filtered.Count > 0 ? filtered : _addIn.CurrentSettings.SavedSigners;
        }

        public int GetSignerCount(IRibbonControl control)
        {
            return GetSignersForActiveStandard().Count;
        }

        public string GetSignerId(IRibbonControl control, int index)
        {
            return "signer_" + index;
        }

        public string GetSignerLabel(IRibbonControl control, int index)
        {
            var list = GetSignersForActiveStandard();
            return (index >= 0 && index < list.Count) ? list[index].DisplayLabel : string.Empty;
        }

        public int GetSelectedSignerIndex(IRibbonControl control)
        {
            var list = GetSignersForActiveStandard();
            string currentName = _addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw
                ? _addIn.CurrentSettings.PartySignerName
                : _addIn.CurrentSettings.StateSignerName;
            string currentTitle = _addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw
                ? _addIn.CurrentSettings.PartySignerTitle
                : _addIn.CurrentSettings.StateSignerTitle;

            int idx = list.FindIndex(s =>
                string.Equals(s.FullName, currentName, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(s.Title, currentTitle, StringComparison.OrdinalIgnoreCase));
            return idx >= 0 ? idx : 0;
        }

        public void OnSignerSelected(IRibbonControl control, string selectedId, int selectedIndex)
        {
            var list = GetSignersForActiveStandard();
            if (selectedIndex >= 0 && selectedIndex < list.Count)
            {
                _addIn.CurrentSettings.ApplySignerPreset(list[selectedIndex]);
                _addIn.SaveSettings();
                _ribbonUi?.InvalidateControl("ddQuickSigner");
            }
        }

        public void OnOpenProofingPane(IRibbonControl control)
        {
            ExecuteSafe(() => _addIn.GetOrCreateProofingPane(showAndScan: true, mode: ProofingMode.All));
        }

        public void OnOpenSpellingProofing(IRibbonControl control)
        {
            ExecuteSafe(() => _addIn.GetOrCreateProofingPane(showAndScan: true, mode: ProofingMode.SpellingOnly));
        }

        public void OnOpenPresentationProofing(IRibbonControl control)
        {
            ExecuteSafe(() => _addIn.GetOrCreateProofingPane(showAndScan: true, mode: ProofingMode.PresentationAndFormatOnly));
        }

        public void OnClearSpellingHighlights(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                _addIn.DocumentScanner.ClearAllSpellingHighlights(doc);
                MessageBox.Show(
                    "Đã xóa toàn bộ đánh dấu chữ đỏ lỗi chính tả trong văn bản về màu đen chuẩn.",
                    "V-docx",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            });
        }

        public void OnConvertLegacyEncoding(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                int convertedCount = _addIn.DocumentScanner.ConvertLegacyEncodingsToUnicode(doc);

                MessageBox.Show(
                    convertedCount > 0
                        ? $"Đã chuyển đổi {convertedCount} đoạn từ bảng mã cũ (TCVN3/VNI) sang Unicode (Times New Roman)."
                        : "Tài liệu hiện tại không phát hiện đoạn nào sử dụng font bảng mã cũ (.Vn* hoặc VNI-*).",
                    "V-docx - Chuyển mã tiếng Việt",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            });
        }

        public void OnApplyDocumentStandard(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                var detection = _addIn.FormatApplier.ApplyStandardToDocumentWithAutoDetect(
                    doc,
                    _addIn.ActiveStandard,
                    _addIn.ActiveDuplexMode,
                    _addIn.CurrentSettings);

                if (detection.IsAutoDetected && detection.DetectedStandard != _addIn.ActiveStandard)
                {
                    _addIn.ActiveStandard = detection.DetectedStandard;
                    _ribbonUi?.InvalidateControl("ddStandard");
                }

                string stdName = detection.DetectedStandard == DocumentStandard.HuongDan05Vptw
                    ? "Hướng dẫn 05-HD/VPTW (Văn bản của Đảng)"
                    : "Nghị định 30/2020/NĐ-CP (Hành chính Nhà nước)";

                string detectPrefix = detection.IsAutoDetected
                    ? $"Đã tự nhận diện văn bản theo {stdName} (dấu hiệu: {detection.Reason}).\n"
                    : $"Đã áp dụng quy chuẩn {stdName}.\n";

                MessageBox.Show(
                    detectPrefix +
                    "Đã chuẩn hóa khổ giấy A4, lề trang, phông chữ Times New Roman, tự phân loại & định dạng Tiêu đề, Trích yếu, Kính gửi, Căn cứ, Đề mục, nội dung, giãn dòng, Nơi nhận, Chữ ký và đánh số trang căn giữa.\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)",
                    "V-docx - Chuẩn hóa thể thức",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            });
        }

        public void OnOpenLineSpacing(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                Word.Selection sel = _addIn.Application.Selection;
                bool hasSelection = sel != null && sel.Start != sel.End;

                using (var dialog = new LineSpacingForm(_addIn.ActiveStandard, _addIn.CurrentSettings, hasSelection))
                {
                    if (ShowOwnedDialog(dialog) == DialogResult.OK && dialog.ResultOptions != null)
                    {
                        int updated = _addIn.FormatApplier.ApplyLineSpacing(doc, dialog.ResultOptions);
                        if (dialog.SaveAsDefault)
                        {
                            _addIn.SaveSettings();
                        }

                        string spacingDesc = dialog.ResultOptions.Mode == LineSpacingMode.Multiple
                            ? $"Multiple {dialog.ResultOptions.LineSpacingValue:0.##} dòng"
                            : dialog.ResultOptions.Mode == LineSpacingMode.Exactly
                                ? $"Exactly {dialog.ResultOptions.LineSpacingValue:0.#}pt"
                                : $"At least {dialog.ResultOptions.LineSpacingValue:0.#}pt";

                        MessageBox.Show(
                            $"Đã canh giãn dòng ({spacingDesc}; Trước {dialog.ResultOptions.SpaceBeforePt:0.#}pt, Sau {dialog.ResultOptions.SpaceAfterPt:0.#}pt) cho {updated} đoạn văn bản.\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)",
                            "V-docx - Canh giãn dòng & đoạn",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                }
            });
        }

        public void OnOpenTableOfContents(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                bool hasExistingToc = doc.TablesOfContents != null && doc.TablesOfContents.Count > 0;

                using (var dialog = new TableOfContentsForm(hasExistingToc))
                {
                    if (ShowOwnedDialog(dialog) == DialogResult.OK && dialog.ResultOptions != null)
                    {
                        var result = _addIn.FormatApplier.InsertOrUpdateTableOfContents(
                            doc,
                            _addIn.ActiveStandard,
                            dialog.ResultOptions);

                        string msg = dialog.ResultOptions.UpdateExistingOnly
                            ? $"Đã cập nhật {result.TocCount} Mục lục trong văn bản (nhận diện {result.DetectedHeadings} đề mục)."
                            : result.DetectedHeadings > 0
                                ? $"Đã tạo Mục lục tự động chuẩn Times New Roman từ {result.DetectedHeadings} đề mục.\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)"
                                : "Đã chèn khung Mục lục. Lưu ý: văn bản chưa có đề mục Heading hoặc đề mục dạng Phần/Chương/I./1./Điều... nên Mục lục đang trống.";

                        MessageBox.Show(
                            msg,
                            "V-docx - Tạo Mục lục",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                }
            });
        }

        public void OnApplyPageNumber(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                _addIn.FormatApplier.ApplyStandardPageNumbers(doc, _addIn.ActiveStandard);
                MessageBox.Show(
                    "Đã thiết lập đánh số trang căn giữa chuẩn ở lề trên (cách mép trên 10mm) và ẩn ở trang thứ nhất.",
                    "V-docx - Đánh số trang chuẩn",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            });
        }

        public void OnInsertHeaderBlock(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                string defaultId = _addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? "HD05_CV" : "ND30_CV";
                var req = TemplateRepository.CreateDefaultRequest(defaultId, _addIn.CurrentSettings);
                var model = TemplateRepository.BuildDocument(req);
                _addIn.TemplateBuilder.InsertHeaderTableAtSelection(doc, model);
            });
        }

        public void OnInsertSignatureBlock(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                string defaultId = _addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? "HD05_CV" : "ND30_CV";
                var req = TemplateRepository.CreateDefaultRequest(defaultId, _addIn.CurrentSettings);
                var model = TemplateRepository.BuildDocument(req);
                _addIn.TemplateBuilder.InsertSignatureTableAtSelection(doc, model);
            });
        }

        public void OnOpenTemplateGallery(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                using (var dialog = new TemplateGalleryForm(_addIn.CurrentSettings, _addIn.ActiveStandard))
                {
                    if (ShowOwnedDialog(dialog) == DialogResult.OK && dialog.ResultRequest != null)
                    {
                        BuiltDocumentModel model = TemplateRepository.BuildDocument(dialog.ResultRequest);
                        if (dialog.CreateNewDocument)
                        {
                            Word.Document newDoc = _addIn.Application.Documents.Add();
                            _addIn.TemplateBuilder.BuildIntoDocument(newDoc, model, _addIn.CurrentSettings);
                        }
                        else
                        {
                            Word.Document activeDoc = _addIn.Application.ActiveDocument;
                            _addIn.TemplateBuilder.BuildIntoDocument(activeDoc, model, _addIn.CurrentSettings);
                        }
                    }
                }
            });
        }

        public void OnQuickCreateCongVan(IRibbonControl control)
        {
            CreateQuickTemplate(_addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? "HD05_CV" : "ND30_CV");
        }

        public void OnQuickCreateQuyetDinh(IRibbonControl control)
        {
            CreateQuickTemplate(_addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? "HD05_QD" : "ND30_QD");
        }

        public void OnQuickCreateBaoCao(IRibbonControl control)
        {
            CreateQuickTemplate(_addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? "HD05_BC" : "ND30_BC");
        }

        public void OnOpenAgencySettings(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document activeDoc = null;
                bool hasHeaderOrSig = false;
                try
                {
                    if (_addIn.Application.Documents != null && _addIn.Application.Documents.Count > 0)
                    {
                        activeDoc = _addIn.Application.ActiveDocument;
                        hasHeaderOrSig = _addIn.TemplateBuilder.HasHeaderOrSignatureTable(activeDoc);
                    }
                }
                catch
                {
                    activeDoc = null;
                }

                using (var form = new AgencySettingsForm(_addIn.CurrentSettings, _addIn.SettingsStore, activeDoc != null, hasHeaderOrSig))
                {
                    DialogResult dlgResult = ShowOwnedDialog(form);
                    if (dlgResult == DialogResult.OK || form.HasSavedChanges)
                    {
                        _addIn.ActiveStandard = _addIn.CurrentSettings.DefaultStandard;
                        _addIn.ActiveDuplexMode = _addIn.CurrentSettings.DefaultDuplexMode;
                        _addIn.SaveSettings();
                        _ribbonUi?.Invalidate();

                        if (dlgResult == DialogResult.OK)
                        {
                            string docUpdateNote = string.Empty;
                            if (form.ApplyToOpenDocument && activeDoc != null)
                            {
                                string defaultId = _addIn.ActiveStandard == DocumentStandard.HuongDan05Vptw ? "HD05_CV" : "ND30_CV";
                                var req = TemplateRepository.CreateDefaultRequest(defaultId, _addIn.CurrentSettings);
                                var model = TemplateRepository.BuildDocument(req);
                                var updated = _addIn.TemplateBuilder.UpdateHeaderAndSignatureInDocument(activeDoc, model);

                                if (updated.HeaderUpdated && updated.SignatureUpdated)
                                {
                                    docUpdateNote = "\n• Đã cập nhật ngay Tiêu đề đầu trang & Khung Chữ ký trong văn bản đang mở!";
                                }
                                else if (updated.HeaderUpdated)
                                {
                                    docUpdateNote = "\n• Đã cập nhật ngay Tiêu đề đầu trang trong văn bản đang mở!";
                                }
                                else if (updated.SignatureUpdated)
                                {
                                    docUpdateNote = "\n• Đã cập nhật ngay Khung Chữ ký trong văn bản đang mở!";
                                }
                            }

                            MessageBox.Show(
                                "Đã lưu thông tin Đơn vị & Người ký thành công và đồng bộ lên thanh công cụ V-docx!" + docUpdateNote,
                                "V-docx - Đơn vị & Người ký",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                        }
                    }
                }
            });
        }

        public void OnOpenUpdate(IRibbonControl control)
        {
            ExecuteSafe(() => _addIn.OpenUpdateDialog());
        }

        public void OnOpenAbout(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                using (var form = new AboutForm(() => _addIn.OpenUpdateDialog()))
                {
                    ShowOwnedDialog(form);
                }
            });
        }

        // === Dán sạch 1 bấm (xóa định dạng rác, tự nối dòng gãy & tách chữ bị dính từ PDF) ===

        public void OnPasteClean(IRibbonControl control)
        {
            ExecutePasteClean(mergeBrokenPdfLines: true);
        }

        private void ExecutePasteClean(bool mergeBrokenPdfLines)
        {
            ExecuteSafe(() =>
            {
                if (!Clipboard.ContainsText())
                {
                    MessageBox.Show(
                        "Bộ nhớ tạm (Clipboard) hiện chưa có văn bản để dán.\nHãy sao chép (Ctrl+C) đoạn văn bản từ PDF, Web hoặc Zalo rồi bấm lại 'Dán sạch'.",
                        "V-docx - Dán văn bản sạch",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return;
                }

                string rawText = Clipboard.GetText(TextDataFormat.UnicodeText);
                Word.Document doc = _addIn.Application.ActiveDocument;
                int count = _addIn.FormatApplier.PasteCleanText(
                    doc,
                    rawText,
                    _addIn.ActiveStandard,
                    _addIn.CurrentSettings,
                    mergeBrokenPdfLines);

                if (count == 0)
                {
                    MessageBox.Show(
                        "Nội dung trong bộ nhớ tạm chỉ gồm khoảng trắng hoặc ký tự rỗng.",
                        "V-docx - Dán văn bản sạch",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            });
        }

        public void OnOpenInsertLockedImage(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                using (var dialog = new InsertLockedImageForm())
                {
                    if (ShowOwnedDialog(dialog) == DialogResult.OK && dialog.ResultOptions != null)
                    {
                        if (dialog.ResultOptions.LockAllExistingInstead)
                        {
                            var res = _addIn.FormatApplier.LockAllExistingImages(doc);
                            MessageBox.Show(
                                res.ConvertedFloating + res.FixedInline > 0
                                    ? $"Đã cố định toàn bộ hình ảnh trong văn bản:\n• Chuyển {res.ConvertedFloating} ảnh trôi nổi về dạng cố định trong dòng.\n• Chuẩn hóa giãn dòng Single & căn giữa {res.FixedInline} ảnh (hết nhảy chữ & hết bị cắt đầu ảnh).\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)"
                                    : "Không tìm thấy hình ảnh nào trong tài liệu hiện tại.",
                                "V-docx - Cố định hình ảnh",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                        }
                        else
                        {
                            int inserted = _addIn.FormatApplier.InsertLockedImages(doc, _addIn.ActiveStandard, dialog.ResultOptions);
                            MessageBox.Show(
                                $"Đã chèn cố định {inserted} hình ảnh (không nhảy văn bản, không bị cắt ảnh).\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)",
                                "V-docx - Chèn hình cố định",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                        }
                    }
                }
            });
        }

        public void OnNormalizeTables(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                Word.Selection sel = _addIn.Application.Selection;
                bool cursorInTable = sel != null && sel.Tables != null && sel.Tables.Count > 0;

                bool selectedOnly = false;
                if (cursorInTable && doc.Tables.Count > 1)
                {
                    DialogResult ask = MessageBox.Show(
                        "Con trỏ đang nằm trong một bảng.\n• Chọn YES để chỉ chuẩn hóa bảng đang chọn.\n• Chọn NO để chuẩn hóa toàn bộ bảng số liệu trong tài liệu (tự bỏ qua bảng Quốc hiệu & Chữ ký).",
                        "V-docx - Chuẩn hóa Bảng biểu",
                        MessageBoxButtons.YesNoCancel,
                        MessageBoxIcon.Question);
                    if (ask == DialogResult.Cancel)
                    {
                        return;
                    }
                    selectedOnly = ask == DialogResult.Yes;
                }

                var result = _addIn.FormatApplier.NormalizeTables(doc, _addIn.ActiveStandard, selectedOnly);
                MessageBox.Show(
                    result.NormalizedCount > 0
                        ? $"Đã chuẩn hóa {result.NormalizedCount} bảng biểu (AutoFit A4, lặp tiêu đề khi sang trang, chống tách đôi dòng, Times New Roman)." +
                          (result.SkippedLayoutTables > 0 ? $"\nĐã tự động giữ nguyên {result.SkippedLayoutTables} bảng bố cục không viền (Quốc hiệu/Chữ ký/Lưới ảnh)." : string.Empty) +
                          "\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)"
                        : "Không tìm thấy bảng số liệu nào cần chuẩn hóa trong tài liệu.",
                    "V-docx - Chuẩn hóa Bảng biểu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            });
        }

        public void OnPreventOrphanSignature(IRibbonControl control)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                string summary = _addIn.FormatApplier.PreventOrphanSignature(doc, _addIn.ActiveStandard);
                MessageBox.Show(
                    summary + "\n(Nhấn Ctrl+Z 1 lần để hoàn tác nếu cần.)",
                    "V-docx - Chống rớt trang Chữ ký",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            });
        }

        public void OnInsertStampKhan(IRibbonControl control) => InsertStamp(DocumentStampType.Khan);
        public void OnInsertStampThuongKhan(IRibbonControl control) => InsertStamp(DocumentStampType.ThuongKhan);
        public void OnInsertStampHoaToc(IRibbonControl control) => InsertStamp(DocumentStampType.HoaToc);
        public void OnInsertStampMat(IRibbonControl control) => InsertStamp(DocumentStampType.Mat);
        public void OnInsertStampToiMat(IRibbonControl control) => InsertStamp(DocumentStampType.ToiMat);
        public void OnInsertStampTuyetMat(IRibbonControl control) => InsertStamp(DocumentStampType.TuyetMat);
        public void OnInsertPhuLuc(IRibbonControl control) => InsertStamp(DocumentStampType.PhuLuc);

        private void InsertStamp(DocumentStampType stampType)
        {
            ExecuteSafe(() =>
            {
                Word.Document doc = _addIn.Application.ActiveDocument;
                _addIn.FormatApplier.InsertDocumentStamp(doc, _addIn.ActiveStandard, stampType);
            });
        }

        private void CreateQuickTemplate(string templateId)
        {
            ExecuteSafe(() =>
            {
                var req = TemplateRepository.CreateDefaultRequest(templateId, _addIn.CurrentSettings);
                var model = TemplateRepository.BuildDocument(req);
                Word.Document newDoc = _addIn.Application.Documents.Add();
                _addIn.TemplateBuilder.BuildIntoDocument(newDoc, model, _addIn.CurrentSettings);
            });
        }

        private DialogResult ShowOwnedDialog(Form dialog)
        {
            IWin32Window owner = DpiUiHelper.GetWordOwnerWindow(_addIn.Application);
            return owner != null ? dialog.ShowDialog(owner) : dialog.ShowDialog();
        }

        private static void ExecuteSafe(Action action)
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Đã xảy ra lỗi khi thao tác với Microsoft Word:\n" + ex.Message,
                    "V-docx",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream stream = asm.GetManifestResourceStream(resourceName))
            {
                if (stream == null)
                {
                    return null;
                }
                using (var reader = new StreamReader(stream))
                {
                    return reader.ReadToEnd();
                }
            }
        }
    }
}
