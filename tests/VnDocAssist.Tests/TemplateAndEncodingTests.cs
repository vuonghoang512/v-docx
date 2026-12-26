using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using VnDocAssist.Core.Encoding;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Proofing;
using VnDocAssist.Core.Standards;
using VnDocAssist.Core.Storage;
using VnDocAssist.Core.Templates;
using Xunit;

namespace VnDocAssist.Tests
{
    public class TemplateAndEncodingTests
    {
        [Fact]
        public void TemplateRepository_ShouldContain34BuiltInTemplatesForBothStandards()
        {
            var all = TemplateRepository.GetAll();
            Assert.Equal(34, all.Count);
            Assert.Equal(14, TemplateRepository.GetByStandard(DocumentStandard.NghiDinh30).Count);
            Assert.Equal(20, TemplateRepository.GetByStandard(DocumentStandard.HuongDan05Vptw).Count);
            Assert.Equal(5, all.Count(t => t.Id.StartsWith("HD05_UBKT_", StringComparison.OrdinalIgnoreCase)));
        }

        [Fact]
        public void BuildPartyTemplate_ShouldFollowGuidance05ExactConventions()
        {
            var settings = new AgencySettings
            {
                PartyParentAgency = "BAN CHẤP HÀNH TRUNG ƯƠNG",
                PartyIssuingAgency = "VĂN PHÒNG",
                PartyAgencyCode = "VPTW",
                PartyLocation = "Hà Nội",
                PartySignerAuthority = "T/M BAN THƯỜNG VỤ",
                PartySignerTitle = "PHÓ BÍ THƯ",
                PartySignerName = "Nguyễn Văn A"
            };

            var req = TemplateRepository.CreateDefaultRequest("HD05_TTR", settings);
            req.DocumentNumber = "5";
            req.IssueDate = new DateTime(2026, 2, 7);

            BuiltDocumentModel model = TemplateRepository.BuildDocument(req);

            Assert.Equal("ĐẢNG CỘNG SẢN VIỆT NAM", model.RightHeaderTitle);
            Assert.Null(model.RightHeaderSubtitle);
            Assert.True(model.LeftHeaderHasStar);
            Assert.False(model.LeftHeaderHasUnderline);
            Assert.Equal("Số 05-TTr/VPTW", model.DocumentNumberLine);
            Assert.Equal("Hà Nội, ngày 07 tháng 02 năm 2026", model.LocationAndDateLine);
            Assert.Contains(model.BodyBlocks, b => b.Role == BlockRole.SeparatorRule && b.Text == "-----");
            Assert.Contains(model.BodyBlocks, b => b.Role == BlockRole.Salutation && b.Text.StartsWith("Kính trình:"));
        }

        [Fact]
        public void BuildDecree30Template_ShouldFollowDecree30Conventions()
        {
            var settings = new AgencySettings
            {
                StateParentAgency = "ỦY BAN NHÂN DÂN TỈNH NGHỆ AN",
                StateIssuingAgency = "SỞ NỘI VỤ",
                StateAgencyCode = "SNV",
                StateLocation = "Nghệ An"
            };

            var req = TemplateRepository.CreateDefaultRequest("ND30_QD", settings);
            req.DocumentNumber = "9";
            req.IssueDate = new DateTime(2026, 1, 5);

            BuiltDocumentModel model = TemplateRepository.BuildDocument(req);

            Assert.Equal("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", model.RightHeaderTitle);
            Assert.Equal("Độc lập - Tự do - Hạnh phúc", model.RightHeaderSubtitle);
            Assert.False(model.LeftHeaderHasStar);
            Assert.True(model.LeftHeaderHasUnderline);
            Assert.Equal("Số: 09/QĐ-SNV", model.DocumentNumberLine);
            Assert.Equal("Nghệ An, ngày 05 tháng 01 năm 2026", model.LocationAndDateLine);
            Assert.Contains(model.BodyBlocks, b => b.Role == BlockRole.ArticleHeading && b.Text.StartsWith("Điều 1."));
        }

        [Fact]
        public void FormatProfiles_ShouldMatchGuidance05AndDecree30Values()
        {
            var nd30 = FormatProfiles.Get(DocumentStandard.NghiDinh30);
            Assert.Equal(13.0, nd30.BodyFontSizeMinPt);
            Assert.Equal(14.0, nd30.BodyFontSizeMaxPt);
            Assert.True(nd30.RecipientsHeadingItalic);
            Assert.True(nd30.SignerTitleBold);

            var hd05 = FormatProfiles.Get(DocumentStandard.HuongDan05Vptw);
            Assert.Equal(14.0, hd05.BodyFontSizeMinPt);
            Assert.Equal(15.0, hd05.BodyFontSizeMaxPt);
            Assert.True(hd05.UseExactLineSpacing);
            Assert.Equal(18.0, hd05.ExactLineSpacingMinPt);
            Assert.Equal(22.0, hd05.ExactLineSpacingMaxPt);
            Assert.True(hd05.RecipientsHeadingUnderline);
            Assert.False(hd05.SignerTitleBold);
            Assert.Equal(15.0, hd05.RightTitleFontSizePt);
        }

        [Fact]
        public void EncodingConverter_ShouldConvertTcvn3AndVniToUnicode()
        {
            Assert.Equal(LegacyVietnameseEncoding.Tcvn3, VietnameseEncodingConverter.DetectByFontName(".VnTime"));
            Assert.Equal(LegacyVietnameseEncoding.VniWindows, VietnameseEncodingConverter.DetectByFontName("VNI-Times"));
            Assert.Equal(LegacyVietnameseEncoding.Unicode, VietnameseEncodingConverter.DetectByFontName("Times New Roman"));

            string tcvn3Sample = "Céng hßa x· héi chñ nghÜa ViÖt Nam";
            string unicodeFromTcvn3 = VietnameseEncodingConverter.ConvertTcvn3ToUnicode(tcvn3Sample);
            Assert.Equal("Cộng hòa xã hội chủ nghĩa Việt Nam", unicodeFromTcvn3);

            string vniSample = "Coäng hoøa xaõ hoäi chuû nghóa Vieät Nam";
            string unicodeFromVni = VietnameseEncodingConverter.ConvertVniToUnicode(vniSample);
            Assert.Equal("Cộng hòa xã hội chủ nghĩa Việt Nam", unicodeFromVni);
        }

        [Fact]
        public void LocalSettingsStore_ShouldSaveAndLoadOfflineJson()
        {
            string tempFile = Path.Combine(Path.GetTempPath(), $"vndocassist_test_{Guid.NewGuid():N}.json");
            try
            {
                var store = new LocalSettingsStore(tempFile);
                var settings = new AgencySettings
                {
                    DefaultStandard = DocumentStandard.HuongDan05Vptw,
                    PartyIssuingAgency = "ĐẢNG ỦY PHƯỜNG A",
                    HuongDan05LineSpacingPt = 20.0
                };
                settings.CustomDictionary.Add("VPTW");

                store.Save(settings);
                AgencySettings loaded = store.Load();

                Assert.Equal(DocumentStandard.HuongDan05Vptw, loaded.DefaultStandard);
                Assert.Equal("ĐẢNG ỦY PHƯỜNG A", loaded.PartyIssuingAgency);
                Assert.Equal(20.0, loaded.HuongDan05LineSpacingPt);
                Assert.Contains("VPTW", loaded.CustomDictionary);
            }
            finally
            {
                if (File.Exists(tempFile)) File.Delete(tempFile);
            }
        }

        [Fact]
        public void AgencySettings_ShouldManageMultipleAgencyProfilesAndSigners_AndPersistAcrossRestarts()
        {
            string tempFile = Path.Combine(Path.GetTempPath(), $"vndocassist_profiles_{Guid.NewGuid():N}.json");
            string exportFile = Path.Combine(Path.GetTempPath(), $"vndocassist_export_{Guid.NewGuid():N}.json");
            try
            {
                var store = new LocalSettingsStore(tempFile);
                AgencySettings settings = store.Load();
                Assert.True(settings.SavedProfiles.Count >= 2);

                var customUnit = new AgencyProfile
                {
                    Id = "phong-hc",
                    ProfileName = "Chi bộ Văn phòng",
                    Standard = DocumentStandard.HuongDan05Vptw,
                    ParentAgency = "ĐẢNG ỦY SỞ NỘI VỤ",
                    IssuingAgency = "CHI BỘ VĂN PHÒNG",
                    AgencyCode = "CBVP",
                    Location = "Thành phố Huế",
                    SignerAuthority = "T/M CHI BỘ",
                    SignerTitle = "BÍ THƯ",
                    SignerName = "Trần Thị B"
                };
                settings.SavedProfiles.Add(customUnit);
                settings.ApplyProfile(customUnit);

                var secondSigner = new SignerPreset
                {
                    Id = "signer-pb",
                    Standard = DocumentStandard.HuongDan05Vptw,
                    Authority = "T/M CHI BỘ",
                    Title = "PHÓ BÍ THƯ",
                    FullName = "Lê Văn C"
                };
                settings.SavedSigners.Add(secondSigner);
                settings.ApplySignerPreset(secondSigner);

                store.Save(settings);
                store.SaveToFile(settings, exportFile);

                // Giả lập lần mở Word tiếp theo đọc lại từ ổ đĩa
                AgencySettings reloaded = store.Load();
                Assert.Equal("phong-hc", reloaded.ActiveProfileId);
                Assert.Equal(DocumentStandard.HuongDan05Vptw, reloaded.DefaultStandard);
                Assert.Equal("CHI BỘ VĂN PHÒNG", reloaded.PartyIssuingAgency);
                Assert.Equal("Thành phố Huế", reloaded.PartyLocation);
                Assert.Equal("PHÓ BÍ THƯ", reloaded.PartySignerTitle);
                Assert.Equal("Lê Văn C", reloaded.PartySignerName);

                AgencySettings imported = store.LoadFromFile(exportFile);
                Assert.Contains(imported.SavedProfiles, p => p.ProfileName == "Chi bộ Văn phòng");
                Assert.Contains(imported.SavedSigners, s => s.FullName == "Lê Văn C");
            }
            finally
            {
                if (File.Exists(tempFile)) File.Delete(tempFile);
                if (File.Exists(exportFile)) File.Delete(exportFile);
            }
        }

        [Theory]
        [InlineData("HD05_UBKT_QD", "QUYẾT ĐỊNH", "Đoàn kiểm tra")]
        [InlineData("HD05_UBKT_KH", "KẾ HOẠCH", "I- MỤC ĐÍCH, YÊU CẦU")]
        [InlineData("HD05_UBKT_DC", "ĐỀ CƯƠNG GỢI Ý BÁO CÁO", "I- KHÁI QUÁT ĐẶC ĐIỂM TÌNH HÌNH")]
        [InlineData("HD05_UBKT_BB", "BIÊN BẢN", "I- THÀNH PHẦN LÀM VIỆC")]
        [InlineData("HD05_UBKT_TB", "THÔNG BÁO", "I- ƯU ĐIỂM")]
        public void BuildUbktTemplates_ShouldContainSpecializedInspectionSections(
            string templateId,
            string expectedTitle,
            string expectedBodyKeyword)
        {
            var settings = new AgencySettings
            {
                PartyParentAgency = "ĐẢNG ỦY XÃ HÀM THẠNH",
                PartyIssuingAgency = "ỦY BAN KIỂM TRA",
                PartyAgencyCode = "UBKTĐU",
                PartyLocation = "Hàm Thạnh"
            };

            var req = TemplateRepository.CreateDefaultRequest(templateId, settings);
            BuiltDocumentModel model = TemplateRepository.BuildDocument(req);

            Assert.Equal("ĐẢNG CỘNG SẢN VIỆT NAM", model.RightHeaderTitle);
            Assert.True(model.LeftHeaderHasStar);
            Assert.Contains(model.BodyBlocks, b => b.Role == BlockRole.DocumentTypeTitle && b.Text == expectedTitle);
            Assert.Contains(model.BodyBlocks, b => b.Text.Contains(expectedBodyKeyword));
        }

        [Fact]
        public void ClipboardTextCleaner_ShouldStripNoiseAndJoinBrokenPdfLinesWhilePreservingHeadings()
        {
            string rawPdf =
                "I- KẾT QUẢ THỰC HIỆN\r\n" +
                "Trong năm 2026\u00A0,\u200B Ủy ban Kiểm tra Đảng ủy\r\n" +
                "đã hoàn thành tốt   nhiệm vụ kiểm tra .\r\n" +
                "- Tăng cường giám sát thường xuyên.\r\n" +
                "- Xử lý kịp thời đơn thư.\r\n\r\n" +
                "1. Nhiệm vụ trọng tâm:\r\n" +
                "Tiếp tục nâng cao chất lượng\r\n" +
                "công tác kiểm tra.";

            var merged = ClipboardTextCleaner.CleanPastedText(rawPdf, mergeBrokenPdfLines: true);
            Assert.Equal(6, merged.Count);
            Assert.Equal("I- KẾT QUẢ THỰC HIỆN", merged[0]);
            Assert.Equal("Trong năm 2026, Ủy ban Kiểm tra Đảng ủy đã hoàn thành tốt nhiệm vụ kiểm tra.", merged[1]);
            Assert.Equal("- Tăng cường giám sát thường xuyên.", merged[2]);
            Assert.Equal("- Xử lý kịp thời đơn thư.", merged[3]);
            Assert.Equal("1. Nhiệm vụ trọng tâm:", merged[4]);
            Assert.Equal("Tiếp tục nâng cao chất lượng công tác kiểm tra.", merged[5]);

            var kept = ClipboardTextCleaner.CleanPastedText(rawPdf, mergeBrokenPdfLines: false);
            Assert.Equal(8, kept.Count);
            Assert.Equal("Trong năm 2026, Ủy ban Kiểm tra Đảng ủy", kept[1]);
        }

        [Theory]
        [InlineData("ND30_GM", "GIẤY MỜI", "Thời gian:")]
        [InlineData("ND30_GGT", "GIẤY GIỚI THIỆU", "trân trọng giới thiệu")]
        [InlineData("ND30_CTR", "CHƯƠNG TRÌNH", "I. MỤC TIÊU VÀ NHIỆM VỤ TRỌNG TÂM")]
        [InlineData("ND30_HD", "HƯỚNG DẪN", "II. NỘI DUNG, TRÌNH TỰ THỰC HIỆN")]
        [InlineData("ND30_QC", "QUY CHẾ", "QUY ĐỊNH CHUNG")]
        [InlineData("ND30_QD_TL", "QUYẾT ĐỊNH", "Thành lập Ban chỉ đạo")]
        [InlineData("ND30_GXN", "GIẤY XÁC NHẬN", "Nội dung xác nhận")]
        [InlineData("HD05_GM", "GIẤY MỜI", "Thời gian:")]
        [InlineData("HD05_CTR", "CHƯƠNG TRÌNH", "I- NHIỆM VỤ TRỌNG TÂM")]
        [InlineData("HD05_KL", "KẾT LUẬN", "thống nhất kết luận")]
        [InlineData("HD05_HD", "HƯỚNG DẪN", "II- NỘI DUNG VÀ QUY TRÌNH THỰC HIỆN")]
        [InlineData("HD05_QC", "QUY CHẾ LÀM VIỆC", "Điều 1.")]
        [InlineData("HD05_BC_KD", "BÁO CÁO KIỂM ĐIỂM", "I- ƯU ĐIỂM, KẾT QUẢ ĐẠT ĐƯỢC")]
        public void BuildExtendedTemplates_ShouldProduceExpectedTitleAndBody(
            string templateId,
            string expectedTitle,
            string expectedKeyword)
        {
            var settings = new AgencySettings();
            var req = TemplateRepository.CreateDefaultRequest(templateId, settings);
            BuiltDocumentModel model = TemplateRepository.BuildDocument(req);

            Assert.Contains(model.BodyBlocks, b => b.Role == BlockRole.DocumentTypeTitle && b.Text == expectedTitle);
            Assert.Contains(model.BodyBlocks, b => b.Text.Contains(expectedKeyword));
        }

        [Fact]
        public void BuildPartySummonsCongVan_ShouldHaveCongVanHeaderSummaryAndBody()
        {
            var settings = new AgencySettings();
            var req = TemplateRepository.CreateDefaultRequest("HD05_CV_TT", settings);
            BuiltDocumentModel model = TemplateRepository.BuildDocument(req);

            Assert.Equal("ĐẢNG CỘNG SẢN VIỆT NAM", model.RightHeaderTitle);
            Assert.False(string.IsNullOrWhiteSpace(model.LeftHeaderCongVanSummary));
            Assert.Contains(model.BodyBlocks, b => b.Text.Contains("triệu tập"));
        }

        [Fact]
        public void AgencySettings_CloneSwitchStandardAndSyncSigner_ShouldKeepDataIsolatedAndSynchronized()
        {
            var live = new AgencySettings();
            live.EnsureDefaults();

            var copy = live.Clone();
            copy.SwitchStandard(DocumentStandard.HuongDan05Vptw);
            AgencyProfile party = copy.GetActiveProfile();
            Assert.Equal(DocumentStandard.HuongDan05Vptw, party.Standard);

            party.ProfileName = "UBKT Đảng ủy xã Hàm Thạnh";
            party.ParentAgency = "ĐẢNG ỦY XÃ HÀM THẠNH";
            party.IssuingAgency = "ỦY BAN KIỂM TRA";
            party.SignerName = "Nguyễn Hoàng Vương";
            party.SignerTitle = "CHỦ NHIỆM";
            copy.ApplyProfile(party);
            copy.SyncSignerFromProfile(party);

            // Bản gốc live chưa bị thay đổi trước khi bấm Lưu
            Assert.NotEqual("Nguyễn Hoàng Vương", live.PartySignerName);

            // Người ký mặc định "Nguyễn Văn A" của chuẩn Đảng đã được thay thế bằng tên thật
            Assert.DoesNotContain(copy.SavedSigners, s => s.Standard == DocumentStandard.HuongDan05Vptw && s.FullName == "Nguyễn Văn A");
            Assert.Contains(copy.SavedSigners, s => s.Standard == DocumentStandard.HuongDan05Vptw && s.FullName == "Nguyễn Hoàng Vương");

            // Khi bấm Lưu (CopyFrom) -> live được đồng bộ chính xác
            live.CopyFrom(copy);
            Assert.Equal("Nguyễn Hoàng Vương", live.PartySignerName);
            Assert.Equal("ỦY BAN KIỂM TRA", live.PartyIssuingAgency);
            Assert.Equal("UBKT Đảng ủy xã Hàm Thạnh", live.GetActiveProfile().ProfileName);
        }

        [Fact]
        public void ClipboardTextCleaner_ShouldSeparateGluedWordsFromPdfCopy()
        {
            string gluedPdf =
                "Ủy ban Kiểm tra Đảng ủy xãHàm Thạnh tổ chức thựchiện kiểm tra vănbản,cơ quan\r\n" +
                "vào ngày15tháng03 năm2026 theo quyđịnh tại1.Nội dung trọng tâm.";

            var cleaned = ClipboardTextCleaner.CleanPastedText(gluedPdf, mergeBrokenPdfLines: true);
            Assert.Single(cleaned);
            string line = cleaned[0];

            Assert.Contains("xã Hàm Thạnh", line);
            Assert.Contains("thực hiện", line);
            Assert.Contains("văn bản, cơ quan", line);
            Assert.Contains("ngày 15 tháng 03 năm 2026", line);
            Assert.Contains("quy định", line);
        }

        [Fact]
        public void All34Templates_ShouldUseHamThanhDefaultsAndSemicolonInRecipients()
        {
            var settings = new AgencySettings();
            settings.EnsureDefaults();
            Assert.Equal("Hàm Thạnh", settings.StateLocation);
            Assert.Equal("Hàm Thạnh", settings.PartyLocation);

            var all = TemplateRepository.GetAll();
            Assert.Equal(34, all.Count);

            foreach (var info in all)
            {
                var req = TemplateRepository.CreateDefaultRequest(info.Id, settings);
                BuiltDocumentModel model = TemplateRepository.BuildDocument(req);

                Assert.StartsWith("Hàm Thạnh,", model.LocationAndDateLine);

                if (model.TemplateType != DocumentTemplateType.BienBan && model.RecipientsItems.Count > 0)
                {
                    for (int i = 0; i < model.RecipientsItems.Count; i++)
                    {
                        string rec = model.RecipientsItems[i].Trim();
                        bool isLast = i == model.RecipientsItems.Count - 1;
                        Assert.False(rec.EndsWith(","), $"Mẫu {info.Id} có dòng Nơi nhận kết thúc bằng dấu phẩy: {rec}");
                        if (isLast)
                        {
                            Assert.True(rec.EndsWith("."), $"Mẫu {info.Id} dòng cuối Nơi nhận phải kết thúc bằng dấu chấm: {rec}");
                        }
                        else
                        {
                            Assert.True(rec.EndsWith(";"), $"Mẫu {info.Id} dòng Nơi nhận phải kết thúc bằng dấu chấm phẩy: {rec}");
                        }
                    }
                }
            }

            // Kiểm tra hàm chuẩn hóa khi người dùng gõ nhầm dấu phẩy cuối dòng Nơi nhận
            var reqComma = TemplateRepository.CreateDefaultRequest("HD05_CV", settings);
            reqComma.DistributionList = new List<string>
            {
                "- Thường trực Đảng ủy xã Hàm Thạnh,",
                "- Các chi bộ trực thuộc,",
                "- Lưu Văn phòng Đảng ủy,"
            };
            var builtComma = TemplateRepository.BuildDocument(reqComma);
            Assert.Equal("- Thường trực Đảng ủy xã Hàm Thạnh;", builtComma.RecipientsItems[0]);
            Assert.Equal("- Các chi bộ trực thuộc;", builtComma.RecipientsItems[1]);
            Assert.Equal("- Lưu Văn phòng Đảng ủy.", builtComma.RecipientsItems[2]);
        }

        [Fact]
        public void ProofingEngine_ShouldPopulateContextSnippetAndContextualSuggestions()
        {
            var engine = new DocumentProofingEngine();
            var snap = new DocumentSnapshot
            {
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "Đơn vị cần sử lý kịp thời các vụ việc và thực hiện công tác xát nhập theo kế hoạch."
                    }
                }
            };

            var issues = engine.Analyze(snap, DocumentStandard.HuongDan05Vptw, null, ProofingMode.SpellingOnly);
            Assert.Contains(issues, i => i.OriginalText == "sử lý" && i.SuggestedReplacement == "xử lý" && i.ContextSnippet.Contains("【sử lý】"));
            Assert.Contains(issues, i => i.OriginalText == "xát nhập" && i.SuggestedReplacement == "sáp nhập" && i.ContextSnippet.Contains("【xát nhập】"));
        }

        [Fact]
        public void DocumentAutoDetector_ShouldDetectStandardAndClassifyPreTypedDocument()
        {
            var partyLines = new[]
            {
                "ĐẢNG ỦY XÃ HÀM THẠNH",
                "ĐẢNG CỘNG SẢN VIỆT NAM",
                "Số 05-BC/UBKTĐU",
                "BÁO CÁO",
                "về việc thực hiện nhiệm vụ kiểm tra, giám sát quý I năm 2026",
                "Kính gửi: Ban Thường vụ Đảng ủy xã Hàm Thạnh.",
                "Căn cứ Quy chế làm việc của Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh;",
                "I- KẾT QUẢ THỰC HIỆN",
                "Trong quý I năm 2026, đơn vị đã hoàn thành tốt các nhiệm vụ đề ra.",
                "Nơi nhận:",
                "- Thường trực Đảng ủy xã Hàm Thạnh;",
                "- Lưu Ủy ban Kiểm tra.",
                "T/M ỦY BAN KIỂM TRA",
                "CHỦ NHIỆM",
                "Nguyễn Hoàng Vương"
            };

            // Dù người dùng đang chọn nhầm NĐ 30, bộ nhận diện vẫn tự phát hiện đúng chuẩn 05-HD/VPTW
            var partyDetected = DocumentAutoDetector.DetectStandard(partyLines, DocumentStandard.NghiDinh30);
            Assert.True(partyDetected.IsAutoDetected);
            Assert.Equal(DocumentStandard.HuongDan05Vptw, partyDetected.DetectedStandard);

            var roles = DocumentAutoDetector.ClassifyParagraphs(partyLines);
            Assert.Equal(DetectedParagraphRole.DocumentTypeTitle, roles[3]);
            Assert.Equal(DetectedParagraphRole.DocumentSummary, roles[4]);
            Assert.Equal(DetectedParagraphRole.Salutation, roles[5]);
            Assert.Equal(DetectedParagraphRole.LegalBasis, roles[6]);
            Assert.Equal(DetectedParagraphRole.SectionHeading, roles[7]);
            Assert.Equal(DetectedParagraphRole.BodyParagraph, roles[8]);
            Assert.Equal(DetectedParagraphRole.RecipientsHeading, roles[9]);
            Assert.Equal(DetectedParagraphRole.RecipientsItem, roles[10]);
            Assert.Equal(DetectedParagraphRole.RecipientsItem, roles[11]);
            Assert.Equal(DetectedParagraphRole.SignerAuthorityOrTitle, roles[12]);
            Assert.Equal(DetectedParagraphRole.SignerAuthorityOrTitle, roles[13]);
            Assert.Equal(DetectedParagraphRole.SignerName, roles[14]);

            // Ngược lại: văn bản NĐ 30 tự nhận diện đúng chuẩn NĐ 30 dù đang chọn nhầm 05-HD/VPTW
            var stateLines = new[]
            {
                "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
                "Độc lập - Tự do - Hạnh phúc",
                "Số: 15/QĐ-UBND",
                "QUYẾT ĐỊNH",
                "Về việc ban hành quy chế làm việc",
                "QUYẾT ĐỊNH:",
                "Điều 1. Ban hành kèm theo Quyết định này Quy chế làm việc.",
                "TM. ỦY BAN NHÂN DÂN"
            };
            var stateDetected = DocumentAutoDetector.DetectStandard(stateLines, DocumentStandard.HuongDan05Vptw);
            Assert.True(stateDetected.IsAutoDetected);
            Assert.Equal(DocumentStandard.NghiDinh30, stateDetected.DetectedStandard);

            var stateRoles = DocumentAutoDetector.ClassifyParagraphs(stateLines);
            Assert.Equal(DetectedParagraphRole.CenteredDecisionKeyword, stateRoles[5]);
            Assert.Equal(DetectedParagraphRole.ArticleHeading, stateRoles[6]);
        }

        [Fact]
        public void UpdateChecker_ShouldCompareVersionsParseManifestAndCheckLocalFolder()
        {
            Assert.True(VnDocAssist.Core.Services.UpdateChecker.CompareVersions("1.6.0", "1.7.0") > 0);
            Assert.Equal(0, VnDocAssist.Core.Services.UpdateChecker.CompareVersions("1.6.0", "v1.6.0.0"));
            Assert.True(VnDocAssist.Core.Services.UpdateChecker.CompareVersions("1.6.0", "1.5.0") < 0);

            // Kiểm tra giải mã update.json chuẩn
            string standardJson = "{\"version\":\"1.7.0\",\"releaseDate\":\"2027-01-10\",\"downloadUrl\":\"https://example.com/V-docx_Setup.exe\",\"releaseNotes\":\"Bản mới\"}";
            var manifest = VnDocAssist.Core.Services.UpdateChecker.ParseManifestJson(standardJson);
            Assert.NotNull(manifest);
            Assert.Equal("1.7.0", manifest.Version);
            Assert.Equal("https://example.com/V-docx_Setup.exe", manifest.DownloadUrl);

            // Kiểm tra giải mã GitHub Releases API JSON
            string ghJson = "{\"tag_name\":\"v1.8.0\",\"published_at\":\"2027-02-01T10:00:00Z\",\"body\":\"Cap nhat moi\",\"assets\":[{\"browser_download_url\":\"https://github.com/u/r/releases/download/v1.8.0/V-docx_Setup.exe\"}]}";
            var ghManifest = VnDocAssist.Core.Services.UpdateChecker.ParseManifestJson(ghJson);
            Assert.NotNull(ghManifest);
            Assert.Equal("1.8.0", ghManifest.Version);
            Assert.EndsWith("V-docx_Setup.exe", ghManifest.DownloadUrl);

            // Kiểm tra quét thư mục nội bộ LAN (có update.json + V-docx_Setup.exe) và tạo script khởi chạy an toàn
            string tempDir = Path.Combine(Path.GetTempPath(), $"vdocx_upd_{Guid.NewGuid():N}");
            Directory.CreateDirectory(tempDir);
            try
            {
                File.WriteAllText(Path.Combine(tempDir, "update.json"), standardJson);
                string fakeExe = Path.Combine(tempDir, "V-docx_Setup.exe");
                File.WriteAllText(fakeExe, "stub");

                var check = VnDocAssist.Core.Services.UpdateChecker.CheckFromFolder("1.6.0", tempDir);
                Assert.True(check.Success);
                Assert.True(check.IsUpdateAvailable);
                Assert.Equal("1.7.0", check.LatestVersion);
                Assert.Equal(fakeExe, check.LocalInstallerPath);

                string launcher = VnDocAssist.Core.Services.UpdateChecker.CreateSafeUpdateLauncherScript(fakeExe, tempDir);
                Assert.True(File.Exists(launcher));
                string scriptBody = File.ReadAllText(launcher);
                Assert.Contains("WINWORD.EXE", scriptBody);
                Assert.Contains(fakeExe, scriptBody);
            }
            finally
            {
                if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
            }
        }

        [Fact]
        public void AppMetadata_ShouldReflectVersion170AndApprovedCopyright()
        {
            Assert.Equal("V-docx", AppMetadata.AppName);
            Assert.Equal("1.7.0", AppMetadata.AppVersion);
            Assert.Contains("© 2026", AppMetadata.CopyrightNotice);
            Assert.Contains("Nguyễn Hoàng Vương", AppMetadata.CopyrightNotice);
            Assert.Contains("Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh, tỉnh Lâm Đồng", AppMetadata.AuthorUnitDisplay);
            Assert.Contains("v1.7.0", AppMetadata.ShortCopyrightLine);
        }

        [Theory]
        [InlineData(1280, 680, 1.0f)]   // Laptop nhỏ 1280x720 @ 100%
        [InlineData(1366, 728, 1.0f)]   // Laptop phổ thông 1366x768 @ 100%
        [InlineData(1920, 1030, 1.5f)]  // Full HD 14" @ 150%
        [InlineData(1920, 1010, 1.75f)] // Full HD 13" @ 175% (vùng hiển thị nhỏ nhất)
        [InlineData(2560, 1380, 1.5f)]  // 2K QHD @ 150%
        [InlineData(2880, 1720, 2.0f)]  // 2.8K OLED @ 200%
        [InlineData(3840, 2080, 2.5f)]  // 4K UHD @ 250%
        public void ResponsiveDialogBounds_ShouldAlwaysFitWorkingAreaAndNeverExceedScreen(
            int workWidth,
            int workHeight,
            float dpiScale)
        {
            // Kiểm tra hộp thoại lớn nhất (TemplateGalleryForm 900x650 & AgencySettingsForm 840x680)
            var bounds = ResponsiveLayoutCalculator.ComputeDialogBounds(
                idealWidth96: 900,
                idealHeight96: 680,
                minWidth96: 620,
                minHeight96: 430,
                dpiScale: dpiScale,
                workLeft: 0,
                workTop: 0,
                workWidth: workWidth,
                workHeight: workHeight);

            Assert.True(bounds.Width <= (int)Math.Floor(workWidth * 0.92), $"Width {bounds.Width} exceeded 92% of {workWidth}");
            Assert.True(bounds.Height <= (int)Math.Floor(workHeight * 0.90), $"Height {bounds.Height} exceeded 90% of {workHeight}");
            Assert.True(bounds.MinWidth <= bounds.Width);
            Assert.True(bounds.MinHeight <= bounds.Height);
            Assert.True(bounds.Left >= 0 && bounds.Left + bounds.Width <= workWidth);
            Assert.True(bounds.Top >= 0 && bounds.Top + bounds.Height <= workHeight);
        }

        [Fact]
        public void ResponsiveTaskPaneWidth_ShouldScaleWithDpiYetRespectSmallScreenCap()
        {
            int w1366 = ResponsiveLayoutCalculator.ComputeTaskPaneWidth(420, 340, 1.0f, 1366);
            Assert.InRange(w1366, 340, 491);

            int w1080At150 = ResponsiveLayoutCalculator.ComputeTaskPaneWidth(420, 340, 1.5f, 1920);
            Assert.InRange(w1080At150, 510, 691);

            int w4kAt200 = ResponsiveLayoutCalculator.ComputeTaskPaneWidth(420, 340, 2.0f, 3840);
            Assert.Equal(840, w4kAt200);
        }

        [Fact]
        public void ProportionalColumns_ShouldDistributeWidthCleanly()
        {
            int[] cols = ResponsiveLayoutCalculator.ComputeProportionalColumnWidths(
                clientWidth: 600,
                scrollbarAllowance: 24,
                weights: new[] { 0.41, 0.41, 0.18 },
                minWidths: new[] { 90, 90, 54 });

            Assert.Equal(3, cols.Length);
            Assert.True(cols[0] >= 200);
            Assert.True(cols[1] >= 200);
            Assert.True(cols[2] >= 90);
            Assert.Equal(576, cols[0] + cols[1] + cols[2]);
        }
    }
}
