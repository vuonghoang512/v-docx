using System.Collections.Generic;
using System.Linq;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Proofing;
using Xunit;

namespace VnDocAssist.Tests
{
    public class VietnameseSpellTests
    {
        [Theory]
        [InlineData("Đảng")]
        [InlineData("Cộng")]
        [InlineData("sản")]
        [InlineData("Việt")]
        [InlineData("Nam")]
        [InlineData("nghị")]
        [InlineData("quyết")]
        [InlineData("chương")]
        [InlineData("giải")]
        [InlineData("gìn")]
        [InlineData("giữ")]
        [InlineData("quốc")]
        [InlineData("quyền")]
        [InlineData("khuyến")]
        [InlineData("khích")]
        [InlineData("nhiễm")]
        [InlineData("nguyên")]
        [InlineData("uy")]
        [InlineData("hòa")]
        [InlineData("hoà")]
        [InlineData("thủy")]
        [InlineData("thuỷ")]
        public void ValidVietnameseSyllables_ShouldPass(string word)
        {
            var result = VietnameseSyllableValidator.Validate(word);
            Assert.True(result.IsValid, $"Từ hợp lệ '{word}' bị báo lỗi: {result.Reason}");
        }

        [Theory]
        [InlineData("nghành", "ngành")]
        [InlineData("cê", "kê")]
        [InlineData("ge", "ghe")]
        [InlineData("ka", "ca")]
        [InlineData("gha", "ga")]
        [InlineData("ngi", "nghi")]
        public void InvalidOnsetOrthography_ShouldDetectAndSuggestFix(string wrongWord, string expectedFix)
        {
            var result = VietnameseSyllableValidator.Validate(wrongWord);
            Assert.False(result.IsValid);
            Assert.Equal(expectedFix, result.SuggestedFix);
        }

        [Theory]
        [InlineData("hoac")]
        [InlineData("quyet")]
        [InlineData("lâp")]
        [InlineData("kêt")]
        [InlineData("thưc")]
        [InlineData("truwong")]
        public void StopCodaMissingToneOrTelexTypo_ShouldFail(string wrongWord)
        {
            var result = VietnameseSyllableValidator.Validate(wrongWord);
            Assert.False(result.IsValid);
        }

        [Fact]
        public void ProofingEngine_ShouldDetectAdministrativePhraseMistakes_AndAutoFix()
        {
            var engine = new DocumentProofingEngine();
            var snapshot = new DocumentSnapshot
            {
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "Đề nghị bổ xung kinh phí, sử lý kịp thời và sát nhập hai phòng ban theo qui định."
                    }
                }
            };

            var issues = engine.Analyze(snapshot, DocumentStandard.NghiDinh30);
            Assert.Contains(issues, i => i.OriginalText == "bổ xung" && i.SuggestedReplacement == "bổ sung");
            Assert.Contains(issues, i => i.OriginalText == "sử lý" && i.SuggestedReplacement == "xử lý");
            Assert.Contains(issues, i => i.OriginalText == "sát nhập" && i.SuggestedReplacement == "sáp nhập");
            Assert.Contains(issues, i => i.OriginalText == "qui định" && i.SuggestedReplacement == "quy định");

            string fixedText = engine.AutoFixParagraph(snapshot.Paragraphs[0].Text, DocumentStandard.NghiDinh30);
            Assert.Equal("Đề nghị bổ sung kinh phí, xử lý kịp thời và sáp nhập hai phòng ban theo quy định.", fixedText);
        }

        [Fact]
        public void ProofingEngine_ShouldRespectCustomDictionaryAndWhitelistedPartyAbbreviations()
        {
            var engine = new DocumentProofingEngine();
            var settings = new AgencySettings
            {
                CustomDictionary = new List<string> { "DakLak" }
            };
            var snapshot = new DocumentSnapshot
            {
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "VPTW, UBKTTW, HVCTQGHCM và UBND tỉnh DakLak triển khai theo VNeID."
                    }
                }
            };

            var issues = engine.Analyze(snapshot, DocumentStandard.HuongDan05Vptw, settings);
            Assert.DoesNotContain(issues, i => i.Category == IssueCategory.Spelling);
        }

        [Fact]
        public void ProofingEngine_ShouldDetectMixedTonePlacementStyles()
        {
            var engine = new DocumentProofingEngine();
            var snapshot = new DocumentSnapshot
            {
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "Đảng uỷ và ban chấp hành hoà đồng, nhưng lại viết hòa bình."
                    }
                }
            };

            var issues = engine.Analyze(snapshot, DocumentStandard.HuongDan05Vptw);
            Assert.Contains(issues, i => i.RuleId == "SPELL_TONE_CONSISTENCY" && i.OriginalText == "hòa");
        }

        [Fact]
        public void ValidatorAndProofingEngine_ShouldNeverFlagLoaiAndSimilarDiphthongWords()
        {
            string[] validWords =
            {
                "loại", "loài", "ngoại", "ngoài", "thoại", "hoại", "hoài", "toại", "khoái", "thoải",
                "xoáy", "loay", "hoáy", "ngoáy", "ngoẹo", "khuya", "khuỷu", "giêng", "giếng", "giềng"
            };

            foreach (string w in validWords)
            {
                var rDefault = VietnameseSyllableValidator.Validate(w, TonePlacementStyle.ConsistentOnly);
                var rOld = VietnameseSyllableValidator.Validate(w, TonePlacementStyle.OldStyle);
                var rNew = VietnameseSyllableValidator.Validate(w, TonePlacementStyle.NewStyle);

                Assert.True(rDefault.IsValid, $"Từ '{w}' bị báo lỗi (ConsistentOnly): {rDefault.Reason}");
                Assert.True(rOld.IsValid, $"Từ '{w}' bị báo lỗi (OldStyle): {rOld.Reason}");
                Assert.True(rNew.IsValid, $"Từ '{w}' bị báo lỗi (NewStyle): {rNew.Reason}");
                Assert.Null(rDefault.DetectedToneStyle);
            }

            // Văn bản có cả "Cộng hòa" (kiểu cũ) và "loại", "ngoại", "thoại", "thoải" không được báo lỗi lẫn lộn dấu thanh
            var engine = new DocumentProofingEngine();
            var snap = new DocumentSnapshot
            {
                Paragraphs = new List<ParagraphSnapshot>
                {
                    new ParagraphSnapshot
                    {
                        Index = 1,
                        Text = "Cộng hòa xã hội chủ nghĩa Việt Nam. Phân loại các loại văn bản đối ngoại, điện thoại và giải quyết thoải mái tháng giêng."
                    }
                }
            };

            var issues = engine.Analyze(snap, DocumentStandard.NghiDinh30, null, ProofingMode.SpellingOnly);
            Assert.Empty(issues);
        }
    }
}
