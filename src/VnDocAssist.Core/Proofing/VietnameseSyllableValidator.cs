using System;
using System.Collections.Generic;
using System.Text;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Proofing
{
    public sealed class SyllableValidationResult
    {
        public bool IsValid { get; set; }
        public string Reason { get; set; }
        public string SuggestedFix { get; set; }
        public bool IsTonePlacementIssue { get; set; }
        public TonePlacementStyle? DetectedToneStyle { get; set; }
    }

    /// <summary>
    /// Bộ phân tích và kiểm tra cấu tạo âm tiết tiếng Việt chuẩn (100% offline).
    /// Bắt chính xác: lỗi gõ nhầm phím Telex/VNI, sai luật c/k/q, g/gh, ng/ngh,
    /// âm tiết khép (p/t/c/ch) thiếu thanh sắc/nặng, vần không tồn tại trong tiếng Việt,
    /// và kiểm tra thống nhất quy tắc đặt dấu thanh (oà/òa, uý/úy).
    /// </summary>
    public static class VietnameseSyllableValidator
    {
        public enum ToneMark
        {
            None = 0,
            Huyen = 1,
            Sac = 2,
            Hoi = 3,
            Nga = 4,
            Nang = 5
        }

        private static readonly string[] ValidOnsets =
        {
            "ngh", "ch", "gh", "gi", "kh", "ng", "nh", "ph", "qu", "th", "tr",
            "b", "c", "d", "đ", "g", "h", "k", "l", "m", "n", "p", "r", "s", "t", "v", "x"
        };

        // Tập hợp vần tiếng Việt chuẩn (đã bỏ dấu thanh, giữ nguyên mũ/râu ă, â, ê, ô, ơ, ư)
        private static readonly HashSet<string> ValidRhymes = new HashSet<string>(StringComparer.Ordinal)
        {
            // Nguyên âm đơn mở
            "a", "ă", "â", "e", "ê", "i", "o", "ô", "ơ", "u", "ư", "y",

            // Nhóm a
            "ac", "ach", "ai", "am", "an", "ang", "anh", "ao", "ap", "at", "au", "ay",
            // Nhóm ă
            "ăc", "ăm", "ăn", "ăng", "ăp", "ăt",
            // Nhóm â
            "âc", "âm", "ân", "âng", "âp", "ât", "âu", "ây",
            // Nhóm e
            "ec", "em", "en", "eng", "eo", "ep", "et",
            // Nhóm ê
            "êch", "êm", "ên", "êng", "ênh", "êp", "êt", "êu",
            // Nhóm i / y
            "ia", "ich", "iêc", "iêm", "iên", "iêng", "iêp", "iêt", "iêu", "im", "in", "inh", "ip", "it", "iu",
            "yêm", "yên", "yêng", "yêt", "yêu",
            // Nhóm o
            "oa", "oac", "oach", "oai", "oam", "oan", "oang", "oanh", "oao", "oap", "oat", "oay",
            "oăc", "oăm", "oăn", "oăng", "oăt",
            "oc", "oe", "oem", "oen", "oeo", "oet", "oi", "om", "on", "ong", "ooc", "oong", "op", "ot",
            // Nhóm ô
            "ôc", "ôi", "ôm", "ôn", "ông", "ôp", "ôt",
            // Nhóm ơ
            "ơi", "ơm", "ơn", "ơp", "ơt",
            // Nhóm u
            "ua", "uân", "uâng", "uât", "uây", "uc", "uê", "uêch", "uên", "uênh", "uêt", "uêu",
            "ui", "um", "un", "ung", "uôc", "uôi", "uôm", "uôn", "uông", "uôt",
            "uơ", "up", "ut",
            "uy", "uya", "uych", "uyên", "uyêt", "uyn", "uynh", "uyp", "uyt", "uyu",
            // Nhóm ư
            "ưa", "ưc", "ưi", "ưm", "ưn", "ưng", "ươc", "ươi", "ươm", "ươn", "ương", "ươp", "ươt", "ươu", "ưt", "ưu"
        };

        private static readonly HashSet<string> StopCodas = new HashSet<string>(StringComparer.Ordinal)
        {
            "p", "t", "c", "ch"
        };

        private static readonly Dictionary<char, (char BaseVowel, ToneMark Tone)> VowelInfoMap =
            new Dictionary<char, (char, ToneMark)>
            {
                ['a'] = ('a', ToneMark.None), ['à'] = ('a', ToneMark.Huyen), ['á'] = ('a', ToneMark.Sac), ['ả'] = ('a', ToneMark.Hoi), ['ã'] = ('a', ToneMark.Nga), ['ạ'] = ('a', ToneMark.Nang),
                ['ă'] = ('ă', ToneMark.None), ['ằ'] = ('ă', ToneMark.Huyen), ['ắ'] = ('ă', ToneMark.Sac), ['ẳ'] = ('ă', ToneMark.Hoi), ['ẵ'] = ('ă', ToneMark.Nga), ['ặ'] = ('ă', ToneMark.Nang),
                ['â'] = ('â', ToneMark.None), ['ầ'] = ('â', ToneMark.Huyen), ['ấ'] = ('â', ToneMark.Sac), ['ẩ'] = ('â', ToneMark.Hoi), ['ẫ'] = ('â', ToneMark.Nga), ['ậ'] = ('â', ToneMark.Nang),
                ['e'] = ('e', ToneMark.None), ['è'] = ('e', ToneMark.Huyen), ['é'] = ('e', ToneMark.Sac), ['ẻ'] = ('e', ToneMark.Hoi), ['ẽ'] = ('e', ToneMark.Nga), ['ẹ'] = ('e', ToneMark.Nang),
                ['ê'] = ('ê', ToneMark.None), ['ề'] = ('ê', ToneMark.Huyen), ['ế'] = ('ê', ToneMark.Sac), ['ể'] = ('ê', ToneMark.Hoi), ['ễ'] = ('ê', ToneMark.Nga), ['ệ'] = ('ê', ToneMark.Nang),
                ['i'] = ('i', ToneMark.None), ['ì'] = ('i', ToneMark.Huyen), ['í'] = ('i', ToneMark.Sac), ['ỉ'] = ('i', ToneMark.Hoi), ['ĩ'] = ('i', ToneMark.Nga), ['ị'] = ('i', ToneMark.Nang),
                ['o'] = ('o', ToneMark.None), ['ò'] = ('o', ToneMark.Huyen), ['ó'] = ('o', ToneMark.Sac), ['ỏ'] = ('o', ToneMark.Hoi), ['õ'] = ('o', ToneMark.Nga), ['ọ'] = ('o', ToneMark.Nang),
                ['ô'] = ('ô', ToneMark.None), ['ồ'] = ('ô', ToneMark.Huyen), ['ố'] = ('ô', ToneMark.Sac), ['ổ'] = ('ô', ToneMark.Hoi), ['ỗ'] = ('ô', ToneMark.Nga), ['ộ'] = ('ô', ToneMark.Nang),
                ['ơ'] = ('ơ', ToneMark.None), ['ờ'] = ('ơ', ToneMark.Huyen), ['ớ'] = ('ơ', ToneMark.Sac), ['ở'] = ('ơ', ToneMark.Hoi), ['ỡ'] = ('ơ', ToneMark.Nga), ['ợ'] = ('ơ', ToneMark.Nang),
                ['u'] = ('u', ToneMark.None), ['ù'] = ('u', ToneMark.Huyen), ['ú'] = ('u', ToneMark.Sac), ['ủ'] = ('u', ToneMark.Hoi), ['ũ'] = ('u', ToneMark.Nga), ['ụ'] = ('u', ToneMark.Nang),
                ['ư'] = ('ư', ToneMark.None), ['ừ'] = ('ư', ToneMark.Huyen), ['ứ'] = ('ư', ToneMark.Sac), ['ử'] = ('ư', ToneMark.Hoi), ['ữ'] = ('ư', ToneMark.Nga), ['ự'] = ('ư', ToneMark.Nang),
                ['y'] = ('y', ToneMark.None), ['ỳ'] = ('y', ToneMark.Huyen), ['ý'] = ('y', ToneMark.Sac), ['ỷ'] = ('y', ToneMark.Hoi), ['ỹ'] = ('y', ToneMark.Nga), ['ỵ'] = ('y', ToneMark.Nang)
            };

        // Bảng chuyển đổi vị trí dấu thanh giữa kiểu cũ (hòa, úy) và kiểu mới (hoà, uý)
        private static readonly (string OldForm, string NewForm)[] ToneStylePairs =
        {
            ("òa", "oà"), ("óa", "oá"), ("ỏa", "oả"), ("õa", "oã"), ("ọa", "oạ"),
            ("òe", "oè"), ("óe", "oé"), ("ỏe", "oẻ"), ("õe", "oẽ"), ("ọe", "oẹ"),
            ("ùy", "uỳ"), ("úy", "uý"), ("ủy", "uỷ"), ("ũy", "uỹ"), ("ụy", "uỵ")
        };

        public static SyllableValidationResult Validate(string rawWord, TonePlacementStyle desiredToneStyle = TonePlacementStyle.ConsistentOnly)
        {
            if (string.IsNullOrWhiteSpace(rawWord))
            {
                return new SyllableValidationResult { IsValid = true };
            }

            string normalized = rawWord.Normalize(NormalizationForm.FormC);
            string lower = normalized.ToLowerInvariant();

            // Kiểm tra ký tự không thuộc bảng chữ cái tiếng Việt thuần
            foreach (char ch in lower)
            {
                if (ch == 'f' || ch == 'j' || ch == 'w' || ch == 'z')
                {
                    return new SyllableValidationResult
                    {
                        IsValid = false,
                        Reason = $"Chứa ký tự '{ch}' không thuộc bảng chữ cái tiếng Việt (có thể gõ nhầm phím Telex hoặc từ nước ngoài)."
                    };
                }
            }

            // Bóc tách phụ âm đầu + kiểm tra đặc biệt cho "gi" và "qu"
            string onset = string.Empty;
            string remainder = lower;

            if (lower.StartsWith("qu", StringComparison.Ordinal))
            {
                onset = "qu";
                remainder = lower.Substring(2);
                if (remainder.Length == 0)
                {
                    return new SyllableValidationResult
                    {
                        IsValid = false,
                        Reason = "Âm tiết 'qu' thiếu phần vần."
                    };
                }
            }
            else if (lower.StartsWith("gi", StringComparison.Ordinal))
            {
                // Xử lý cả hai trường hợp: "gì/giữ/giết" (g + i / gi + ...) và "già/giải/giờ" (gi + à...)
                if (lower.Length == 2)
                {
                    return new SyllableValidationResult { IsValid = true }; // "gi"
                }

                char third = lower[2];
                if (IsVietnameseVowel(third))
                {
                    // Ví dụ: già, giải, gió, giữ, giêng, giết -> onset="gi", remainder=lower.Substring(2)
                    // Lưu ý: "giết" -> remainder="êt" (hợp lệ), "giêng" -> "êng" (hợp lệ), "giếng" -> "êng" + sắc
                    onset = "gi";
                    remainder = lower.Substring(2);
                }
                else
                {
                    // Ví dụ: gìn, gỉ, giữ? ("giữ" có ư là nguyên âm -> vào nhánh trên); "gìn" -> "g" + "ìn"
                    onset = "g";
                    remainder = lower.Substring(1);
                }
            }
            else if (lower.Length >= 2 && lower[0] == 'g' && (lower[1] == 'ì' || lower[1] == 'í' || lower[1] == 'ỉ' || lower[1] == 'ĩ' || lower[1] == 'ị'))
            {
                // "gì", "gỉ", "gìn", "gíp"
                onset = "g";
                remainder = lower.Substring(1);
            }
            else
            {
                foreach (string candidate in ValidOnsets)
                {
                    if (lower.StartsWith(candidate, StringComparison.Ordinal))
                    {
                        onset = candidate;
                        remainder = lower.Substring(candidate.Length);
                        break;
                    }
                }
            }

            if (string.IsNullOrEmpty(remainder))
            {
                return new SyllableValidationResult
                {
                    IsValid = false,
                    Reason = $"Từ '{rawWord}' thiếu nguyên âm."
                };
            }

            // Chữ 'q' không đi với 'u'
            if (remainder[0] == 'q' || (onset == string.Empty && lower[0] == 'q'))
            {
                return new SyllableValidationResult
                {
                    IsValid = false,
                    Reason = "Trong tiếng Việt, phụ âm 'q' luôn phải đi kèm 'u' (qu)."
                };
            }

            // Phân tách phần vần thành: chuỗi không dấu thanh + kiểm tra số lượng dấu thanh
            var plainRhymeBuilder = new StringBuilder(remainder.Length);
            int toneCount = 0;
            ToneMark detectedTone = ToneMark.None;

            foreach (char ch in remainder)
            {
                if (VowelInfoMap.TryGetValue(ch, out var info))
                {
                    plainRhymeBuilder.Append(info.BaseVowel);
                    if (info.Tone != ToneMark.None)
                    {
                        toneCount++;
                        detectedTone = info.Tone;
                    }
                }
                else
                {
                    plainRhymeBuilder.Append(ch);
                }
            }

            if (toneCount > 1)
            {
                return new SyllableValidationResult
                {
                    IsValid = false,
                    Reason = $"Từ '{rawWord}' chứa nhiều hơn một dấu thanh."
                };
            }

            string plainRhyme = plainRhymeBuilder.ToString();

            // Chuẩn hóa trường hợp "qu" + "a/e/ê/y/i/ơ/ă/â..." (ví dụ: qua, quá, quận, quyết, quy, quỳnh, quét, quê)
            // Khi onset == "qu", phần remainder có thể là "a", "an", "ang", "anh", "at", "ay", "ăn", "ăng", "ăt", "ân", "âng", "ât", "ây", "e", "en", "eo", "et", "ê", "ên", "êt", "i", "it", "y", "ya", "ych", "yên", "yêt", "yn", "ynh", "yp", "yt", "ơ", "ôc" (quốc)
            bool isRhymeValid = ValidRhymes.Contains(plainRhyme);
            if (!isRhymeValid && onset == "qu")
            {
                // Với "qu", thử ghép thêm "u" vào trước remainder để kiểm tra vần "ua/uân/uê/uy/uyên/uyêt/uôc..."
                if (ValidRhymes.Contains("u" + plainRhyme) || plainRhyme == "ôc" || plainRhyme == "a" || plainRhyme == "an" || plainRhyme == "ang" || plainRhyme == "anh" || plainRhyme == "at" || plainRhyme == "ay" || plainRhyme == "ai" || plainRhyme == "ao" || plainRhyme == "am" || plainRhyme == "ap" || plainRhyme == "ac" || plainRhyme == "ach" || plainRhyme == "ăm" || plainRhyme == "ăn" || plainRhyme == "ăng" || plainRhyme == "ăt" || plainRhyme == "ăc" || plainRhyme == "ăp" || plainRhyme == "e" || plainRhyme == "en" || plainRhyme == "eo" || plainRhyme == "et" || plainRhyme == "em" || plainRhyme == "ep")
                {
                    isRhymeValid = true;
                }
            }

            if (!isRhymeValid)
            {
                return new SyllableValidationResult
                {
                    IsValid = false,
                    Reason = $"Từ '{rawWord}' có cấu tạo vần không hợp lệ trong tiếng Việt (nghi ngờ gõ sai phím)."
                };
            }

            // Kiểm tra luật chính tả phụ âm đầu: c/k, g/gh, ng/ngh
            char firstRhymeChar = plainRhyme[0];
            bool isFrontVowel = firstRhymeChar == 'e' || firstRhymeChar == 'ê' || firstRhymeChar == 'i' || firstRhymeChar == 'y';

            if ((onset == "k" || onset == "gh" || onset == "ngh") && !isFrontVowel)
            {
                string expectedOnset = onset == "k" ? "c" : (onset == "gh" ? "g" : "ng");
                string suggestion = PreserveCasing(normalized, expectedOnset + remainder);
                return new SyllableValidationResult
                {
                    IsValid = false,
                    Reason = $"Sai luật chính tả phụ âm đầu: '{onset}' chỉ đứng trước e, ê, i, y.",
                    SuggestedFix = suggestion
                };
            }

            if ((onset == "c" || onset == "ng") && (firstRhymeChar == 'e' || firstRhymeChar == 'ê' || firstRhymeChar == 'i'))
            {
                string expectedOnset = onset == "c" ? "k" : "ngh";
                string suggestion = PreserveCasing(normalized, expectedOnset + remainder);
                return new SyllableValidationResult
                {
                    IsValid = false,
                    Reason = $"Sai luật chính tả phụ âm đầu: trước '{firstRhymeChar}' phải viết '{expectedOnset}' thay vì '{onset}'.",
                    SuggestedFix = suggestion
                };
            }

            if (onset == "g" && (firstRhymeChar == 'e' || firstRhymeChar == 'ê'))
            {
                string suggestion = PreserveCasing(normalized, "gh" + remainder);
                return new SyllableValidationResult
                {
                    IsValid = false,
                    Reason = $"Sai luật chính tả phụ âm đầu: trước '{firstRhymeChar}' phải viết 'gh' thay vì 'g'.",
                    SuggestedFix = suggestion
                };
            }

            // Kiểm tra luật thanh điệu với âm tiết khép (kết thúc bằng p, t, c, ch):
            // Bắt buộc phải mang thanh Sắc hoặc Nặng!
            string coda = ExtractCoda(plainRhyme);
            if (StopCodas.Contains(coda))
            {
                if (detectedTone != ToneMark.Sac && detectedTone != ToneMark.Nang)
                {
                    return new SyllableValidationResult
                    {
                        IsValid = false,
                        Reason = $"Âm tiết kết thúc bằng '{coda}' bắt buộc phải mang dấu sắc hoặc dấu nặng (thiếu hoặc sai dấu thanh)."
                    };
                }
            }

            // Kiểm tra quy tắc đặt dấu thanh (oà/òa, oè/òe, uý/úy) - CHỈ áp dụng khi toàn bộ phần vần
            // đúng là âm tiết mở 2 nguyên âm "oa", "oe", "uy" (tuyệt đối KHÔNG áp dụng cho "oai", "oay", "oao", "oeo", "uya", "uyu"
            // như "loại", "ngoại", "thoại", "hoại", "khoái", "thoải", "loài", "ngoài", "xoáy", "ngoẹo"...)
            bool isOpenTwoVowelTonePair = plainRhyme == "oa" || plainRhyme == "oe" || plainRhyme == "uy";
            if (isOpenTwoVowelTonePair && onset != "qu")
            {
                foreach (var pair in ToneStylePairs)
                {
                    if (lower.Contains(pair.OldForm))
                    {
                        if (desiredToneStyle == TonePlacementStyle.NewStyle)
                        {
                            string fixedLower = lower.Replace(pair.OldForm, pair.NewForm);
                            return new SyllableValidationResult
                            {
                                IsValid = false,
                                IsTonePlacementIssue = true,
                                DetectedToneStyle = TonePlacementStyle.OldStyle,
                                Reason = $"Vị trí dấu thanh kiểu cũ ('{pair.OldForm}'); theo cấu hình chuẩn mới nên viết '{pair.NewForm}'.",
                                SuggestedFix = PreserveCasing(normalized, fixedLower)
                            };
                        }

                        return new SyllableValidationResult
                        {
                            IsValid = true,
                            DetectedToneStyle = TonePlacementStyle.OldStyle
                        };
                    }

                    if (lower.Contains(pair.NewForm))
                    {
                        if (desiredToneStyle == TonePlacementStyle.OldStyle)
                        {
                            string fixedLower = lower.Replace(pair.NewForm, pair.OldForm);
                            return new SyllableValidationResult
                            {
                                IsValid = false,
                                IsTonePlacementIssue = true,
                                DetectedToneStyle = TonePlacementStyle.NewStyle,
                                Reason = $"Vị trí dấu thanh kiểu mới ('{pair.NewForm}'); theo cấu hình chuẩn cũ nên viết '{pair.OldForm}'.",
                                SuggestedFix = PreserveCasing(normalized, fixedLower)
                            };
                        }

                        return new SyllableValidationResult
                        {
                            IsValid = true,
                            DetectedToneStyle = TonePlacementStyle.NewStyle
                        };
                    }
                }
            }

            return new SyllableValidationResult { IsValid = true };
        }

        private static bool IsVietnameseVowel(char ch) => VowelInfoMap.ContainsKey(ch);

        private static string ExtractCoda(string plainRhyme)
        {
            if (plainRhyme.EndsWith("ch", StringComparison.Ordinal)) return "ch";
            if (plainRhyme.EndsWith("nh", StringComparison.Ordinal)) return "nh";
            if (plainRhyme.EndsWith("ng", StringComparison.Ordinal)) return "ng";
            if (plainRhyme.Length > 0)
            {
                char last = plainRhyme[plainRhyme.Length - 1];
                if (last == 'p' || last == 't' || last == 'c' || last == 'm' || last == 'n')
                {
                    return last.ToString();
                }
            }
            return string.Empty;
        }

        public static string PreserveCasing(string original, string replacementLower)
        {
            if (string.IsNullOrEmpty(original) || string.IsNullOrEmpty(replacementLower))
            {
                return replacementLower;
            }

            bool allUpper = true;
            foreach (char c in original)
            {
                if (char.IsLetter(c) && !char.IsUpper(c))
                {
                    allUpper = false;
                    break;
                }
            }

            if (allUpper)
            {
                return replacementLower.ToUpperInvariant();
            }

            if (char.IsUpper(original[0]))
            {
                return char.ToUpperInvariant(replacementLower[0]) + replacementLower.Substring(1);
            }

            return replacementLower;
        }
    }
}
