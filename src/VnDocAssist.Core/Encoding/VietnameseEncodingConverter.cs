using System;
using System.Collections.Generic;
using System.Text;

namespace VnDocAssist.Core.Encoding
{
    public enum LegacyVietnameseEncoding
    {
        Unicode = 0,
        Tcvn3 = 1,
        VniWindows = 2
    }

    /// <summary>
    /// Bộ phát hiện và chuyển đổi bảng mã tiếng Việt cũ (TCVN3/.VnTime, VNI-Windows) sang Unicode dựng sẵn (TCVN 6909:2001).
    /// Hoạt động 100% offline.
    /// </summary>
    public static class VietnameseEncodingConverter
    {
        private static readonly Dictionary<char, char> Tcvn3ToUnicodeMap = new Dictionary<char, char>
        {
            ['µ'] = 'à', ['¸'] = 'á', ['¶'] = 'ả', ['·'] = 'ã', ['¹'] = 'ạ',
            ['¨'] = 'ă', ['»'] = 'ằ', ['¾'] = 'ắ', ['¼'] = 'ẳ', ['½'] = 'ẵ', ['Æ'] = 'ặ',
            ['©'] = 'â', ['Ç'] = 'ầ', ['Ê'] = 'ấ', ['È'] = 'ẩ', ['É'] = 'ẫ', ['Ë'] = 'ậ',
            ['®'] = 'đ',
            ['Ì'] = 'è', ['Ð'] = 'é', ['Î'] = 'ẻ', ['Ï'] = 'ẽ', ['Ñ'] = 'ẹ',
            ['ª'] = 'ê', ['Ò'] = 'ề', ['Õ'] = 'ế', ['Ó'] = 'ể', ['Ô'] = 'ễ', ['Ö'] = 'ệ',
            ['×'] = 'ì', ['Ý'] = 'í', ['Ø'] = 'ỉ', ['Ü'] = 'ĩ', ['Þ'] = 'ị',
            ['ß'] = 'ò', ['ã'] = 'ó', ['á'] = 'ỏ', ['â'] = 'õ', ['ä'] = 'ọ',
            ['«'] = 'ô', ['å'] = 'ồ', ['è'] = 'ố', ['æ'] = 'ổ', ['ç'] = 'ỗ', ['é'] = 'ộ',
            ['¬'] = 'ơ', ['ê'] = 'ờ', ['í'] = 'ớ', ['ë'] = 'ở', ['ì'] = 'ỡ', ['î'] = 'ợ',
            ['ï'] = 'ù', ['ó'] = 'ú', ['ñ'] = 'ủ', ['ò'] = 'ũ', ['ô'] = 'ụ',
            ['­'] = 'ư', ['õ'] = 'ừ', ['ø'] = 'ứ', ['ö'] = 'ử', ['÷'] = 'ữ', ['ù'] = 'ự',
            ['ú'] = 'ỳ', ['ý'] = 'ý', ['û'] = 'ỷ', ['ü'] = 'ỹ', ['þ'] = 'ỵ',
            ['¡'] = 'Ă', ['¢'] = 'Â', ['§'] = 'Đ', ['£'] = 'Ê', ['¤'] = 'Ô', ['¥'] = 'Ơ', ['¦'] = 'Ư'
        };

        // Bảng ánh xạ VNI-Windows 2 ký tự (ưu tiên kiểm tra trước) và 1 ký tự
        private static readonly Dictionary<string, string> VniTwoCharMap = new Dictionary<string, string>
        {
            ["aø"] = "à", ["aù"] = "á", ["aû"] = "ả", ["aõ"] = "ã", ["aï"] = "ạ",
            ["aê"] = "ă", ["aè"] = "ằ", ["aé"] = "ắ", ["aú"] = "ẳ", ["aü"] = "ẵ", ["aë"] = "ặ",
            ["aâ"] = "â", ["aà"] = "ầ", ["aá"] = "ấ", ["aå"] = "ẩ", ["aã"] = "ẫ", ["aä"] = "ậ",
            ["eø"] = "è", ["eù"] = "é", ["eû"] = "ẻ", ["eõ"] = "ẽ", ["eï"] = "ẹ",
            ["eâ"] = "ê", ["eà"] = "ề", ["eá"] = "ế", ["eå"] = "ể", ["eã"] = "ễ", ["eä"] = "ệ",
            ["oø"] = "ò", ["où"] = "ó", ["oû"] = "ỏ", ["oõ"] = "õ", ["oï"] = "ọ",
            ["oâ"] = "ô", ["oà"] = "ồ", ["oá"] = "ố", ["oå"] = "ổ", ["oã"] = "ỗ", ["oä"] = "ộ",
            ["ôø"] = "ờ", ["ôù"] = "ớ", ["ôû"] = "ở", ["ôõ"] = "ỡ", ["ôï"] = "ợ",
            ["uø"] = "ù", ["uù"] = "ú", ["uû"] = "ủ", ["uõ"] = "ũ", ["uï"] = "ụ",
            ["öø"] = "ừ", ["öù"] = "ứ", ["öû"] = "ử", ["öõ"] = "ữ", ["öï"] = "ự",
            ["yø"] = "ỳ", ["yù"] = "ý", ["yû"] = "ỷ", ["yõ"] = "ỹ", ["yï"] = "ỵ",

            ["AØ"] = "À", ["AÙ"] = "Á", ["AÛ"] = "Ả", ["AÕ"] = "Ã", ["AÏ"] = "Ạ",
            ["AÊ"] = "Ă", ["AÈ"] = "Ằ", ["AÉ"] = "Ắ", ["AÚ"] = "Ẳ", ["AÜ"] = "Ẵ", ["AË"] = "Ặ",
            ["AÂ"] = "Â", ["AÀ"] = "Ầ", ["AÁ"] = "Ấ", ["AÅ"] = "Ẩ", ["AÃ"] = "Ẫ", ["AÄ"] = "Ậ",
            ["EØ"] = "È", ["EÙ"] = "É", ["EÛ"] = "Ẻ", ["EÕ"] = "Ẽ", ["EÏ"] = "Ẹ",
            ["EÂ"] = "Ê", ["EÀ"] = "Ề", ["EÁ"] = "Ế", ["EÅ"] = "Ể", ["EÃ"] = "Ễ", ["EÄ"] = "Ệ",
            ["OØ"] = "Ò", ["OÙ"] = "Ó", ["OÛ"] = "Ỏ", ["OÕ"] = "Õ", ["OÏ"] = "Ọ",
            ["OÂ"] = "Ô", ["OÀ"] = "Ồ", ["OÁ"] = "Ố", ["OÅ"] = "Ổ", ["OÃ"] = "Ỗ", ["OÄ"] = "Ộ",
            ["ÔØ"] = "Ờ", ["ÔÙ"] = "Ớ", ["ÔÛ"] = "Ở", ["ÔÕ"] = "Ỡ", ["ÔÏ"] = "Ợ",
            ["UØ"] = "Ù", ["UÙ"] = "Ú", ["UÛ"] = "Ủ", ["UÕ"] = "Ũ", ["UÏ"] = "Ụ",
            ["ÖØ"] = "Ừ", ["ÖÙ"] = "Ứ", ["ÖÛ"] = "Ử", ["ÖÕ"] = "Ữ", ["ÖÏ"] = "Ự",
            ["YØ"] = "Ỳ", ["YÙ"] = "Ý", ["YÛ"] = "Ỷ", ["YÕ"] = "Ỹ", ["YÏ"] = "Ỵ"
        };

        private static readonly Dictionary<char, char> VniSingleCharMap = new Dictionary<char, char>
        {
            ['ñ'] = 'đ', ['Ñ'] = 'Đ',
            ['ì'] = 'ì', ['í'] = 'í', ['æ'] = 'ỉ', ['ó'] = 'ĩ', ['ò'] = 'ị',
            ['Ì'] = 'Ì', ['Í'] = 'Í', ['Æ'] = 'Ỉ', ['Ó'] = 'Ĩ', ['Ò'] = 'Ị',
            ['ô'] = 'ơ', ['Ô'] = 'Ơ',
            ['ö'] = 'ư', ['Ö'] = 'Ư'
        };

        public static LegacyVietnameseEncoding DetectByFontName(string fontName)
        {
            if (string.IsNullOrWhiteSpace(fontName))
            {
                return LegacyVietnameseEncoding.Unicode;
            }

            string trimmed = fontName.Trim();
            if (trimmed.StartsWith(".Vn", StringComparison.OrdinalIgnoreCase))
            {
                return LegacyVietnameseEncoding.Tcvn3;
            }

            if (trimmed.StartsWith("VNI-", StringComparison.OrdinalIgnoreCase))
            {
                return LegacyVietnameseEncoding.VniWindows;
            }

            return LegacyVietnameseEncoding.Unicode;
        }

        public static bool IsAllCapsTcvn3Font(string fontName)
        {
            return !string.IsNullOrWhiteSpace(fontName) &&
                   fontName.Trim().EndsWith("H", StringComparison.Ordinal) &&
                   fontName.Trim().StartsWith(".Vn", StringComparison.OrdinalIgnoreCase);
        }

        public static string ConvertToUnicode(string input, LegacyVietnameseEncoding sourceEncoding, bool forceUpperCase = false)
        {
            if (string.IsNullOrEmpty(input))
            {
                return input;
            }

            string result;
            switch (sourceEncoding)
            {
                case LegacyVietnameseEncoding.Tcvn3:
                    result = ConvertTcvn3ToUnicode(input);
                    break;
                case LegacyVietnameseEncoding.VniWindows:
                    result = ConvertVniToUnicode(input);
                    break;
                default:
                    result = input.Normalize(NormalizationForm.FormC);
                    break;
            }

            return forceUpperCase ? result.ToUpperInvariant() : result;
        }

        public static string ConvertTcvn3ToUnicode(string input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return input;
            }

            var sb = new StringBuilder(input.Length);
            foreach (char ch in input)
            {
                if (Tcvn3ToUnicodeMap.TryGetValue(ch, out char mapped))
                {
                    sb.Append(mapped);
                }
                else
                {
                    sb.Append(ch);
                }
            }
            return sb.ToString().Normalize(NormalizationForm.FormC);
        }

        public static string ConvertVniToUnicode(string input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return input;
            }

            var sb = new StringBuilder(input.Length);
            int i = 0;
            while (i < input.Length)
            {
                if (i + 1 < input.Length)
                {
                    string pair = input.Substring(i, 2);
                    if (VniTwoCharMap.TryGetValue(pair, out string mappedPair))
                    {
                        sb.Append(mappedPair);
                        i += 2;
                        continue;
                    }
                }

                char ch = input[i];
                if (VniSingleCharMap.TryGetValue(ch, out char mappedSingle))
                {
                    sb.Append(mappedSingle);
                }
                else
                {
                    sb.Append(ch);
                }
                i++;
            }

            return sb.ToString().Normalize(NormalizationForm.FormC);
        }
    }
}
