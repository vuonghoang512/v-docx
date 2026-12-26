using System;
using System.Collections.Generic;

namespace VnDocAssist.Core.Proofing
{
    /// <summary>
    /// Kho từ điển offline các lỗi chính tả phổ biến trong văn bản hành chính Nhà nước & văn bản Đảng,
    /// cùng danh sách từ viết tắt và thuật ngữ hợp lệ để hạn chế cảnh báo nhầm.
    /// </summary>
    public static class VietnameseSpellDictionary
    {
        /// <summary>
        /// Danh sách cụm từ (2-3 tiếng) hay viết sai chính tả trong văn bản hành chính & văn bản Đảng.
        /// Key: cụm sai (chữ thường), Value: (gợi ý đúng, giải thích ngắn).
        /// </summary>
        public static readonly Dictionary<string, (string Correct, string Explanation)> CommonPhraseMistakes =
            new Dictionary<string, (string, string)>(StringComparer.OrdinalIgnoreCase)
            {
                ["sát nhập"] = ("sáp nhập", "Chính tả chuẩn là 'sáp nhập' (gộp lại thành một)."),
                ["xát nhập"] = ("sáp nhập", "Chính tả chuẩn là 'sáp nhập' (gộp lại thành một)."),
                ["bổ xung"] = ("bổ sung", "Chính tả chuẩn là 'bổ sung' (thêm vào cho đủ)."),
                ["xác xuất"] = ("xác suất", "Chính tả chuẩn là 'xác suất'."),
                ["suất sắc"] = ("xuất sắc", "Chính tả chuẩn là 'xuất sắc'."),
                ["xuất sứ"] = ("xuất xứ", "Chính tả chuẩn là 'xuất xứ' (nguồn gốc)."),
                ["đề suất"] = ("đề xuất", "Chính tả chuẩn là 'đề xuất'."),
                ["sản suất"] = ("sản xuất", "Chính tả chuẩn là 'sản xuất'."),
                ["chuẩn đoán"] = ("chẩn đoán", "Chính tả chuẩn là 'chẩn đoán'."),
                ["thăm quan"] = ("tham quan", "Chính tả chuẩn là 'tham quan'."),
                ["sử lý"] = ("xử lý", "Chính tả chuẩn là 'xử lý'."),
                ["sử lí"] = ("xử lý", "Chính tả chuẩn trong văn bản hành chính là 'xử lý'."),
                ["chân trọng"] = ("trân trọng", "Chính tả chuẩn là 'trân trọng'."),
                ["chủ chương"] = ("chủ trương", "Chính tả chuẩn là 'chủ trương'."),
                ["trấp hành"] = ("chấp hành", "Chính tả chuẩn là 'chấp hành'."),
                ["chiển khai"] = ("triển khai", "Chính tả chuẩn là 'triển khai'."),
                ["chách nhiệm"] = ("trách nhiệm", "Chính tả chuẩn là 'trách nhiệm'."),
                ["tổ trức"] = ("tổ chức", "Chính tả chuẩn là 'tổ chức'."),
                ["trất lượng"] = ("chất lượng", "Chính tả chuẩn là 'chất lượng'."),
                ["chuyên môn"] = ("chuyên môn", "Hợp lệ"), // sẽ được lọc nếu key == value
                ["truyên môn"] = ("chuyên môn", "Chính tả chuẩn là 'chuyên môn'."),
                ["tuyên chuyền"] = ("tuyên truyền", "Chính tả chuẩn là 'tuyên truyền'."),
                ["kiểm cha"] = ("kiểm tra", "Chính tả chuẩn là 'kiểm tra'."),
                ["dám sát"] = ("giám sát", "Chính tả chuẩn là 'giám sát'."),
                ["giự thảo"] = ("dự thảo", "Chính tả chuẩn là 'dự thảo'."),
                ["dải quyết"] = ("giải quyết", "Chính tả chuẩn là 'giải quyết'."),
                ["điều trỉnh"] = ("điều chỉnh", "Chính tả chuẩn là 'điều chỉnh'."),
                ["trỉ tiêu"] = ("chỉ tiêu", "Chính tả chuẩn là 'chỉ tiêu'."),
                ["chỉ đao"] = ("chỉ đạo", "Chính tả chuẩn là 'chỉ đạo'."),
                ["kính gởi"] = ("kính gửi", "Văn bản hành chính chuẩn dùng 'Kính gửi'."),
                ["cọ sát"] = ("cọ xát", "Chính tả chuẩn là 'cọ xát'."),
                ["xúc tích"] = ("súc tích", "Chính tả chuẩn là 'súc tích' (ngắn gọn, cô đọng)."),
                ["khắc khe"] = ("khắt khe", "Chính tả chuẩn là 'khắt khe'."),
                ["tựu chung"] = ("tựu trung", "Chính tả chuẩn là 'tựu trung'."),
                ["vô hình chung"] = ("vô hình trung", "Chính tả chuẩn là 'vô hình trung'."),
                ["đường xá"] = ("đường sá", "Chính tả chuẩn là 'đường sá'."),
                ["bác sỹ"] = ("bác sĩ", "Theo chuẩn chính tả hiện hành dùng 'bác sĩ'."),
                ["nghệ sỹ"] = ("nghệ sĩ", "Theo chuẩn chính tả hiện hành dùng 'nghệ sĩ'."),
                ["chiến sỹ"] = ("chiến sĩ", "Theo chuẩn chính tả hiện hành dùng 'chiến sĩ'."),
                ["qui định"] = ("quy định", "Văn bản hành chính/Đảng thống nhất viết 'quy định'."),
                ["qui chế"] = ("quy chế", "Văn bản hành chính/Đảng thống nhất viết 'quy chế'."),
                ["qui hoạch"] = ("quy hoạch", "Văn bản hành chính/Đảng thống nhất viết 'quy hoạch'."),
                ["qui trình"] = ("quy trình", "Văn bản hành chính/Đảng thống nhất viết 'quy trình'."),
                ["qui mô"] = ("quy mô", "Văn bản hành chính/Đảng thống nhất viết 'quy mô'."),
                ["lí do"] = ("lý do", "Văn bản hành chính/Đảng thống nhất dùng 'lý do'."),
                ["quản lí"] = ("quản lý", "Văn bản hành chính/Đảng thống nhất dùng 'quản lý'."),
                ["pháp lí"] = ("pháp lý", "Văn bản hành chính/Đảng thống nhất dùng 'pháp lý'."),
                ["kĩ thuật"] = ("kỹ thuật", "Văn bản hành chính/Đảng thống nhất dùng 'kỹ thuật'."),
                ["kỉ luật"] = ("kỷ luật", "Văn bản hành chính/Đảng thống nhất dùng 'kỷ luật'."),
                ["kỉ niệm"] = ("kỷ niệm", "Văn bản hành chính/Đảng thống nhất dùng 'kỷ niệm'."),
                ["mĩ mãn"] = ("mỹ mãn", "Văn bản hành chính/Đảng thống nhất dùng 'mỹ mãn'."),
                ["ý kiến đóng góp"] = ("ý kiến đóng góp", "Hợp lệ"),
                ["báo cao"] = ("báo cáo", "Thiếu dấu sắc ở từ 'cáo'."),
                ["thông bao"] = ("thông báo", "Thiếu dấu sắc ở từ 'báo'."),
                ["phổ biếm"] = ("phổ biến", "Chính tả chuẩn là 'phổ biến'."),
                ["nhiệm vu"] = ("nhiệm vụ", "Thiếu dấu nặng ở từ 'vụ'."),
                ["thực hiên"] = ("thực hiện", "Thiếu dấu nặng ở từ 'hiện'."),
                ["hôi nghị"] = ("hội nghị", "Thiếu dấu nặng ở từ 'hội'."),
                ["đồng chi"] = ("đồng chí", "Thiếu dấu sắc ở từ 'chí'."),
                ["chính xách"] = ("chính sách", "Chính tả chuẩn là 'chính sách'."),
                ["cơ xở"] = ("cơ sở", "Chính tả chuẩn là 'cơ sở'."),
                ["sâu sát"] = ("sâu sát", "Hợp lệ"),
                ["xâu sát"] = ("sâu sát", "Chính tả chuẩn là 'sâu sát'."),
                ["bàn giao"] = ("bàn giao", "Hợp lệ"),
                ["bàn dao"] = ("bàn giao", "Chính tả chuẩn là 'bàn giao'."),
                ["tiêu chuẫn"] = ("tiêu chuẩn", "Chính tả chuẩn là 'tiêu chuẩn' (dấu hỏi)."),
                ["chỉnh đốn"] = ("chỉnh đốn", "Hợp lệ"),
                ["trỉnh đốn"] = ("chỉnh đốn", "Chính tả chuẩn là 'chỉnh đốn'."),
                ["kiện toàn"] = ("kiện toàn", "Hợp lệ"),
                ["dành dụm"] = ("dành dụm", "Hợp lệ"),
                ["giành dụm"] = ("dành dụm", "Chính tả chuẩn là 'dành dụm'."),
                ["xây dựng"] = ("xây dựng", "Hợp lệ"),
                ["sây dựng"] = ("xây dựng", "Chính tả chuẩn là 'xây dựng'."),
                ["lãng phí"] = ("lãng phí", "Hợp lệ"),
                ["lãng fí"] = ("lãng phí", "Chính tả chuẩn là 'lãng phí'."),
                ["chống tham nhũng"] = ("chống tham nhũng", "Hợp lệ"),
                ["tham những"] = ("tham nhũng", "Chính tả chuẩn là 'tham nhũng'."),
                ["đảng bộ"] = ("Đảng bộ", "Hợp lệ"),
                ["nghị quyêt"] = ("nghị quyết", "Thiếu dấu sắc ở từ 'quyết'."),
                ["quyết đinh"] = ("quyết định", "Thiếu dấu nặng ở từ 'định'."),
                ["kế hoach"] = ("kế hoạch", "Thiếu dấu nặng ở từ 'hoạch'."),
                ["tiếp tuc"] = ("tiếp tục", "Thiếu dấu nặng ở từ 'tục'."),
                ["khuyến khich"] = ("khuyến khích", "Thiếu dấu sắc ở từ 'khích'."),
                ["công tac"] = ("công tác", "Thiếu dấu sắc ở từ 'tác'."),
                ["tổ chưc"] = ("tổ chức", "Thiếu dấu sắc ở từ 'chức'."),
                ["chỉ đinh"] = ("chỉ định", "Thiếu dấu nặng ở từ 'định'."),
                ["độc lâp"] = ("độc lập", "Thiếu dấu nặng ở từ 'lập'."),
                ["hanh phúc"] = ("hạnh phúc", "Thiếu dấu nặng ở từ 'hạnh'."),
                ["hạnh phuc"] = ("hạnh phúc", "Thiếu dấu sắc ở từ 'phúc'."),
                ["phối hơp"] = ("phối hợp", "Thiếu dấu nặng ở từ 'hợp'."),
                ["tập trung"] = ("tập trung", "Hợp lệ"),
                ["tâp trung"] = ("tập trung", "Thiếu dấu nặng ở từ 'tập'."),
                ["xem xet"] = ("xem xét", "Thiếu dấu sắc ở từ 'xét'."),
                ["nhất tri"] = ("nhất trí", "Thiếu dấu sắc ở từ 'trí'."),
                ["thống nhât"] = ("thống nhất", "Thiếu dấu sắc ở từ 'nhất'."),
                ["kết luân"] = ("kết luận", "Thiếu dấu nặng ở từ 'luận'."),
                ["kêt luận"] = ("kết luận", "Thiếu dấu sắc ở từ 'kết'."),
                ["phê duyêt"] = ("phê duyệt", "Thiếu dấu nặng ở từ 'duyệt'."),
                ["nghành nghề"] = ("ngành nghề", "Sai luật chính tả ng/ngh: trước 'a' viết 'ngành'."),
                ["nghành"] = ("ngành", "Sai luật chính tả ng/ngh: trước 'a' viết 'ngành'.")
            };

        /// <summary>
        /// Từ đơn sai gõ rất phổ biến kèm gợi ý sửa trực tiếp.
        /// </summary>
        public static readonly Dictionary<string, string> CommonSingleWordFixes =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["nghành"] = "ngành",
                ["quyet"] = "quyết",
                ["quyêt"] = "quyết",
                ["hoach"] = "hoạch",
                ["lâp"] = "lập",
                ["tâp"] = "tập",
                ["hơp"] = "hợp",
                ["kêt"] = "kết",
                ["nhât"] = "nhất",
                ["duyêt"] = "duyệt",
                ["chưc"] = "chức",
                ["tuc"] = "tục",
                ["phuc"] = "phúc",
                ["xet"] = "xét",
                ["khich"] = "khích",
                ["hoac"] = "hoặc",
                ["hoăc"] = "hoặc",
                ["đươc"] = "được",
                ["trươc"] = "trước",
                ["nươc"] = "nước",
                ["bươc"] = "bước",
                ["mưc"] = "mức",
                ["mục"] = "mục",
                ["thưc"] = "thực",
                ["viêc"] = "việc",
                ["tiêp"] = "tiếp",
                ["trưc"] = "trực",
                ["thuôc"] = "thuộc",
                ["cuôc"] = "cuộc",
                ["phat"] = "phát",
                ["đat"] = "đạt",
                ["đăt"] = "đặt",
                ["măt"] = "mặt",
                ["chăt"] = "chặt",
                ["băt"] = "bắt",
                ["câp"] = "cấp",
                ["gâp"] = "gấp",
                ["lăp"] = "lắp",
                ["khăc"] = "khắc",
                ["chăc"] = "chắc",
                ["băc"] = "bắc",
                ["săc"] = "sắc",
                ["môc"] = "mốc",
                ["gôc"] = "gốc",
                ["tôc"] = "tốc",
                ["đôc"] = "độc",
                ["lôc"] = "lộc",
                ["hôp"] = "hộp",
                ["nôp"] = "nộp",
                ["gôp"] = "gộp",
                ["môt"] = "một",
                ["tôt"] = "tốt",
                ["côt"] = "cốt",
                ["bôt"] = "bột",
                ["hêt"] = "hết",
                ["biêt"] = "biết",
                ["viêt"] = "viết",
                ["thiêt"] = "thiết",
                ["chiêt"] = "chiết",
                ["nhiêt"] = "nhiệt",
                ["kiêt"] = "kiệt",
                ["diêt"] = "diệt",
                ["liêt"] = "liệt",
                ["tiêt"] = "tiết",
                ["nghiêp"] = "nghiệp",
                ["hiêp"] = "hiệp",
                ["nhiêp"] = "nhiếp",
                ["kiêp"] = "kiếp"
            };

        /// <summary>
        /// Từ viết tắt hành chính, văn bản Đảng (bao gồm danh mục mới của 05-HD/VPTW) và thuật ngữ phổ biến
        /// được miễn kiểm tra cấu tạo âm tiết tiếng Việt.
        /// </summary>
        public static readonly HashSet<string> WhitelistedTerms = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            // Viết tắt cơ quan Nhà nước & tổ chức
            "UBND", "HĐND", "QH", "CP", "TTg", "VPCP", "BNV", "BTC", "BTP", "BGDĐT", "BYT", "BCT",
            "BXD", "BGTVT", "BNNPTNT", "BTNMT", "BTTTT", "BLĐTBXH", "BVHTTDL", "BKHĐT", "BKHCN",
            "BCA", "BQP", "BNG", "NHNN", "TTCP", "TAND", "VKSND", "KTNN", "MTTQ", "MTTQVN",
            "TNHH", "CTCP", "DNNN", "ĐVSN", "CBCC", "CBCCVC", "CCVC", "NLĐ",

            // Viết tắt cơ quan Đảng (theo Quy định 399-QĐ/TW & Hướng dẫn 05-HD/VPTW)
            "TW", "TƯ", "BCH", "BTV", "BCT", "BBT", "VPTW", "BTCTW", "BTGTW", "BDVTW", "BNCTW",
            "BKTW", "BĐNTW", "UBKTTW", "ĐU", "TU", "HU", "QU", "CB", "BCĐ", "TB",
            "HVCTQGHCM", "VHLKHXHVN", "TTXVN", "QUTW", "ĐUCA", "ĐUK", "ĐUCP", "ĐUQH",

            // Ký hiệu thể loại văn bản & thẩm quyền ký
            "QĐ", "NQ", "CT", "KL", "QC", "QĐI", "TT", "HD", "TB", "BC", "KH", "QH", "CTr",
            "ĐA", "PA", "DA", "TTr", "CV", "BB", "NĐ", "NĐ-CP", "TTLT", "NQ-CP", "QĐ-TTg",
            "TM", "T/M", "KT", "TL", "TUQ", "K/g", "V/v", "v/v", "Stt", "STT", "TP", "TX", "P", "X",

            // Giấy tờ, định danh, số hóa, tin học phổ biến trong văn bản
            "CCCD", "CMND", "BHXH", "BHYT", "BHTN", "MST", "GCN", "VNeID", "VNPT", "CNTT",
            "CSDL", "CSDLQG", "DVC", "DVCTT", "TCVN", "QCVN", "ISO", "VAT", "GDP", "GRDP",
            "FDI", "ODA", "BOT", "PPP", "KPI", "OKR", "VNĐ", "VND", "USD", "EUR",
            "Word", "Excel", "PowerPoint", "Windows", "Office", "Unicode", "Times", "New", "Roman",
            "PDF", "DOC", "DOCX", "XLS", "XLSX", "PNG", "JPG", "JPEG", "XML", "JSON", "HTML",
            "Email", "E-mail", "Fax", "Website", "Web", "Internet", "Wifi", "Wi-Fi", "USB", "LAN",
            "VPN", "Zalo", "Facebook", "YouTube", "Google", "Microsoft", "App", "Online", "Offline",
            "Covid", "COVID", "SARS", "HIV", "AIDS", "ASEAN", "WTO", "UNESCO", "WHO", "UNDP",
            "kg", "km", "cm", "mm", "ml", "mg", "ha", "kW", "kWh", "MW", "MWh", "GB", "MB", "KB", "TB",
            "pt", "px", "A4", "A5", "A3"
        };

        public static bool IsIgnoredTerm(string word, ICollection<string> customDictionary)
        {
            if (string.IsNullOrWhiteSpace(word))
            {
                return true;
            }

            if (WhitelistedTerms.Contains(word))
            {
                return true;
            }

            // Số La Mã (I, II, III, IV, V, VI, VII, VIII, IX, X, XI, XII, XIII, XIV, XV, XVI...)
            if (IsRomanNumeral(word))
            {
                return true;
            }

            // Viết tắt toàn chữ in hoa (2-6 chữ cái, ví dụ: UBND, VPTW, KHCN, ĐTN)
            if (word.Length >= 2 && word.Length <= 8 && IsAllAsciiUpper(word))
            {
                return true;
            }

            if (customDictionary != null)
            {
                foreach (string custom in customDictionary)
                {
                    if (string.Equals(custom, word, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool IsRomanNumeral(string word)
        {
            if (word.Length == 0 || word.Length > 8)
            {
                return false;
            }

            foreach (char c in word)
            {
                if (c != 'I' && c != 'V' && c != 'X' && c != 'L' && c != 'C' && c != 'D' && c != 'M')
                {
                    return false;
                }
            }
            return true;
        }

        private static bool IsAllAsciiUpper(string word)
        {
            foreach (char c in word)
            {
                if (c < 'A' || c > 'Z')
                {
                    return false;
                }
            }
            return true;
        }
    }
}
