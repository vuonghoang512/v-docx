using System;
using System.Collections.Generic;
using System.Linq;
using VnDocAssist.Core.Models;
using VnDocAssist.Core.Standards;

namespace VnDocAssist.Core.Templates
{
    /// <summary>
    /// Kho 34 mẫu văn bản chuẩn offline theo Nghị định 30/2020/NĐ-CP (14 mẫu)
    /// và Hướng dẫn 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng (20 mẫu,
    /// gồm 15 mẫu Đảng chung và 5 mẫu chuyên đề Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh).
    /// </summary>
    public static class TemplateRepository
    {
        private static readonly List<TemplateMetadata> AllTemplates = new List<TemplateMetadata>
        {
            // === NHÓM 1: NGHỊ ĐỊNH 30/2020/NĐ-CP ===
            new TemplateMetadata
            {
                Id = "ND30_CV",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.CongVan,
                TypeCode = "CV",
                DisplayName = "Công văn hành chính (NĐ 30)",
                Description = "Mẫu công văn trao đổi, đề nghị, hướng dẫn công việc chuẩn Phụ lục I Nghị định 30/2020/NĐ-CP.",
                DefaultTitle = string.Empty,
                DefaultSummary = "V/v triển khai thực hiện ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_QD",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.QuyetDinh,
                TypeCode = "QĐ",
                DisplayName = "Quyết định hành chính (NĐ 30)",
                Description = "Mẫu Quyết định quy định trực tiếp / cá biệt gồm phần căn cứ và các Điều khoản chuẩn NĐ 30.",
                DefaultTitle = "QUYẾT ĐỊNH",
                DefaultSummary = "Về việc ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_TTR",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.ToTrinh,
                TypeCode = "TTr",
                DisplayName = "Tờ trình (NĐ 30)",
                Description = "Mẫu Tờ trình đề xuất chủ trương, dự thảo văn bản trình cấp có thẩm quyền xem xét, quyết định.",
                DefaultTitle = "TỜ TRÌNH",
                DefaultSummary = "Về việc đề nghị phê duyệt ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_BC",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.BaoCao,
                TypeCode = "BC",
                DisplayName = "Báo cáo (NĐ 30)",
                Description = "Mẫu Báo cáo tình hình, kết quả thực hiện nhiệm vụ công tác chuẩn NĐ 30.",
                DefaultTitle = "BÁO CÁO",
                DefaultSummary = "Kết quả thực hiện công tác ... năm ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_TB",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "TB",
                DisplayName = "Thông báo (NĐ 30)",
                Description = "Mẫu Thông báo kết luận cuộc họp, lịch công tác hoặc thông tin sự việc chuẩn NĐ 30.",
                DefaultTitle = "THÔNG BÁO",
                DefaultSummary = "Về việc ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_KH",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.KeHoach,
                TypeCode = "KH",
                DisplayName = "Kế hoạch (NĐ 30)",
                Description = "Mẫu Kế hoạch triển khai nhiệm vụ gồm Mục đích, Nội dung và Tổ chức thực hiện.",
                DefaultTitle = "KẾ HOẠCH",
                DefaultSummary = "Triển khai thực hiện ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_BB",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.BienBan,
                TypeCode = "BB",
                DisplayName = "Biên bản cuộc họp (NĐ 30)",
                Description = "Mẫu Biên bản ghi nhận diễn biến, ý kiến phát biểu và kết luận cuộc họp chuẩn NĐ 30.",
                DefaultTitle = "BIÊN BẢN",
                DefaultSummary = "Về việc họp ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_GM",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "GM",
                DisplayName = "Giấy mời họp / dự hội nghị (NĐ 30)",
                Description = "Mẫu Giấy mời họp, hội nghị hoặc làm việc chuẩn Phụ lục I NĐ 30/2020/NĐ-CP (Kính gửi, Thời gian, Địa điểm, Thành phần, Nội dung).",
                DefaultTitle = "GIẤY MỜI",
                DefaultSummary = "Dự hội nghị / cuộc họp về việc ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_GGT",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "GGT",
                DisplayName = "Giấy giới thiệu công tác (NĐ 30)",
                Description = "Mẫu Giấy giới thiệu cán bộ, công chức đi liên hệ công tác chuẩn NĐ 30 (có thời hạn giá trị sử dụng).",
                DefaultTitle = "GIẤY GIỚI THIỆU",
                DefaultSummary = "Giới thiệu cán bộ liên hệ công tác"
            },
            new TemplateMetadata
            {
                Id = "ND30_CTR",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.KeHoach,
                TypeCode = "CTr",
                DisplayName = "Chương trình công tác (NĐ 30)",
                Description = "Mẫu Chương trình công tác năm / quý / tháng gồm Nhiệm vụ trọng tâm, Lịch thực hiện và Phân công.",
                DefaultTitle = "CHƯƠNG TRÌNH",
                DefaultSummary = "Công tác ... năm ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_HD",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.KeHoach,
                TypeCode = "HD",
                DisplayName = "Hướng dẫn triển khai thực hiện (NĐ 30)",
                Description = "Mẫu văn bản Hướng dẫn nghiệp vụ, trình tự thủ tục hoặc tổ chức triển khai nhiệm vụ chuẩn NĐ 30.",
                DefaultTitle = "HƯỚNG DẪN",
                DefaultSummary = "Thực hiện ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_QC",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.QuyetDinh,
                TypeCode = "QC",
                DisplayName = "Quy chế làm việc / phối hợp (NĐ 30)",
                Description = "Mẫu Quy chế làm việc hoặc Quy chế phối hợp gồm Chương I (Quy định chung), Chương II (Nguyên tắc, chế độ làm việc), Chương III (Tổ chức thực hiện).",
                DefaultTitle = "QUY CHẾ",
                DefaultSummary = "Làm việc của ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_QD_TL",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.QuyetDinh,
                TypeCode = "QĐ",
                DisplayName = "Quyết định thành lập Ban chỉ đạo / Tổ công tác (NĐ 30)",
                Description = "Mẫu Quyết định thành lập Ban chỉ đạo, Tổ công tác hoặc Hội đồng kèm danh sách thành viên và nhiệm vụ cụ thể.",
                DefaultTitle = "QUYẾT ĐỊNH",
                DefaultSummary = "Về việc thành lập Ban chỉ đạo / Tổ công tác ..."
            },
            new TemplateMetadata
            {
                Id = "ND30_GXN",
                Standard = DocumentStandard.NghiDinh30,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "GXN",
                DisplayName = "Giấy xác nhận công tác / hồ sơ (NĐ 30)",
                Description = "Mẫu Giấy xác nhận quá trình công tác, chức vụ hoặc xác nhận hồ sơ, sự việc của cơ quan, đơn vị.",
                DefaultTitle = "GIẤY XÁC NHẬN",
                DefaultSummary = "Xác nhận quá trình công tác / sự việc ..."
            },

            // === NHÓM 2: HƯỚNG DẪN 05-HD/VPTW (VĂN BẢN CỦA ĐẢNG) ===
            new TemplateMetadata
            {
                Id = "HD05_CV",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.CongVan,
                TypeCode = "CV",
                DisplayName = "Công văn của Đảng (05-HD/VPTW)",
                Description = "Mẫu Công văn của cấp ủy/tổ chức đảng theo Hướng dẫn 05-HD/VPTW (tiêu đề Đảng 15pt, dấu *, số không dấu ':').",
                DefaultTitle = string.Empty,
                DefaultSummary = "về việc triển khai thực hiện ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_QD",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.QuyetDinh,
                TypeCode = "QĐ",
                DisplayName = "Quyết định của cấp ủy (05-HD/VPTW)",
                Description = "Mẫu Quyết định về tổ chức bộ máy, nhân sự hoặc chủ trương của cấp ủy theo Hướng dẫn 05-HD/VPTW.",
                DefaultTitle = "QUYẾT ĐỊNH",
                DefaultSummary = "về việc ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_NQ",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.NghiQuyet,
                TypeCode = "NQ",
                DisplayName = "Nghị quyết của cấp ủy / Chi bộ (05-HD/VPTW)",
                Description = "Mẫu Nghị quyết hội nghị cấp ủy hoặc chi bộ theo Quy định 399-QĐ/TW và Hướng dẫn 05-HD/VPTW.",
                DefaultTitle = "NGHỊ QUYẾT",
                DefaultSummary = "về lãnh đạo thực hiện nhiệm vụ ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_BC",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.BaoCao,
                TypeCode = "BC",
                DisplayName = "Báo cáo của Đảng (05-HD/VPTW)",
                Description = "Mẫu Báo cáo kết quả công tác xây dựng Đảng, thực hiện nhiệm vụ chính trị chuẩn 05-HD/VPTW.",
                DefaultTitle = "BÁO CÁO",
                DefaultSummary = "kết quả thực hiện nhiệm vụ công tác ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_TTR",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.ToTrinh,
                TypeCode = "TTr",
                DisplayName = "Tờ trình của Đảng (05-HD/VPTW)",
                Description = "Mẫu Tờ trình cấp ủy cấp trên (sử dụng cụm 'Kính trình:' in nghiêng 14pt đúng Phụ lục 2, 05-HD/VPTW).",
                DefaultTitle = "TỜ TRÌNH",
                DefaultSummary = "về việc đề nghị ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_TB",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "TB",
                DisplayName = "Thông báo của Đảng (05-HD/VPTW)",
                Description = "Mẫu Thông báo kết luận hội nghị cấp ủy / ban thường vụ chuẩn Hướng dẫn 05-HD/VPTW.",
                DefaultTitle = "THÔNG BÁO",
                DefaultSummary = "kết luận Hội nghị ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_KH",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.KeHoach,
                TypeCode = "KH",
                DisplayName = "Kế hoạch của Đảng (05-HD/VPTW)",
                Description = "Mẫu Kế hoạch triển khai nghị quyết, chỉ thị hoặc công tác xây dựng Đảng chuẩn 05-HD/VPTW.",
                DefaultTitle = "KẾ HOẠCH",
                DefaultSummary = "thực hiện ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_BB",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.BienBan,
                TypeCode = "BB",
                DisplayName = "Biên bản hội nghị / sinh hoạt chi bộ (05-HD/VPTW)",
                Description = "Mẫu Biên bản sinh hoạt chi bộ hoặc hội nghị cấp ủy chuẩn Hướng dẫn 05-HD/VPTW.",
                DefaultTitle = "BIÊN BẢN",
                DefaultSummary = "Hội nghị ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_GM",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "GM",
                DisplayName = "Giấy mời họp cấp ủy / Chi bộ (05-HD/VPTW)",
                Description = "Mẫu Giấy mời họp Ban Chấp hành, Ban Thường vụ hoặc sinh hoạt Chi bộ chuẩn Hướng dẫn 05-HD/VPTW.",
                DefaultTitle = "GIẤY MỜI",
                DefaultSummary = "dự Hội nghị Ban Chấp hành / Ban Thường vụ ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_CTR",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.KeHoach,
                TypeCode = "CTr",
                DisplayName = "Chương trình công tác cấp ủy (05-HD/VPTW)",
                Description = "Mẫu Chương trình công tác năm / quý / toàn khóa của Đảng ủy, Ban Thường vụ hoặc Chi bộ chuẩn 05-HD/VPTW.",
                DefaultTitle = "CHƯƠNG TRÌNH",
                DefaultSummary = "công tác năm ... của ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_KL",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "KL",
                DisplayName = "Kết luận của cấp ủy / Ban Thường vụ (05-HD/VPTW)",
                Description = "Mẫu Kết luận Hội nghị cấp ủy, Ban Thường vụ về chủ trương, nhiệm vụ trọng tâm chuẩn 05-HD/VPTW.",
                DefaultTitle = "KẾT LUẬN",
                DefaultSummary = "của Ban Thường vụ / Ban Chấp hành về ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_HD",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.KeHoach,
                TypeCode = "HD",
                DisplayName = "Hướng dẫn công tác Đảng / tuyên truyền (05-HD/VPTW)",
                Description = "Mẫu Hướng dẫn học tập nghị quyết, sinh hoạt chuyên đề, đánh giá đảng viên hoặc công tác tổ chức xây dựng Đảng.",
                DefaultTitle = "HƯỚNG DẪN",
                DefaultSummary = "về việc tổ chức thực hiện ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_QC",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.QuyetDinh,
                TypeCode = "QC",
                DisplayName = "Quy chế làm việc của Đảng ủy / Chi bộ (05-HD/VPTW)",
                Description = "Mẫu Quy chế làm việc của Ban Chấp hành Đảng bộ / Chi bộ khóa ... nhiệm kỳ ... chuẩn Hướng dẫn 05-HD/VPTW.",
                DefaultTitle = "QUY CHẾ LÀM VIỆC",
                DefaultSummary = "của Ban Chấp hành Đảng bộ / Chi bộ khóa ..., nhiệm kỳ ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_CV_TT",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.CongVan,
                TypeCode = "CV",
                DisplayName = "Công văn triệu tập hội nghị / học tập (05-HD/VPTW)",
                Description = "Mẫu Công văn triệu tập đại biểu, cấp ủy viên, đảng viên dự hội nghị quán triệt nghị quyết hoặc tập huấn nghiệp vụ.",
                DefaultTitle = string.Empty,
                DefaultSummary = "về việc triệu tập tham dự Hội nghị ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_BC_KD",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.BaoCao,
                TypeCode = "BC",
                DisplayName = "Báo cáo kiểm điểm, đánh giá tổ chức đảng (05-HD/VPTW)",
                Description = "Mẫu Báo cáo kiểm điểm tự phê bình và phê bình, đánh giá xếp loại chất lượng tập thể cấp ủy / chi bộ cuối năm.",
                DefaultTitle = "BÁO CÁO KIỂM ĐIỂM",
                DefaultSummary = "của tập thể cấp ủy / chi bộ năm ..."
            },

            // === NHÓM 3: BỘ 5 MẪU CHUYÊN ĐỀ ỦY BAN KIỂM TRA ĐẢNG ỦY (05-HD/VPTW) ===
            new TemplateMetadata
            {
                Id = "HD05_UBKT_QD",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.QuyetDinh,
                TypeCode = "QĐ",
                DisplayName = "[UBKT] Quyết định kiểm tra / giám sát (05-HD/VPTW)",
                Description = "Mẫu Quyết định kiểm tra / giám sát và thành lập Đoàn kiểm tra của Ủy ban Kiểm tra Đảng ủy theo Điều lệ Đảng và Hướng dẫn 05-HD/VPTW.",
                DefaultTitle = "QUYẾT ĐỊNH",
                DefaultSummary = "kiểm tra (giám sát) đối với ... và thành lập Đoàn kiểm tra (giám sát)"
            },
            new TemplateMetadata
            {
                Id = "HD05_UBKT_KH",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.KeHoach,
                TypeCode = "KH",
                DisplayName = "[UBKT] Kế hoạch kiểm tra / giám sát (05-HD/VPTW)",
                Description = "Mẫu Kế hoạch tiến hành cuộc kiểm tra / giám sát của Đoàn kiểm tra (Mục đích, nội dung, đối tượng, mốc thời gian, phương pháp, phân công).",
                DefaultTitle = "KẾ HOẠCH",
                DefaultSummary = "kiểm tra (giám sát) đối với ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_UBKT_DC",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.BaoCao,
                TypeCode = "ĐC",
                DisplayName = "[UBKT] Đề cương gợi ý báo cáo tự kiểm tra (05-HD/VPTW)",
                Description = "Mẫu Đề cương gợi ý báo cáo tự kiểm tra / giám sát gửi tổ chức đảng hoặc đảng viên được kiểm tra chuẩn bị báo cáo và hồ sơ.",
                DefaultTitle = "ĐỀ CƯƠNG GỢI Ý BÁO CÁO",
                DefaultSummary = "tự kiểm tra (giám sát) việc lãnh đạo, chỉ đạo và tổ chức thực hiện ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_UBKT_BB",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.BienBan,
                TypeCode = "BB",
                DisplayName = "[UBKT] Biên bản làm việc / thẩm tra, xác minh (05-HD/VPTW)",
                Description = "Mẫu Biên bản làm việc, công bố quyết định hoặc thẩm tra, xác minh của Đoàn kiểm tra / Ủy ban Kiểm tra Đảng ủy.",
                DefaultTitle = "BIÊN BẢN",
                DefaultSummary = "làm việc (thẩm tra, xác minh) về việc ..."
            },
            new TemplateMetadata
            {
                Id = "HD05_UBKT_TB",
                Standard = DocumentStandard.HuongDan05Vptw,
                TemplateType = DocumentTemplateType.ThongBao,
                TypeCode = "TB",
                DisplayName = "[UBKT] Thông báo kết luận kiểm tra / giám sát (05-HD/VPTW)",
                Description = "Mẫu Thông báo kết luận kiểm tra / giám sát của Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh (Ưu điểm, hạn chế/khuyết điểm, nguyên nhân, yêu cầu khắc phục).",
                DefaultTitle = "THÔNG BÁO",
                DefaultSummary = "kết luận kiểm tra (giám sát) đối với ..."
            }
        };

        public static IReadOnlyList<TemplateMetadata> GetAll() => AllTemplates;

        public static IReadOnlyList<TemplateMetadata> GetByStandard(DocumentStandard standard)
        {
            return AllTemplates.Where(t => t.Standard == standard).ToList();
        }

        public static TemplateMetadata GetById(string id)
        {
            return AllTemplates.FirstOrDefault(t => string.Equals(t.Id, id, StringComparison.OrdinalIgnoreCase));
        }

        public static TemplateGenerationRequest CreateDefaultRequest(string templateId, AgencySettings settings)
        {
            TemplateMetadata meta = GetById(templateId) ?? AllTemplates[0];
            settings = settings ?? new AgencySettings();

            bool isParty = meta.Standard == DocumentStandard.HuongDan05Vptw;
            bool isUbkt = meta.Id != null && meta.Id.StartsWith("HD05_UBKT_", StringComparison.OrdinalIgnoreCase);

            List<string> defaultDist;
            if (isUbkt)
            {
                defaultDist = new List<string>
                {
                    "Ủy ban Kiểm tra cấp trên (để báo cáo);",
                    "Ban Thường vụ Đảng ủy xã Hàm Thạnh (để báo cáo);",
                    "Tổ chức đảng, đảng viên được kiểm tra (để thực hiện);",
                    "Các thành viên Đoàn kiểm tra;",
                    "Lưu Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh."
                };
            }
            else if (isParty)
            {
                defaultDist = new List<string>
                {
                    "Như trên;",
                    "Ban Thường vụ Đảng ủy xã Hàm Thạnh (để báo cáo);",
                    "Các đồng chí Ủy viên Ban Chấp hành Đảng bộ xã Hàm Thạnh;",
                    "Lưu Văn phòng Đảng ủy xã Hàm Thạnh."
                };
            }
            else
            {
                defaultDist = new List<string>
                {
                    "Như trên;",
                    "Thường trực Đảng ủy, HĐND xã Hàm Thạnh (để b/c);",
                    "Chủ tịch, các Phó Chủ tịch UBND xã Hàm Thạnh;",
                    "Lưu: VT."
                };
            }

            string defaultLocation = isParty ? settings.PartyLocation : settings.StateLocation;
            if (string.IsNullOrWhiteSpace(defaultLocation))
            {
                defaultLocation = "Hàm Thạnh";
            }

            return new TemplateGenerationRequest
            {
                TemplateId = meta.Id,
                Standard = meta.Standard,
                TemplateType = meta.TemplateType,
                ParentAgency = isParty ? settings.PartyParentAgency : settings.StateParentAgency,
                IssuingAgency = isParty ? settings.PartyIssuingAgency : settings.StateIssuingAgency,
                AgencyCode = isParty ? settings.PartyAgencyCode : settings.StateAgencyCode,
                DocumentNumber = "...",
                Location = defaultLocation,
                IssueDate = DateTime.Today,
                Summary = meta.DefaultSummary,
                RecipientsHeader = isParty
                    ? "Các chi bộ trực thuộc Đảng ủy xã Hàm Thạnh;"
                    : "Các phòng, ban, đơn vị thuộc xã Hàm Thạnh;",
                DistributionList = defaultDist,
                SignerAuthority = isParty ? settings.PartySignerAuthority : settings.StateSignerAuthority,
                SignerTitle = isParty ? settings.PartySignerTitle : settings.StateSignerTitle,
                SignerName = isParty ? settings.PartySignerName : settings.StateSignerName,
                DuplexMode = settings.DefaultDuplexMode
            };
        }

        public static BuiltDocumentModel BuildDocument(TemplateGenerationRequest req)
        {
            if (req == null)
            {
                throw new ArgumentNullException(nameof(req));
            }

            TemplateMetadata meta = GetById(req.TemplateId)
                ?? AllTemplates.FirstOrDefault(t => t.Standard == req.Standard && t.TemplateType == req.TemplateType)
                ?? AllTemplates[0];

            bool isParty = req.Standard == DocumentStandard.HuongDan05Vptw;
            string numberLine = FormatProfiles.FormatDocumentNumber(req.Standard, req.DocumentNumber, meta.TypeCode, req.AgencyCode);
            string dateLine = FormatProfiles.FormatLocationAndDate(req.Location, req.IssueDate);

            var model = new BuiltDocumentModel
            {
                Standard = req.Standard,
                TemplateType = req.TemplateType,
                DuplexMode = req.DuplexMode,

                LeftHeaderParentAgency = (req.ParentAgency ?? string.Empty).Trim().ToUpperInvariant(),
                LeftHeaderIssuingAgency = (req.IssuingAgency ?? string.Empty).Trim().ToUpperInvariant(),
                LeftHeaderHasStar = isParty,
                LeftHeaderHasUnderline = !isParty,
                DocumentNumberLine = numberLine,
                LeftHeaderCongVanSummary = req.TemplateType == DocumentTemplateType.CongVan
                    ? (string.IsNullOrWhiteSpace(req.Summary) ? meta.DefaultSummary : req.Summary.Trim())
                    : null,

                RightHeaderTitle = isParty ? "ĐẢNG CỘNG SẢN VIỆT NAM" : "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
                RightHeaderSubtitle = isParty ? null : "Độc lập - Tự do - Hạnh phúc",
                RightHeaderHasUnderline = true,
                LocationAndDateLine = dateLine,

                RecipientsHeading = "Nơi nhận:",
                RecipientsItems = FormatRecipientList(req.DistributionList),
                SignerAuthority = (req.SignerAuthority ?? string.Empty).Trim().ToUpperInvariant(),
                SignerTitle = (req.SignerTitle ?? string.Empty).Trim().ToUpperInvariant(),
                SignerName = (req.SignerName ?? string.Empty).Trim()
            };

            BuildBodyBlocks(model, meta, req, isParty);
            return model;
        }

        private static List<string> FormatRecipientList(List<string> rawList)
        {
            if (rawList == null || rawList.Count == 0)
            {
                return new List<string> { "- Như trên;", "- Lưu: VT." };
            }

            var cleaned = rawList
                .Select(s => (s ?? string.Empty).Trim())
                .Where(s => s.Length > 0)
                .ToList();

            if (cleaned.Count == 0)
            {
                return new List<string> { "- Như trên;", "- Lưu: VT." };
            }

            var result = new List<string>(cleaned.Count);
            for (int i = 0; i < cleaned.Count; i++)
            {
                string line = cleaned[i];
                if (!line.StartsWith("-", StringComparison.Ordinal))
                {
                    line = "- " + line;
                }

                bool isLast = i == cleaned.Count - 1;
                if (isLast)
                {
                    if (line.EndsWith(",", StringComparison.Ordinal) || line.EndsWith(";", StringComparison.Ordinal))
                    {
                        line = line.Substring(0, line.Length - 1) + ".";
                    }
                    else if (!line.EndsWith(".", StringComparison.Ordinal))
                    {
                        line += ".";
                    }
                }
                else
                {
                    // Đảm bảo dấu chấm phẩy ";" cuối mỗi dòng Nơi nhận (không dùng dấu phẩy ",")
                    if (line.EndsWith(",", StringComparison.Ordinal))
                    {
                        line = line.Substring(0, line.Length - 1) + ";";
                    }
                    else if (!line.EndsWith(";", StringComparison.Ordinal))
                    {
                        line += ";";
                    }
                }

                result.Add(line);
            }

            return result;
        }

        private static void BuildBodyBlocks(
            BuiltDocumentModel model,
            TemplateMetadata meta,
            TemplateGenerationRequest req,
            bool isParty)
        {
            string summary = string.IsNullOrWhiteSpace(req.Summary) ? meta.DefaultSummary : req.Summary.Trim();
            string recipients = string.IsNullOrWhiteSpace(req.RecipientsHeader) ? "..." : req.RecipientsHeader.Trim();

            // Tên loại + Trích yếu (trừ Công văn đặt trích yếu ở ô 5b bên dưới số ký hiệu)
            if (req.TemplateType != DocumentTemplateType.CongVan)
            {
                model.BodyBlocks.Add(new DocumentTextBlock
                {
                    Role = BlockRole.DocumentTypeTitle,
                    Text = meta.DefaultTitle
                });
                model.BodyBlocks.Add(new DocumentTextBlock
                {
                    Role = BlockRole.DocumentSummary,
                    Text = summary
                });
                model.BodyBlocks.Add(new DocumentTextBlock
                {
                    Role = BlockRole.SeparatorRule,
                    Text = isParty ? "-----" : "_______________"
                });
            }

            if (TryBuildUbktBodyBlocks(model, meta, req) || TryBuildExtendedTemplates(model, meta, req, isParty))
            {
                return;
            }

            switch (req.TemplateType)
            {
                case DocumentTemplateType.CongVan:
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.Salutation,
                        Text = $"Kính gửi: {recipients}"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Thực hiện chương trình công tác và ý kiến chỉ đạo của cấp ủy cấp trên về ..., Đảng ủy xã Hàm Thạnh đề nghị các cấp ủy, tổ chức đảng, cơ quan, đơn vị thực hiện một số nội dung sau:"
                            : "Thực hiện chỉ đạo của ... về việc ..., UBND xã Hàm Thạnh trân trọng đề nghị Quý cơ quan, đơn vị phối hợp triển khai một số nội dung sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. [Trình bày cụ thể nội dung công việc thứ nhất, thời hạn hoàn thành và yêu cầu phối hợp]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. [Trình bày cụ thể nội dung công việc thứ hai và đầu mối liên hệ khi cần trao đổi]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Đề nghị các cơ quan, đơn vị quan tâm triển khai thực hiện nghiêm túc, báo cáo kết quả trước ngày ... tháng ... năm ...."
                            : "Rất mong nhận được sự quan tâm, phối hợp của Quý cơ quan, đơn vị./."
                    });
                    break;

                case DocumentTemplateType.QuyetDinh:
                    if (!isParty)
                    {
                        model.BodyBlocks.Add(new DocumentTextBlock
                        {
                            Role = BlockRole.CenteredBold,
                            Text = string.IsNullOrWhiteSpace(req.IssuingAgency)
                                ? "ỦY BAN NHÂN DÂN XÃ HÀM THẠNH"
                                : req.IssuingAgency.Trim().ToUpperInvariant()
                        });
                    }
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = isParty
                            ? "- Căn cứ Điều lệ Đảng Cộng sản Việt Nam;"
                            : "Căn cứ Luật Tổ chức chính quyền địa phương / chức năng, nhiệm vụ, quyền hạn của cơ quan;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = isParty
                            ? "- Căn cứ Quy chế làm việc của cấp ủy khóa ... nhiệm kỳ ...;"
                            : "Căn cứ các văn bản quy phạm pháp luật có liên quan;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = isParty
                            ? "- Xét đề nghị của Văn phòng Đảng ủy xã Hàm Thạnh."
                            : "Theo đề nghị của Trưởng phòng ..."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = isParty
                            ? $"{(string.IsNullOrWhiteSpace(req.IssuingAgency) ? "BAN THƯỜNG VỤ" : req.IssuingAgency.Trim().ToUpperInvariant())} QUYẾT ĐỊNH"
                            : "QUYẾT ĐỊNH:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 1. [Ghi rõ nội dung quyết định chủ yếu]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 2. [Quy định nhiệm vụ, quyền hạn hoặc trách nhiệm tổ chức thực hiện]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = isParty
                            ? "Điều 3. Văn phòng Đảng ủy xã Hàm Thạnh, các cơ quan tham mưu và các tổ chức, cá nhân có liên quan chịu trách nhiệm thi hành Quyết định này."
                            : "Điều 3. Quyết định này có hiệu lực thi hành kể từ ngày ký. Chánh Văn phòng, Thủ trưởng các đơn vị và cá nhân có liên quan chịu trách nhiệm thi hành Quyết định này./."
                    });
                    break;

                case DocumentTemplateType.NghiQuyet:
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "I- TÌNH HÌNH VÀ NGUYÊN NHÂN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Kết quả đạt được: [Tóm tắt khái quát những kết quả nổi bật đã đạt được]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Hạn chế, khuyết điểm và nguyên nhân: [Nêu rõ tồn tại, hạn chế và nguyên nhân chủ quan, khách quan]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "II- MỤC TIÊU, NHIỆM VỤ VÀ GIẢI PHÁP CHỦ YẾU"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Mục tiêu tổng quát và các chỉ tiêu chủ yếu: [Ghi rõ mục tiêu, chỉ tiêu phấn đấu]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Nhiệm vụ và giải pháp trọng tâm: [Liệt kê các nhóm nhiệm vụ, giải pháp cụ thể]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "III- TỔ CHỨC THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Các cấp ủy, tổ chức đảng, cơ quan, đơn vị trực thuộc tổ chức quán triệt và xây dựng kế hoạch triển khai thực hiện nghiêm túc Nghị quyết này."
                    });
                    break;

                case DocumentTemplateType.ToTrinh:
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.Salutation,
                        Text = isParty ? $"Kính trình: {recipients}" : $"Kính gửi: {recipients}"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Thực hiện nhiệm vụ được giao, cơ quan/đơn vị ... kính trình cấp có thẩm quyền xem xét, quyết định nội dung sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "I- SỰ CẦN THIẾT VÀ CĂN CỨ ĐỀ XUẤT" : "I. SỰ CẦN THIẾT VÀ CƠ SỞ PHÁP LÝ"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "[Trình bày căn cứ, cơ sở thực tiễn và sự cần thiết phải ban hành/phê duyệt]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "II- NỘI DUNG CHỦ YẾU TRÌNH XEM XÉT" : "II. NỘI DUNG CHÍNH CỦA ĐỀ XUẤT"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "[Trình bày tóm tắt nội dung phương án, dự thảo, nguồn lực thực hiện]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "III- ĐỀ XUẤT, KIẾN NGHỊ" : "III. KIẾN NGHỊ, ĐỀ XUẤT"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Kính trình cấp có thẩm quyền xem xét, cho ý kiến chỉ đạo và phê duyệt."
                            : "Kính trình cấp có thẩm quyền xem xét, quyết định./."
                    });
                    break;

                case DocumentTemplateType.BaoCao:
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "I- KẾT QUẢ THỰC HIỆN NHIỆM VỤ" : "I. TÌNH HÌNH VÀ KẾT QUẢ THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Công tác lãnh đạo, chỉ đạo điều hành: [Trình bày cụ thể các văn bản đã ban hành, hoạt động triển khai]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Kết quả thực hiện các mặt công tác trọng tâm: [Trình bày số liệu, kết quả đạt được]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "II- ĐÁNH GIÁ CHUNG" : "II. ĐÁNH GIÁ CHUNG"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Ưu điểm: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Hạn chế, khó khăn và nguyên nhân: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "III- PHƯƠNG HƯỚNG, NHIỆM VỤ THỜI GIAN TỚI" : "III. PHƯƠNG HƯỚNG, NHIỆM VỤ TRỌNG TÂM"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "[Nêu các nhiệm vụ trọng tâm và kiến nghị, đề xuất (nếu có)]."
                            : "[Nêu các nhiệm vụ, giải pháp trọng tâm thời gian tới và kiến nghị, đề xuất]./."
                    });
                    break;

                case DocumentTemplateType.ThongBao:
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"Ngày {req.IssueDate:dd/MM/yyyy}, tại ..., đã diễn ra hội nghị/cuộc họp về ... dưới sự chủ trì của đồng chí .... Sau khi nghe báo cáo và ý kiến thảo luận của các đại biểu dự họp, hội nghị thống nhất thông báo như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. [Ghi rõ nội dung kết luận hoặc thông báo thứ nhất]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. [Ghi rõ phân công nhiệm vụ, thời hạn hoàn thành và cơ quan đầu mối]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Đảng ủy xã Hàm Thạnh thông báo để các chi bộ, tổ chức đảng, cơ quan, đơn vị biết và triển khai thực hiện."
                            : "UBND xã Hàm Thạnh thông báo để các cơ quan, đơn vị, cá nhân có liên quan biết và tổ chức thực hiện./."
                    });
                    break;

                case DocumentTemplateType.KeHoach:
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "I- MỤC ĐÍCH, YÊU CẦU" : "I. MỤC ĐÍCH, YÊU CẦU"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Mục đích: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Yêu cầu: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "II- NỘI DUNG VÀ TIẾN ĐỘ THỰC HIỆN" : "II. NỘI DUNG, NHIỆM VỤ VÀ TIẾN ĐỘ THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Nội dung công việc 1: [Đơn vị chủ trì, đơn vị phối hợp, thời gian hoàn thành]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Nội dung công việc 2: [Đơn vị chủ trì, đơn vị phối hợp, thời gian hoàn thành]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "III- TỔ CHỨC THỰC HIỆN" : "III. TỔ CHỨC THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Các cơ quan, đơn vị căn cứ Kế hoạch này xây dựng kế hoạch cụ thể, định kỳ báo cáo kết quả thực hiện về Văn phòng Đảng ủy xã Hàm Thạnh."
                            : "Thủ trưởng các đơn vị liên quan tổ chức triển khai thực hiện nghiêm túc Kế hoạch này, kịp thời báo cáo khó khăn, vướng mắc để xem xét, giải quyết./."
                    });
                    break;

                case DocumentTemplateType.BienBan:
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"1. Thời gian: Bắt đầu vào lúc ... giờ ... phút, ngày {req.IssueDate:dd/MM/yyyy}."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Địa điểm: Tại Hội trường xã Hàm Thạnh"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Thành phần tham dự: Tổng số ... đồng chí/thành viên (có mặt: ...; vắng mặt: ..., có lý do: ...)."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Chủ tọa / Chủ trì: Đồng chí/Ông (Bà) ..., chức vụ: ..."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Thư ký / Người ghi biên bản: Đồng chí/Ông (Bà) ..., chức vụ: ..."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "4. Diễn biến và nội dung cuộc họp"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Phần trình bày báo cáo/đề dẫn: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Ý kiến thảo luận của các đại biểu: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Kết luận của Chủ tọa: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Hội nghị kết thúc vào lúc ... giờ ... phút cùng ngày. Biên bản đã được thông qua trước hội nghị."
                            : "Cuộc họp kết thúc vào lúc ... giờ ... phút cùng ngày. Biên bản được lập thành ... bản có giá trị như nhau./."
                    });
                    // Biên bản có cột trái là Thư ký, cột phải là Chủ tọa
                    model.RecipientsHeading = isParty ? "NGƯỜI GHI BIÊN BẢN" : "THƯ KÝ";
                    model.RecipientsItems = new List<string> { "(Ký và ghi rõ họ tên)" };
                    model.SignerAuthority = string.Empty;
                    model.SignerTitle = "CHỦ TỌA";
                    break;
            }
        }

        private static bool TryBuildUbktBodyBlocks(
            BuiltDocumentModel model,
            TemplateMetadata meta,
            TemplateGenerationRequest req)
        {
            if (meta == null || string.IsNullOrEmpty(meta.Id) ||
                !meta.Id.StartsWith("HD05_UBKT_", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            string issuingUpper = string.IsNullOrWhiteSpace(req.IssuingAgency)
                ? "ỦY BAN KIỂM TRA ĐẢNG ỦY XÃ HÀM THẠNH"
                : req.IssuingAgency.Trim().ToUpperInvariant();

            switch (meta.Id.ToUpperInvariant())
            {
                case "HD05_UBKT_QD":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = "- Căn cứ Điều lệ Đảng Cộng sản Việt Nam;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = "- Căn cứ Quy định của Ban Chấp hành Trung ương về công tác kiểm tra, giám sát và kỷ luật của Đảng;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = "- Căn cứ Quy chế làm việc và Chương trình kiểm tra, giám sát năm ... của Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh,"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = $"{issuingUpper} QUYẾT ĐỊNH"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 1. Kiểm tra (giám sát) đối với [Tên tổ chức đảng / đảng viên được kiểm tra] về việc lãnh đạo, chỉ đạo và tổ chức thực hiện [...]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Mốc thời gian kiểm tra (giám sát): Từ ngày .../.../... đến ngày .../.../...."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 2. Thành lập Đoàn kiểm tra (giám sát) gồm các đồng chí có tên sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Đồng chí ..., chức vụ ... - Trưởng đoàn;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Đồng chí ..., chức vụ ... - Phó Trưởng đoàn (nếu có);"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Đồng chí ..., chức vụ ... - Thành viên kiêm Thư ký."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 3. Đoàn kiểm tra (giám sát) có nhiệm vụ xây dựng kế hoạch, đề cương gợi ý báo cáo, tiến hành kiểm tra theo đúng quy trình, quy định của Đảng và báo cáo kết quả về Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh (hoàn thành trước ngày .../.../...). Đoàn tự giải thể sau khi hoàn thành nhiệm vụ."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 4. Tổ chức đảng (đảng viên) được kiểm tra, các đồng chí có tên tại Điều 2 và các tổ chức, cá nhân có liên quan chịu trách nhiệm thi hành Quyết định này."
                    });
                    return true;

                case "HD05_UBKT_KH":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Thực hiện Quyết định số ...-QĐ/UBKTĐU ngày .../.../... của Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh về việc kiểm tra (giám sát) đối với ..., Đoàn kiểm tra xây dựng Kế hoạch tiến hành kiểm tra (giám sát) như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "I- MỤC ĐÍCH, YÊU CẦU"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Mục đích: Đánh giá đúng ưu điểm, kết quả đạt được; chỉ rõ hạn chế, khuyết điểm, nguyên nhân và trách nhiệm (nếu có); kịp thời chấn chỉnh, phát huy ưu điểm, khắc phục tồn tại."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Yêu cầu: Thực hiện nghiêm túc, khách quan, trung thực, đúng nguyên tắc, quy trình, quy định của Đảng; không làm ảnh hưởng đến hoạt động thường xuyên của đơn vị."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "II- NỘI DUNG, ĐỐI TƯỢNG VÀ MỐC THỜI GIAN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Nội dung kiểm tra (giám sát): [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Đối tượng được kiểm tra (giám sát): [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Mốc thời gian kiểm tra: Từ ngày .../.../... đến ngày .../.../...."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "III- PHƯƠNG PHÁP, LỊCH TRÌNH VÀ PHÂN CÔNG NHIỆM VỤ"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Phương pháp: Nghiên cứu báo cáo tự kiểm tra, kiểm tra hồ sơ, sổ sách, tài liệu liên quan; làm việc trực tiếp với tập thể cấp ủy, đảng viên và xác minh khi cần thiết."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Lịch trình thực hiện: Công bố quyết định (ngày ...); đối tượng nộp báo cáo tự kiểm tra (trước ngày ...); thẩm tra, xác minh (từ ngày ... đến ngày ...); thông qua dự thảo báo cáo kết quả và trình Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh xem xét, kết luận (trước ngày ...)."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Phân công thành viên Đoàn: [Ghi rõ trách nhiệm của Trưởng đoàn, Thư ký và từng thành viên]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Trên đây là Kế hoạch kiểm tra (giám sát) của Đoàn; đề nghị tổ chức đảng (đảng viên) được kiểm tra và các thành viên Đoàn phối hợp triển khai thực hiện nghiêm túc."
                    });
                    return true;

                case "HD05_UBKT_DC":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ItalicNote,
                        Text = "(Kèm theo Kế hoạch số ...-KH/UBKTĐU ngày .../.../... của Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh)"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "I- KHÁI QUÁT ĐẶC ĐIỂM TÌNH HÌNH"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Nêu ngắn gọn đặc điểm tổ chức bộ máy, tổng số đảng viên, thuận lợi và khó khăn liên quan trực tiếp đến nội dung kiểm tra (giám sát)."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "II- KẾT QUẢ THỰC HIỆN NỘI DUNG ĐƯỢC KIỂM TRA (GIÁM SÁT)"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Công tác lãnh đạo, chỉ đạo, quán triệt và ban hành văn bản triển khai thực hiện (nêu rõ số lượng văn bản, nghị quyết, chương trình, kế hoạch đã ban hành)."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Kết quả tổ chức thực hiện cụ thể theo từng nội dung yêu cầu (có số liệu minh chứng, đối chiếu với chỉ tiêu, nhiệm vụ được giao)."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "III- ĐÁNH GIÁ CHUNG"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Ưu điểm nổi bật: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Hạn chế, khuyết điểm và nguyên nhân (khách quan, chủ quan) gắn với trách nhiệm của tập thể, cá nhân có liên quan: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "IV- PHƯƠNG HƯỚNG KHẮC PHỤC VÀ KIẾN NGHỊ, ĐỀ XUẤT"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Biện pháp, lộ trình khắc phục hạn chế, khuyết điểm trong thời gian tới."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Kiến nghị, đề xuất với cấp ủy, Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh (nếu có)."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ItalicNote,
                        Text = "Lưu ý: Báo cáo tự kiểm tra gửi về Đoàn kiểm tra trước ngày .../.../... kèm theo đầy đủ hồ sơ, nghị quyết, sổ sách, tài liệu minh chứng liên quan."
                    });
                    return true;

                case "HD05_UBKT_BB":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"Hôm nay, vào lúc ... giờ ... phút, ngày {req.IssueDate:dd} tháng {req.IssueDate:MM} năm {req.IssueDate:yyyy}, tại Trụ sở Đảng ủy xã Hàm Thạnh."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "I- THÀNH PHẦN LÀM VIỆC"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Đại diện Đoàn kiểm tra (Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh): Đồng chí ... - Trưởng đoàn; Đồng chí ... - Thành viên kiêm Thư ký."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Đại diện tổ chức đảng / cá nhân làm việc: Đồng chí ..., chức vụ: ..."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "II- NỘI DUNG LÀM VIỆC / THẨM TRA, XÁC MINH"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Đại diện Đoàn kiểm tra nêu mục đích, yêu cầu, nội dung làm việc (hoặc công bố Quyết định, Kế hoạch kiểm tra)."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Ý kiến trình bày, giải trình và cung cấp hồ sơ, tài liệu của tổ chức đảng / cá nhân: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Trao đổi, làm rõ các nội dung liên quan và thống nhất của hai bên: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Buổi làm việc kết thúc vào lúc ... giờ ... phút cùng ngày. Biên bản đã được đọc lại cho các thành phần dự họp cùng nghe, thống nhất nội dung và ký xác nhận; lập thành 02 bản có giá trị như nhau (01 bản lưu hồ sơ Đoàn kiểm tra, 01 bản giao đối tượng kiểm tra)."
                    });
                    model.RecipientsHeading = "ĐẠI DIỆN ĐỐI TƯỢNG KIỂM TRA";
                    model.RecipientsItems = new List<string> { "(Ký và ghi rõ họ tên)" };
                    model.SignerAuthority = "ĐẠI DIỆN ĐOÀN KIỂM TRA";
                    model.SignerTitle = "TRƯỞNG ĐOÀN";
                    return true;

                case "HD05_UBKT_TB":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"Thực hiện Quyết định số ...-QĐ/UBKTĐU ngày .../.../... của Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh; tại kỳ họp ngày {req.IssueDate:dd/MM/yyyy}, sau khi nghe Đoàn kiểm tra báo cáo kết quả kiểm tra (giám sát) đối với ... và ý kiến thảo luận, Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh kết luận và thông báo như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "I- ƯU ĐIỂM"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. [Ghi nhận kết quả lãnh đạo, chỉ đạo và tổ chức thực hiện đạt được]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. [Các mặt làm tốt, mô hình hiệu quả cần tiếp tục phát huy]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "II- HẠN CHẾ, KHUYẾT ĐIỂM VÀ NGUYÊN NHÂN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Hạn chế, khuyết điểm: [Chỉ rõ các tồn tại cụ thể theo từng nội dung kiểm tra]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Nguyên nhân và trách nhiệm: [Phân tích nguyên nhân khách quan, chủ quan và trách nhiệm của tập thể, cá nhân]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "III- YÊU CẦU VÀ KIẾN NGHỊ"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Yêu cầu [tổ chức đảng / đảng viên được kiểm tra] tiếp tục phát huy ưu điểm; xây dựng kế hoạch khắc phục dứt điểm các hạn chế, khuyết điểm đã nêu và báo cáo kết quả khắc phục về Ủy ban Kiểm tra Đảng ủy xã Hàm Thạnh trước ngày .../.../...."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Giao đồng chí Ủy viên Ủy ban Kiểm tra phụ trách địa bàn theo dõi, đôn đốc việc thực hiện Thông báo kết luận này."
                    });
                    return true;
            }

            return false;
        }

        private static bool TryBuildExtendedTemplates(
            BuiltDocumentModel model,
            TemplateMetadata meta,
            TemplateGenerationRequest req,
            bool isParty)
        {
            if (meta == null || string.IsNullOrEmpty(meta.Id))
            {
                return false;
            }

            string recipients = string.IsNullOrWhiteSpace(req.RecipientsHeader) ? "..." : req.RecipientsHeader.Trim();
            string issuing = string.IsNullOrWhiteSpace(req.IssuingAgency) ? "UBND XÃ HÀM THẠNH" : req.IssuingAgency.Trim();
            string issuingUpper = issuing.ToUpperInvariant();

            switch (meta.Id.ToUpperInvariant())
            {
                case "ND30_GM":
                case "HD05_GM":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.Salutation,
                        Text = $"Kính gửi: {recipients}"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? $"{issuing} trân trọng kính mời đồng chí tham dự Hội nghị / cuộc họp với các nội dung cụ thể như sau:"
                            : $"{issuing} trân trọng kính mời Ông (Bà) / Quý cơ quan tham dự cuộc họp (hội nghị) với các nội dung cụ thể như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"1. Thời gian: Vào lúc ... giờ ... phút, ngày ... tháng {req.IssueDate:MM} năm {req.IssueDate:yyyy}."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Địa điểm: Tại Hội trường xã Hàm Thạnh"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Thành phần tham dự: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "4. Nội dung và tài liệu chuẩn bị: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Đề nghị các đồng chí sắp xếp công việc đến dự đầy đủ, đúng thời gian quy định."
                            : "Rất mong Quý đại biểu sắp xếp thời gian đến dự đầy đủ, đúng giờ để cuộc họp đạt kết quả tốt./."
                    });
                    return true;

                case "ND30_GGT":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.Salutation,
                        Text = $"Kính gửi: {recipients}"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"{issuing} trân trọng giới thiệu:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Ông (Bà): ................................................................."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Chức vụ / Đơn vị công tác: ...................................................."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Số CCCD: .................................................................."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Được cử đến Quý cơ quan để liên hệ công tác về việc: [...]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Đề nghị Quý cơ quan quan tâm, tạo điều kiện giúp đỡ Ông (Bà) có tên trên hoàn thành nhiệm vụ."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ItalicNote,
                        Text = $"Giấy giới thiệu này có giá trị đến hết ngày ... tháng {req.IssueDate:MM} năm {req.IssueDate:yyyy}./."
                    });
                    return true;

                case "ND30_GXN":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"{issuing} xác nhận:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Ông (Bà): .....................................  Sinh ngày: .../.../...."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Số CCCD: .......................... cấp ngày .../.../... tại .................."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Chức vụ, đơn vị công tác hiện nay: [...]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- Nội dung xác nhận: [Ghi rõ quá trình công tác, mức lương, hoặc nội dung sự việc cần xác nhận]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Giấy xác nhận này được cấp để Ông (Bà) ... hoàn thiện hồ sơ theo quy định./."
                    });
                    return true;

                case "ND30_CTR":
                case "HD05_CTR":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Căn cứ Nghị quyết Đại hội Đảng bộ, Quy chế làm việc và nhiệm vụ chính trị trọng tâm, Đảng ủy xã Hàm Thạnh xây dựng Chương trình công tác như sau:"
                            : "Căn cứ chức năng, nhiệm vụ được giao và chỉ đạo của cấp trên, UBND xã Hàm Thạnh xây dựng Chương trình công tác như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "I- NHIỆM VỤ TRỌNG TÂM" : "I. MỤC TIÊU VÀ NHIỆM VỤ TRỌNG TÂM"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. [Nhiệm vụ trọng tâm thứ nhất]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. [Nhiệm vụ trọng tâm thứ hai]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "II- CHƯƠNG TRÌNH CÔNG TÁC CỤ THỂ THEO THỜI GIAN" : "II. LỊCH TRÌNH VÀ NỘI DUNG THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Quý I (hoặc Tháng ...): [Nội dung hội nghị, văn bản cần ban hành, cơ quan tham mưu]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Quý II: [Nội dung công tác, kiểm tra, sơ kết 6 tháng]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Quý III và Quý IV: [Nội dung công tác, tổng kết cuối năm, đánh giá xếp loại]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "III- TỔ CHỨC THỰC HIỆN" : "III. TỔ CHỨC THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Các cấp ủy trực thuộc, cơ quan tham mưu và đồng chí cấp ủy viên căn cứ Chương trình này chủ động xây dựng kế hoạch cụ thể và báo cáo tiến độ về Văn phòng Đảng ủy xã Hàm Thạnh."
                            : "Các phòng, ban, đơn vị trực thuộc chủ động triển khai thực hiện bảo đảm tiến độ, chất lượng; định kỳ báo cáo kết quả về Văn phòng tổng hợp./."
                    });
                    return true;

                case "ND30_HD":
                case "HD05_HD":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Thực hiện văn bản chỉ đạo của cấp ủy cấp trên về ..., Đảng ủy xã Hàm Thạnh hướng dẫn các chi bộ, tổ chức đảng trực thuộc triển khai thực hiện một số nội dung sau:"
                            : "Căn cứ quy định hiện hành và chỉ đạo của cấp trên về ..., UBND xã Hàm Thạnh hướng dẫn các đơn vị triển khai thực hiện thống nhất như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "I- MỤC ĐÍCH, YÊU CẦU" : "I. MỤC ĐÍCH, YÊU CẦU"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Bảo đảm thực hiện nghiêm túc, thống nhất, đúng quy trình và thời hạn quy định."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "II- NỘI DUNG VÀ QUY TRÌNH THỰC HIỆN" : "II. NỘI DUNG, TRÌNH TỰ THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Đối tượng áp dụng: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Trình tự, hồ sơ và biểu mẫu kèm theo: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = isParty ? "III- TỔ CHỨC THỰC HIỆN" : "III. TỔ CHỨC THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = isParty
                            ? "Trong quá trình triển khai thực hiện, nếu có khó khăn, vướng mắc, đề nghị các tổ chức đảng kịp thời phản ánh về cơ quan tham mưu để hướng dẫn, giải quyết."
                            : "Trong quá trình thực hiện, nếu có vướng mắc phát sinh, đề nghị các đơn vị phản ánh kịp thời để xem xét, hướng dẫn bổ sung./."
                    });
                    return true;

                case "ND30_QC":
                case "HD05_QC":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ItalicNote,
                        Text = isParty
                            ? "(Ban hành kèm theo Quyết định số ...-QĐ/... ngày .../.../... của ...)"
                            : "(Ban hành kèm theo Quyết định số .../QĐ-... ngày .../.../... của ...)"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = "Chương I"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = "QUY ĐỊNH CHUNG"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 1. Phạm vi điều chỉnh và đối tượng áp dụng. Quy chế này quy định nguyên tắc, chế độ làm việc, trách nhiệm và mối quan hệ công tác của [...]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 2. Nguyên tắc làm việc. Làm việc theo nguyên tắc tập trung dân chủ, tập thể lãnh đạo, cá nhân phụ trách; tuân thủ đúng quy định của Đảng và pháp luật của Nhà nước."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = "Chương II"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = "TRÁCH NHIỆM, QUYỀN HẠN VÀ CHẾ ĐỘ LÀM VIỆC"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 3. Nhiệm vụ, quyền hạn của tập thể và người đứng đầu: [...]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 4. Chế độ hội họp, thông tin, báo cáo và lưu trữ hồ sơ: [...]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = "Chương III"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = "TỔ CHỨC THỰC HIỆN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = isParty
                            ? "Điều 5. Quy chế này có hiệu lực kể từ ngày ký ban hành. Trong quá trình thực hiện, nếu cần bổ sung, sửa đổi sẽ do tập thể cấp ủy xem xét, quyết định."
                            : "Điều 5. Quy chế này có hiệu lực thi hành kể từ ngày ký. Các đơn vị, cá nhân liên quan có trách nhiệm thực hiện nghiêm túc Quy chế này./."
                    });
                    return true;

                case "ND30_QD_TL":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = issuingUpper
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = "Căn cứ Luật Tổ chức chính quyền địa phương và chức năng, nhiệm vụ, quyền hạn của cơ quan;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = "Căn cứ Kế hoạch / văn bản chỉ đạo về việc triển khai nhiệm vụ ...;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.LegalBasis,
                        Text = "Theo đề nghị của Trưởng phòng / Chánh Văn phòng ...,"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.CenteredBold,
                        Text = "QUYẾT ĐỊNH:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 1. Thành lập Ban chỉ đạo / Tổ công tác ... gồm các ông (bà) có tên sau đây:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Ông (Bà) ..., chức vụ ... - Trưởng ban / Tổ trưởng;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Ông (Bà) ..., chức vụ ... - Phó Trưởng ban / Tổ phó;"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Ông (Bà) ..., chức vụ ... - Thành viên kiêm Thư ký."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 2. Nhiệm vụ và quyền hạn của Ban chỉ đạo / Tổ công tác: [Ghi rõ trách nhiệm, chế độ làm việc kiêm nhiệm và thời điểm tự giải thể sau khi hoàn thành nhiệm vụ]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.ArticleHeading,
                        Text = "Điều 3. Quyết định này có hiệu lực thi hành kể từ ngày ký. Chánh Văn phòng, Thủ trưởng các đơn vị liên quan và các ông (bà) có tên tại Điều 1 chịu trách nhiệm thi hành Quyết định này./."
                    });
                    return true;

                case "HD05_KL":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"Tại Hội nghị ngày {req.IssueDate:dd/MM/yyyy}, sau khi nghe báo cáo về ... và ý kiến thảo luận của các đồng chí dự họp, {issuing} thống nhất kết luận như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "1. Đánh giá tình hình và kết quả đạt được"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "[Tóm tắt đánh giá chung về ưu điểm, hạn chế và nguyên nhân]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "2. Chủ trương, nhiệm vụ và giải pháp trọng tâm thời gian tới"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- [Nội dung chỉ đạo 1];"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "- [Nội dung chỉ đạo 2]."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "3. Tổ chức thực hiện"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Các chi bộ, cơ quan, đơn vị căn cứ Kết luận này khẩn trương triển khai thực hiện; giao Văn phòng Đảng ủy xã Hàm Thạnh theo dõi, đôn đốc và tổng hợp báo cáo."
                    });
                    return true;

                case "HD05_CV_TT":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.Salutation,
                        Text = $"Kính gửi: {recipients}"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"Thực hiện chương trình công tác của cấp ủy, {issuing} triệu tập các đồng chí tham dự Hội nghị quán triệt / tập huấn với các nội dung sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = $"1. Thời gian: Khai mạc lúc ... giờ ... phút, ngày ... tháng {req.IssueDate:MM} năm {req.IssueDate:yyyy}."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Địa điểm: Hội trường Đảng ủy xã Hàm Thạnh"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Thành phần triệu tập: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "4. Yêu cầu: Các đồng chí được triệu tập tham dự nghiêm túc, đầy đủ, đúng thành phần (trường hợp vắng mặt phải báo cáo và được sự đồng ý của Thường trực cấp ủy)."
                    });
                    return true;

                case "HD05_BC_KD":
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "Thực hiện Quy định và Hướng dẫn của cấp ủy cấp trên về kiểm điểm, đánh giá, xếp loại chất lượng hằng năm đối với tập thể và cá nhân trong hệ thống chính trị, tập thể cấp ủy / chi bộ báo cáo kiểm điểm như sau:"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "I- ƯU ĐIỂM, KẾT QUẢ ĐẠT ĐƯỢC"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Việc chấp hành nguyên tắc tổ chức và hoạt động, nhất là nguyên tắc tập trung dân chủ; thực hiện quy chế làm việc."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Kết quả thực hiện các mục tiêu, chỉ tiêu, nhiệm vụ được giao trong năm."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "3. Công tác xây dựng, chỉnh đốn Đảng; trách nhiệm nêu gương; công tác kiểm tra, giám sát và phòng, chống tham nhũng, tiêu cực."
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "II- HẠN CHẾ, KHUYẾT ĐIỂM VÀ NGUYÊN NHÂN"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Hạn chế, khuyết điểm: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Nguyên nhân của hạn chế, khuyết điểm (chủ quan, khách quan): [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.HeadingBold,
                        Text = "III- KẾT QUẢ KHẮC PHỤC HẠN CHẾ ĐÃ ĐƯỢC CHỈ RA & PHƯƠNG HƯỚNG THỜI GIAN TỚI"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "1. Kết quả khắc phục hạn chế, khuyết điểm năm trước: [...]"
                    });
                    model.BodyBlocks.Add(new DocumentTextBlock
                    {
                        Role = BlockRole.NormalBody,
                        Text = "2. Biện pháp khắc phục và đề xuất xếp loại chất lượng tập thể năm ...: [Hoàn thành xuất sắc / Hoàn thành tốt / Hoàn thành nhiệm vụ]."
                    });
                    return true;
            }

            return false;
        }
    }
}
