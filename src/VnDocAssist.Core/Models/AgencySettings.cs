using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization;

namespace VnDocAssist.Core.Models
{
    /// <summary>
    /// Hồ sơ thông tin một cơ quan / đơn vị (ví dụ: Văn phòng Sở, Đảng ủy cơ quan, Chi bộ...).
    /// Cho phép chuyển đổi nhanh và lưu cố định cho các lần mở Word tiếp theo.
    /// </summary>
    [DataContract]
    public sealed class AgencyProfile
    {
        [DataMember]
        public string Id { get; set; } = Guid.NewGuid().ToString("N");

        [DataMember]
        public string ProfileName { get; set; } = "Đơn vị mặc định";

        [DataMember]
        public DocumentStandard Standard { get; set; } = DocumentStandard.NghiDinh30;

        [DataMember]
        public string ParentAgency { get; set; } = string.Empty;

        [DataMember]
        public string IssuingAgency { get; set; } = string.Empty;

        [DataMember]
        public string AgencyCode { get; set; } = string.Empty;

        [DataMember]
        public string Location { get; set; } = "Hàm Thạnh";

        [DataMember]
        public string SignerAuthority { get; set; } = string.Empty;

        [DataMember]
        public string SignerTitle { get; set; } = string.Empty;

        [DataMember]
        public string SignerName { get; set; } = string.Empty;
    }

    /// <summary>
    /// Mẫu người ký lưu sẵn để chọn nhanh khi tạo văn bản hoặc chèn khung chữ ký.
    /// </summary>
    [DataContract]
    public sealed class SignerPreset
    {
        [DataMember]
        public string Id { get; set; } = Guid.NewGuid().ToString("N");

        [DataMember]
        public DocumentStandard Standard { get; set; } = DocumentStandard.NghiDinh30;

        [DataMember]
        public string Authority { get; set; } = string.Empty;

        [DataMember]
        public string Title { get; set; } = string.Empty;

        [DataMember]
        public string FullName { get; set; } = string.Empty;

        public string DisplayLabel
        {
            get
            {
                string titlePart = string.IsNullOrWhiteSpace(Title) ? Authority : Title;
                if (string.IsNullOrWhiteSpace(FullName))
                {
                    return string.IsNullOrWhiteSpace(titlePart) ? "(Chưa đặt tên)" : titlePart;
                }
                return string.IsNullOrWhiteSpace(titlePart) ? FullName : $"{FullName} ({titlePart})";
            }
        }
    }

    /// <summary>
    /// Cấu hình mặc định của cơ quan/đơn vị, danh sách hồ sơ đơn vị, danh sách người ký
    /// và tùy chọn soát lỗi, lưu cục bộ (offline) tại %AppData%\VnDocAssist\settings.json.
    /// </summary>
    [DataContract]
    public sealed class AgencySettings
    {
        [DataMember]
        public int SettingsSchemaVersion { get; set; } = 150;

        [DataMember]
        public DocumentStandard DefaultStandard { get; set; } = DocumentStandard.NghiDinh30;

        [DataMember]
        public PrintDuplexMode DefaultDuplexMode { get; set; } = PrintDuplexMode.SingleSided;

        [DataMember]
        public TonePlacementStyle ToneStyle { get; set; } = TonePlacementStyle.ConsistentOnly;

        // Thông tin hành chính nhà nước (Nghị định 30/2020/NĐ-CP)
        [DataMember]
        public string StateParentAgency { get; set; } = "ỦY BAN NHÂN DÂN TỈNH LÂM ĐỒNG";

        [DataMember]
        public string StateIssuingAgency { get; set; } = "ỦY BAN NHÂN DÂN XÃ HÀM THẠNH";

        [DataMember]
        public string StateAgencyCode { get; set; } = "UBND";

        [DataMember]
        public string StateLocation { get; set; } = "Hàm Thạnh";

        [DataMember]
        public string StateSignerAuthority { get; set; } = "TM. ỦY BAN NHÂN DÂN";

        [DataMember]
        public string StateSignerTitle { get; set; } = "CHỦ TỊCH";

        [DataMember]
        public string StateSignerName { get; set; } = "Nguyễn Văn A";

        // Thông tin cơ quan Đảng (Hướng dẫn 05-HD/VPTW)
        [DataMember]
        public string PartyParentAgency { get; set; } = "ĐẢNG ỦY XÃ HÀM THẠNH";

        [DataMember]
        public string PartyIssuingAgency { get; set; } = "ỦY BAN KIỂM TRA";

        [DataMember]
        public string PartyAgencyCode { get; set; } = "UBKTĐU";

        [DataMember]
        public string PartyLocation { get; set; } = "Hàm Thạnh";

        [DataMember]
        public string PartySignerAuthority { get; set; } = "T/M ỦY BAN KIỂM TRA";

        [DataMember]
        public string PartySignerTitle { get; set; } = "CHỦ NHIỆM";

        [DataMember]
        public string PartySignerName { get; set; } = "Nguyễn Văn A";

        // Danh sách hồ sơ đơn vị và người ký lưu sẵn cho nút Tùy chỉnh
        [DataMember]
        public List<AgencyProfile> SavedProfiles { get; set; } = new List<AgencyProfile>();

        [DataMember]
        public string ActiveProfileId { get; set; } = string.Empty;

        [DataMember]
        public List<SignerPreset> SavedSigners { get; set; } = new List<SignerPreset>();

        // Thông số mặc định khi chuẩn hóa văn bản (mặc định HD 05: Exactly 18pt, Before 6pt, After 6pt)
        [DataMember]
        public double NghiDinh30BodyFontSizePt { get; set; } = 14.0;

        [DataMember]
        public double NghiDinh30LineSpacingMultiple { get; set; } = 1.15;

        [DataMember]
        public double NghiDinh30SpaceBeforePt { get; set; } = 6.0;

        [DataMember]
        public double NghiDinh30SpaceAfterPt { get; set; } = 6.0;

        [DataMember]
        public double HuongDan05BodyFontSizePt { get; set; } = 14.0;

        [DataMember]
        public double HuongDan05LineSpacingPt { get; set; } = 18.0;

        [DataMember]
        public double HuongDan05SpaceBeforePt { get; set; } = 6.0;

        [DataMember]
        public double HuongDan05SpaceAfterPt { get; set; } = 6.0;

        /// <summary>
        /// Từ điển riêng của người dùng (tên riêng địa phương, viết tắt chuyên ngành được bỏ qua khi soát lỗi).
        /// </summary>
        [DataMember]
        public List<string> CustomDictionary { get; set; } = new List<string>();

        // Cấu hình kiểm tra & cập nhật phiên bản mới (trực tuyến hoặc thư mục dùng chung nội bộ LAN)
        [DataMember]
        public string UpdateManifestUrl { get; set; } = "https://api.github.com/repos/vuonghoang512/v-docx/releases/latest";

        [DataMember]
        public string UpdateLocalFolder { get; set; } = string.Empty;

        [DataMember]
        public bool AutoCheckUpdateOnStartup { get; set; } = false;

        /// <summary>
        /// Đảm bảo luôn có sẵn ít nhất 2 hồ sơ mặc định (UBND xã Hàm Thạnh & UBKT Đảng ủy xã Hàm Thạnh)
        /// và đồng bộ danh sách người ký.
        /// </summary>
        public void EnsureDefaults()
        {
            // Nâng cấp tự động cấu hình mặc định giãn dòng từ v1.4.0 (19pt, Before 0pt) sang v1.5.0 (18pt, Before 6pt, After 6pt)
            if (SettingsSchemaVersion < 150)
            {
                if (Math.Abs(HuongDan05LineSpacingPt - 19.0) < 0.01 &&
                    Math.Abs(HuongDan05SpaceBeforePt) < 0.01 &&
                    Math.Abs(HuongDan05SpaceAfterPt - 6.0) < 0.01)
                {
                    HuongDan05LineSpacingPt = 18.0;
                    HuongDan05SpaceBeforePt = 6.0;
                    HuongDan05SpaceAfterPt = 6.0;
                }

                if (Math.Abs(NghiDinh30SpaceBeforePt) < 0.01 &&
                    Math.Abs(NghiDinh30SpaceAfterPt - 6.0) < 0.01)
                {
                    NghiDinh30SpaceBeforePt = 6.0;
                    NghiDinh30SpaceAfterPt = 6.0;
                }

                SettingsSchemaVersion = 150;
            }

            if (NghiDinh30BodyFontSizePt <= 0) NghiDinh30BodyFontSizePt = 14.0;
            if (HuongDan05BodyFontSizePt <= 0) HuongDan05BodyFontSizePt = 14.0;
            if (NghiDinh30LineSpacingMultiple <= 0) NghiDinh30LineSpacingMultiple = 1.15;
            if (HuongDan05LineSpacingPt <= 0) HuongDan05LineSpacingPt = 18.0;
            if (NghiDinh30SpaceBeforePt < 0) NghiDinh30SpaceBeforePt = 6.0;
            if (NghiDinh30SpaceAfterPt < 0) NghiDinh30SpaceAfterPt = 6.0;
            if (NghiDinh30SpaceBeforePt == 0 && NghiDinh30SpaceAfterPt == 0)
            {
                NghiDinh30SpaceBeforePt = 6.0;
                NghiDinh30SpaceAfterPt = 6.0;
            }
            if (HuongDan05SpaceBeforePt < 0) HuongDan05SpaceBeforePt = 6.0;
            if (HuongDan05SpaceAfterPt < 0) HuongDan05SpaceAfterPt = 6.0;
            if (HuongDan05SpaceBeforePt == 0 && HuongDan05SpaceAfterPt == 0)
            {
                HuongDan05SpaceBeforePt = 6.0;
                HuongDan05SpaceAfterPt = 6.0;
            }

            if (CustomDictionary == null)
            {
                CustomDictionary = new List<string>();
            }

            if (string.IsNullOrWhiteSpace(UpdateManifestUrl) && string.IsNullOrWhiteSpace(UpdateLocalFolder))
            {
                UpdateManifestUrl = "https://api.github.com/repos/vuonghoang512/v-docx/releases/latest";
            }

            if (SavedProfiles == null)
            {
                SavedProfiles = new List<AgencyProfile>();
            }

            if (SavedSigners == null)
            {
                SavedSigners = new List<SignerPreset>();
            }

            if (SavedProfiles.Count == 0)
            {
                var stateProfile = new AgencyProfile
                {
                    Id = "default-nd30",
                    ProfileName = "UBND xã Hàm Thạnh (NĐ 30)",
                    Standard = DocumentStandard.NghiDinh30,
                    ParentAgency = StateParentAgency,
                    IssuingAgency = StateIssuingAgency,
                    AgencyCode = StateAgencyCode,
                    Location = StateLocation,
                    SignerAuthority = StateSignerAuthority,
                    SignerTitle = StateSignerTitle,
                    SignerName = StateSignerName
                };

                var partyProfile = new AgencyProfile
                {
                    Id = "default-hd05",
                    ProfileName = "UBKT Đảng ủy xã Hàm Thạnh (05-HD/VPTW)",
                    Standard = DocumentStandard.HuongDan05Vptw,
                    ParentAgency = PartyParentAgency,
                    IssuingAgency = PartyIssuingAgency,
                    AgencyCode = PartyAgencyCode,
                    Location = PartyLocation,
                    SignerAuthority = PartySignerAuthority,
                    SignerTitle = PartySignerTitle,
                    SignerName = PartySignerName
                };

                SavedProfiles.Add(stateProfile);
                SavedProfiles.Add(partyProfile);
                ActiveProfileId = DefaultStandard == DocumentStandard.HuongDan05Vptw
                    ? partyProfile.Id
                    : stateProfile.Id;
            }

            if (string.IsNullOrWhiteSpace(ActiveProfileId) ||
                !SavedProfiles.Any(p => string.Equals(p.Id, ActiveProfileId, StringComparison.OrdinalIgnoreCase)))
            {
                ActiveProfileId = SavedProfiles[0].Id;
            }

            if (SavedSigners.Count == 0)
            {
                SavedSigners.Add(new SignerPreset
                {
                    Id = "signer-nd30-1",
                    Standard = DocumentStandard.NghiDinh30,
                    Authority = StateSignerAuthority,
                    Title = StateSignerTitle,
                    FullName = StateSignerName
                });
                SavedSigners.Add(new SignerPreset
                {
                    Id = "signer-hd05-1",
                    Standard = DocumentStandard.HuongDan05Vptw,
                    Authority = PartySignerAuthority,
                    Title = PartySignerTitle,
                    FullName = PartySignerName
                });
            }
        }

        public AgencyProfile GetActiveProfile()
        {
            EnsureDefaults();
            return SavedProfiles.FirstOrDefault(p => string.Equals(p.Id, ActiveProfileId, StringComparison.OrdinalIgnoreCase))
                   ?? SavedProfiles[0];
        }

        /// <summary>
        /// Kích hoạt một hồ sơ đơn vị và đồng bộ ngược vào các trường mặc định State/Party tương ứng.
        /// </summary>
        public void ApplyProfile(AgencyProfile profile)
        {
            if (profile == null)
            {
                return;
            }

            EnsureDefaults();
            ActiveProfileId = profile.Id;
            DefaultStandard = profile.Standard;

            if (profile.Standard == DocumentStandard.HuongDan05Vptw)
            {
                PartyParentAgency = profile.ParentAgency ?? string.Empty;
                PartyIssuingAgency = profile.IssuingAgency ?? string.Empty;
                PartyAgencyCode = profile.AgencyCode ?? string.Empty;
                PartyLocation = profile.Location ?? string.Empty;
                PartySignerAuthority = profile.SignerAuthority ?? string.Empty;
                PartySignerTitle = profile.SignerTitle ?? string.Empty;
                PartySignerName = profile.SignerName ?? string.Empty;
            }
            else
            {
                StateParentAgency = profile.ParentAgency ?? string.Empty;
                StateIssuingAgency = profile.IssuingAgency ?? string.Empty;
                StateAgencyCode = profile.AgencyCode ?? string.Empty;
                StateLocation = profile.Location ?? string.Empty;
                StateSignerAuthority = profile.SignerAuthority ?? string.Empty;
                StateSignerTitle = profile.SignerTitle ?? string.Empty;
                StateSignerName = profile.SignerName ?? string.Empty;
            }
        }

        /// <summary>
        /// Áp dụng nhanh một người ký đã lưu vào hồ sơ đang chọn và cấu hình mặc định.
        /// </summary>
        public void ApplySignerPreset(SignerPreset signer)
        {
            if (signer == null)
            {
                return;
            }

            EnsureDefaults();
            AgencyProfile active = GetActiveProfile();
            if (active != null && active.Standard == signer.Standard)
            {
                active.SignerAuthority = signer.Authority ?? string.Empty;
                active.SignerTitle = signer.Title ?? string.Empty;
                active.SignerName = signer.FullName ?? string.Empty;
            }

            if (signer.Standard == DocumentStandard.HuongDan05Vptw)
            {
                PartySignerAuthority = signer.Authority ?? string.Empty;
                PartySignerTitle = signer.Title ?? string.Empty;
                PartySignerName = signer.FullName ?? string.Empty;
            }
            else
            {
                StateSignerAuthority = signer.Authority ?? string.Empty;
                StateSignerTitle = signer.Title ?? string.Empty;
                StateSignerName = signer.FullName ?? string.Empty;
            }
        }

        /// <summary>
        /// Chuyển quy chuẩn mặc định và tự động chọn hồ sơ đơn vị đầu tiên khớp quy chuẩn đó
        /// để thanh Ribbon (Chuẩn / Đơn vị / Người ký) luôn đồng bộ 100%.
        /// </summary>
        public void SwitchStandard(DocumentStandard standard)
        {
            EnsureDefaults();
            DefaultStandard = standard;

            AgencyProfile current = GetActiveProfile();
            if (current != null && current.Standard == standard)
            {
                ApplyProfile(current);
                return;
            }

            AgencyProfile matching = SavedProfiles.FirstOrDefault(p => p.Standard == standard);
            if (matching != null)
            {
                ApplyProfile(matching);
            }
        }

        /// <summary>
        /// Đồng bộ người ký của một hồ sơ vào danh sách SavedSigners (tự thay thế mẫu mặc định "Nguyễn Văn A"
        /// nếu người dùng đã nhập tên thật, tránh tình trạng dropdown Người ký vẫn hiện tên cũ).
        /// </summary>
        public void SyncSignerFromProfile(AgencyProfile profile)
        {
            if (profile == null)
            {
                return;
            }

            EnsureDefaults();
            string name = (profile.SignerName ?? string.Empty).Trim();
            string title = (profile.SignerTitle ?? string.Empty).Trim();
            string auth = (profile.SignerAuthority ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(name) && string.IsNullOrEmpty(title))
            {
                return;
            }

            // Nếu đã có đúng người ký này trong danh sách -> cập nhật quyền hạn ký
            SignerPreset exact = SavedSigners.FirstOrDefault(s =>
                s.Standard == profile.Standard &&
                string.Equals(s.FullName, name, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(s.Title, title, StringComparison.OrdinalIgnoreCase));
            if (exact != null)
            {
                exact.Authority = auth;
                return;
            }

            // Nếu chỉ còn 1 mẫu mặc định "Nguyễn Văn A" của quy chuẩn này và người dùng nhập tên thật -> cập nhật trực tiếp
            SignerPreset placeholder = SavedSigners.FirstOrDefault(s =>
                s.Standard == profile.Standard &&
                string.Equals(s.FullName, "Nguyễn Văn A", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(name, "Nguyễn Văn A", StringComparison.OrdinalIgnoreCase));
            if (placeholder != null)
            {
                placeholder.Authority = auth;
                placeholder.Title = title;
                placeholder.FullName = name;
                return;
            }

            SavedSigners.Add(new SignerPreset
            {
                Id = Guid.NewGuid().ToString("N"),
                Standard = profile.Standard,
                Authority = auth,
                Title = title,
                FullName = name
            });
        }

        /// <summary>
        /// Tạo bản sao độc lập để hộp thoại chỉnh sửa làm việc an toàn (bấm Hủy không làm hỏng dữ liệu thật).
        /// </summary>
        public AgencySettings Clone()
        {
            EnsureDefaults();
            var copy = new AgencySettings();
            copy.CopyFrom(this);
            return copy;
        }

        /// <summary>
        /// Chép toàn bộ cấu hình từ đối tượng nguồn sang đối tượng hiện tại.
        /// </summary>
        public void CopyFrom(AgencySettings src)
        {
            if (src == null) return;

            DefaultStandard = src.DefaultStandard;
            DefaultDuplexMode = src.DefaultDuplexMode;
            ToneStyle = src.ToneStyle;

            StateParentAgency = src.StateParentAgency ?? string.Empty;
            StateIssuingAgency = src.StateIssuingAgency ?? string.Empty;
            StateAgencyCode = src.StateAgencyCode ?? string.Empty;
            StateLocation = src.StateLocation ?? string.Empty;
            StateSignerAuthority = src.StateSignerAuthority ?? string.Empty;
            StateSignerTitle = src.StateSignerTitle ?? string.Empty;
            StateSignerName = src.StateSignerName ?? string.Empty;

            PartyParentAgency = src.PartyParentAgency ?? string.Empty;
            PartyIssuingAgency = src.PartyIssuingAgency ?? string.Empty;
            PartyAgencyCode = src.PartyAgencyCode ?? string.Empty;
            PartyLocation = src.PartyLocation ?? string.Empty;
            PartySignerAuthority = src.PartySignerAuthority ?? string.Empty;
            PartySignerTitle = src.PartySignerTitle ?? string.Empty;
            PartySignerName = src.PartySignerName ?? string.Empty;

            SavedProfiles = (src.SavedProfiles ?? new List<AgencyProfile>())
                .Select(p => new AgencyProfile
                {
                    Id = p.Id,
                    ProfileName = p.ProfileName,
                    Standard = p.Standard,
                    ParentAgency = p.ParentAgency,
                    IssuingAgency = p.IssuingAgency,
                    AgencyCode = p.AgencyCode,
                    Location = p.Location,
                    SignerAuthority = p.SignerAuthority,
                    SignerTitle = p.SignerTitle,
                    SignerName = p.SignerName
                })
                .ToList();
            ActiveProfileId = src.ActiveProfileId ?? string.Empty;

            SavedSigners = (src.SavedSigners ?? new List<SignerPreset>())
                .Select(s => new SignerPreset
                {
                    Id = s.Id,
                    Standard = s.Standard,
                    Authority = s.Authority,
                    Title = s.Title,
                    FullName = s.FullName
                })
                .ToList();

            NghiDinh30BodyFontSizePt = src.NghiDinh30BodyFontSizePt;
            NghiDinh30LineSpacingMultiple = src.NghiDinh30LineSpacingMultiple;
            NghiDinh30SpaceBeforePt = src.NghiDinh30SpaceBeforePt;
            NghiDinh30SpaceAfterPt = src.NghiDinh30SpaceAfterPt;

            HuongDan05BodyFontSizePt = src.HuongDan05BodyFontSizePt;
            HuongDan05LineSpacingPt = src.HuongDan05LineSpacingPt;
            HuongDan05SpaceBeforePt = src.HuongDan05SpaceBeforePt;
            HuongDan05SpaceAfterPt = src.HuongDan05SpaceAfterPt;

            CustomDictionary = new List<string>(src.CustomDictionary ?? new List<string>());
            UpdateManifestUrl = src.UpdateManifestUrl ?? string.Empty;
            UpdateLocalFolder = src.UpdateLocalFolder ?? string.Empty;
            AutoCheckUpdateOnStartup = src.AutoCheckUpdateOnStartup;
            EnsureDefaults();
        }
    }
}
