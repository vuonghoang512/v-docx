using System.Runtime.Serialization;

namespace VnDocAssist.Core.Models
{
    /// <summary>
    /// Tệp mô tả phiên bản mới (update.json) đặt trên máy chủ, GitHub hoặc thư mục dùng chung nội bộ (LAN).
    /// </summary>
    [DataContract]
    public sealed class UpdateManifest
    {
        [DataMember(Name = "version")]
        public string Version { get; set; } = string.Empty;

        [DataMember(Name = "releaseDate")]
        public string ReleaseDate { get; set; } = string.Empty;

        [DataMember(Name = "downloadUrl")]
        public string DownloadUrl { get; set; } = string.Empty;

        [DataMember(Name = "fileName")]
        public string FileName { get; set; } = "V-docx_Setup.exe";

        [DataMember(Name = "releaseNotes")]
        public string ReleaseNotes { get; set; } = string.Empty;
    }

    /// <summary>
    /// Kết quả kiểm tra phiên bản cập nhật của V-docx (trực tuyến hoặc từ thư mục LAN / tệp cài đặt).
    /// </summary>
    public sealed class UpdateCheckResult
    {
        public bool Success { get; set; }
        public bool IsUpdateAvailable { get; set; }
        public string CurrentVersion { get; set; } = string.Empty;
        public string LatestVersion { get; set; } = string.Empty;
        public string ReleaseDate { get; set; } = string.Empty;
        public string ReleaseNotes { get; set; } = string.Empty;
        public string DownloadUrl { get; set; } = string.Empty;
        public string LocalInstallerPath { get; set; } = string.Empty;
        public string SourceDescription { get; set; } = string.Empty;
        public string ErrorMessage { get; set; } = string.Empty;
    }
}
