using System;
using System.IO;
using System.Net;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Text.RegularExpressions;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Services
{
    /// <summary>
    /// Bộ kiểm tra, tải về và khởi chạy cập nhật phiên bản mới cho Add-in V-docx.
    /// Hỗ trợ đầy đủ 3 nguồn:
    /// 1) Trực tuyến qua tệp update.json hoặc GitHub Releases API (khi có Internet).
    /// 2) Thư mục dùng chung mạng nội bộ (LAN) hoặc USB chứa update.json / V-docx_Setup.exe.
    /// 3) Chọn trực tiếp tệp V-docx_Setup.exe đã tải sẵn trên máy.
    /// </summary>
    public static class UpdateChecker
    {
        private static readonly Regex GitHubTagRegex = new Regex("\"tag_name\"\\s*:\\s*\"([^\"]+)\"", RegexOptions.Compiled);
        private static readonly Regex GitHubPublishedRegex = new Regex("\"published_at\"\\s*:\\s*\"([^\"]+)\"", RegexOptions.Compiled);
        private static readonly Regex GitHubBodyRegex = new Regex("\"body\"\\s*:\\s*\"((?:[^\"\\\\]|\\\\.)*)\"", RegexOptions.Compiled);
        private static readonly Regex GitHubExeUrlRegex = new Regex("\"browser_download_url\"\\s*:\\s*\"([^\"]+\\.exe)\"", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// So sánh 2 chuỗi phiên bản (vd: "1.6.0" vs "1.7.0" hoặc "v1.6.0.0").
        /// Trả về &gt; 0 nếu candidateVersion mới hơn currentVersion, 0 nếu bằng nhau, &lt; 0 nếu cũ hơn.
        /// </summary>
        public static int CompareVersions(string currentVersion, string candidateVersion)
        {
            Version cur = ParseNormalizedVersion(currentVersion);
            Version cand = ParseNormalizedVersion(candidateVersion);
            return cand.CompareTo(cur);
        }

        public static Version ParseNormalizedVersion(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
            {
                return new Version(0, 0, 0, 0);
            }

            string cleaned = raw.Trim().TrimStart('v', 'V');
            int dashIdx = cleaned.IndexOf('-');
            if (dashIdx > 0)
            {
                cleaned = cleaned.Substring(0, dashIdx);
            }

            string[] parts = cleaned.Split('.');
            int major = parts.Length > 0 && int.TryParse(parts[0], out int p0) ? Math.Max(0, p0) : 0;
            int minor = parts.Length > 1 && int.TryParse(parts[1], out int p1) ? Math.Max(0, p1) : 0;
            int build = parts.Length > 2 && int.TryParse(parts[2], out int p2) ? Math.Max(0, p2) : 0;
            int rev = parts.Length > 3 && int.TryParse(parts[3], out int p3) ? Math.Max(0, p3) : 0;
            return new Version(major, minor, build, rev);
        }

        /// <summary>
        /// Giải mã JSON từ tệp update.json chuẩn của V-docx hoặc từ GitHub Releases API (/releases/latest).
        /// </summary>
        public static UpdateManifest ParseManifestJson(string json)
        {
            if (string.IsNullOrWhiteSpace(json))
            {
                return null;
            }

            string trimmed = json.Trim();

            // Tự nhận diện phản hồi từ GitHub Releases API (có "tag_name")
            if (trimmed.IndexOf("\"tag_name\"", StringComparison.Ordinal) >= 0)
            {
                Match tagMatch = GitHubTagRegex.Match(trimmed);
                if (!tagMatch.Success)
                {
                    return null;
                }

                string version = tagMatch.Groups[1].Value.Trim().TrimStart('v', 'V');
                Match urlMatch = GitHubExeUrlRegex.Match(trimmed);
                Match pubMatch = GitHubPublishedRegex.Match(trimmed);
                Match bodyMatch = GitHubBodyRegex.Match(trimmed);

                string releaseDate = pubMatch.Success && pubMatch.Groups[1].Value.Length >= 10
                    ? pubMatch.Groups[1].Value.Substring(0, 10)
                    : string.Empty;
                string notes = bodyMatch.Success
                    ? UnescapeJsonString(bodyMatch.Groups[1].Value)
                    : string.Empty;

                return new UpdateManifest
                {
                    Version = version,
                    ReleaseDate = releaseDate,
                    DownloadUrl = urlMatch.Success ? urlMatch.Groups[1].Value : string.Empty,
                    FileName = "V-docx_Setup.exe",
                    ReleaseNotes = notes
                };
            }

            try
            {
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(trimmed);
                using (var ms = new MemoryStream(bytes))
                {
                    var serializer = new DataContractJsonSerializer(typeof(UpdateManifest));
                    var manifest = serializer.ReadObject(ms) as UpdateManifest;
                    if (manifest != null && !string.IsNullOrWhiteSpace(manifest.Version))
                    {
                        manifest.Version = manifest.Version.Trim().TrimStart('v', 'V');
                        return manifest;
                    }
                }
            }
            catch
            {
                // JSON không đúng cấu trúc UpdateManifest
            }

            return null;
        }

        /// <summary>
        /// Kiểm tra phiên bản mới từ đường dẫn mạng (HTTP/HTTPS tới tệp update.json hoặc GitHub Releases API).
        /// </summary>
        public static UpdateCheckResult CheckFromUrl(string currentVersion, string manifestUrl, int timeoutMs = 8000)
        {
            var result = new UpdateCheckResult
            {
                CurrentVersion = currentVersion ?? string.Empty,
                SourceDescription = manifestUrl ?? string.Empty
            };

            if (string.IsNullOrWhiteSpace(manifestUrl) ||
                (!manifestUrl.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                 !manifestUrl.StartsWith("https://", StringComparison.OrdinalIgnoreCase)))
            {
                result.ErrorMessage = "Đường dẫn cập nhật trực tuyến phải bắt đầu bằng https:// hoặc http://.";
                return result;
            }

            try
            {
                EnableTls12();
                var req = (HttpWebRequest)WebRequest.Create(manifestUrl.Trim());
                req.Method = "GET";
                req.Timeout = timeoutMs;
                req.ReadWriteTimeout = timeoutMs;
                req.UserAgent = "V-docx-Updater/1.6";
                req.Accept = "application/json";

                string json;
                using (var resp = (HttpWebResponse)req.GetResponse())
                using (var stream = resp.GetResponseStream())
                using (var reader = new StreamReader(stream, System.Text.Encoding.UTF8))
                {
                    json = reader.ReadToEnd();
                }

                UpdateManifest manifest = ParseManifestJson(json);
                if (manifest == null || string.IsNullOrWhiteSpace(manifest.Version))
                {
                    result.ErrorMessage = "Không đọc được thông tin phiên bản hợp lệ từ tệp update.json.";
                    return result;
                }

                result.Success = true;
                result.LatestVersion = manifest.Version;
                result.ReleaseDate = manifest.ReleaseDate ?? string.Empty;
                result.ReleaseNotes = manifest.ReleaseNotes ?? string.Empty;
                result.DownloadUrl = manifest.DownloadUrl ?? string.Empty;
                result.IsUpdateAvailable = CompareVersions(currentVersion, manifest.Version) > 0;
                return result;
            }
            catch (WebException wex)
            {
                result.ErrorMessage = "Không kết nối được tới máy chủ cập nhật (kiểm tra kết nối mạng hoặc đường dẫn URL): " + wex.Message;
                return result;
            }
            catch (Exception ex)
            {
                result.ErrorMessage = "Lỗi khi kiểm tra cập nhật trực tuyến: " + ex.Message;
                return result;
            }
        }

        /// <summary>
        /// Kiểm tra cập nhật từ thư mục nội bộ (LAN / USB / ổ đĩa) chứa tệp update.json hoặc V-docx_Setup.exe.
        /// </summary>
        public static UpdateCheckResult CheckFromFolder(
            string currentVersion,
            string folderPath,
            Func<string, string> readExeVersion = null)
        {
            var result = new UpdateCheckResult
            {
                CurrentVersion = currentVersion ?? string.Empty,
                SourceDescription = folderPath ?? string.Empty
            };

            if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
            {
                result.ErrorMessage = "Thư mục cập nhật không tồn tại hoặc không thể truy cập.";
                return result;
            }

            try
            {
                // Ưu tiên đọc update.json trong thư mục nếu có
                string manifestPath = Path.Combine(folderPath, "update.json");
                if (File.Exists(manifestPath))
                {
                    string json = File.ReadAllText(manifestPath, System.Text.Encoding.UTF8);
                    UpdateManifest manifest = ParseManifestJson(json);
                    if (manifest != null && !string.IsNullOrWhiteSpace(manifest.Version))
                    {
                        string setupFileName = string.IsNullOrWhiteSpace(manifest.FileName)
                            ? "V-docx_Setup.exe"
                            : manifest.FileName;
                        string candidateExe = Path.Combine(folderPath, setupFileName);

                        result.Success = true;
                        result.LatestVersion = manifest.Version;
                        result.ReleaseDate = manifest.ReleaseDate ?? string.Empty;
                        result.ReleaseNotes = manifest.ReleaseNotes ?? string.Empty;
                        result.LocalInstallerPath = File.Exists(candidateExe) ? candidateExe : string.Empty;
                        result.DownloadUrl = manifest.DownloadUrl ?? string.Empty;
                        result.IsUpdateAvailable = CompareVersions(currentVersion, manifest.Version) > 0;
                        return result;
                    }
                }

                // Nếu không có update.json -> tìm trực tiếp V-docx_Setup.exe trong thư mục
                string defaultExe = Path.Combine(folderPath, "V-docx_Setup.exe");
                if (!File.Exists(defaultExe))
                {
                    string[] exes = Directory.GetFiles(folderPath, "V-docx*Setup*.exe");
                    if (exes.Length > 0)
                    {
                        defaultExe = exes[0];
                    }
                }

                if (File.Exists(defaultExe))
                {
                    return CheckFromInstallerFile(currentVersion, defaultExe, readExeVersion);
                }

                result.ErrorMessage = "Không tìm thấy tệp 'update.json' hoặc 'V-docx_Setup.exe' trong thư mục đã chọn.";
                return result;
            }
            catch (Exception ex)
            {
                result.ErrorMessage = "Lỗi khi đọc thư mục cập nhật: " + ex.Message;
                return result;
            }
        }

        /// <summary>
        /// Kiểm tra trực tiếp một tệp cài đặt V-docx_Setup.exe trên máy / USB / mạng nội bộ.
        /// </summary>
        public static UpdateCheckResult CheckFromInstallerFile(
            string currentVersion,
            string installerPath,
            Func<string, string> readExeVersion = null)
        {
            var result = new UpdateCheckResult
            {
                CurrentVersion = currentVersion ?? string.Empty,
                SourceDescription = installerPath ?? string.Empty,
                LocalInstallerPath = installerPath ?? string.Empty
            };

            if (string.IsNullOrWhiteSpace(installerPath) || !File.Exists(installerPath))
            {
                result.ErrorMessage = "Không tìm thấy tệp cài đặt đã chọn.";
                return result;
            }

            string exeVersion = string.Empty;
            if (readExeVersion != null)
            {
                try
                {
                    exeVersion = readExeVersion(installerPath) ?? string.Empty;
                }
                catch
                {
                    exeVersion = string.Empty;
                }
            }

            result.Success = true;
            result.LatestVersion = string.IsNullOrWhiteSpace(exeVersion) ? "(bản cài đặt thủ công)" : exeVersion.Trim();
            result.IsUpdateAvailable = string.IsNullOrWhiteSpace(exeVersion) ||
                                       CompareVersions(currentVersion, exeVersion) > 0;
            result.ReleaseNotes = string.IsNullOrWhiteSpace(exeVersion)
                ? "Tệp cài đặt V-docx_Setup.exe sẵn sàng để cài đè nâng cấp."
                : $"Tìm thấy bộ cài V-docx phiên bản {exeVersion} tại:\r\n{installerPath}";
            return result;
        }

        /// <summary>
        /// Tải tệp cài đặt V-docx_Setup.exe từ đường dẫn mạng về thư mục tạm kèm báo tiến độ (%).
        /// </summary>
        public static void DownloadInstaller(string downloadUrl, string destinationPath, Action<int> onProgressPercent = null)
        {
            if (string.IsNullOrWhiteSpace(downloadUrl))
            {
                throw new ArgumentException("Thiếu đường dẫn tải tệp cài đặt.", nameof(downloadUrl));
            }

            EnableTls12();
            string dir = Path.GetDirectoryName(destinationPath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            var req = (HttpWebRequest)WebRequest.Create(downloadUrl.Trim());
            req.Method = "GET";
            req.Timeout = 30000;
            req.ReadWriteTimeout = 30000;
            req.UserAgent = "V-docx-Updater/1.6";

            using (var resp = (HttpWebResponse)req.GetResponse())
            using (var input = resp.GetResponseStream())
            using (var output = new FileStream(destinationPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                long totalBytes = resp.ContentLength;
                byte[] buffer = new byte[16384];
                long readTotal = 0;
                int bytesRead;
                int lastPercent = -1;

                while ((bytesRead = input.Read(buffer, 0, buffer.Length)) > 0)
                {
                    output.Write(buffer, 0, bytesRead);
                    readTotal += bytesRead;
                    if (totalBytes > 0 && onProgressPercent != null)
                    {
                        int pct = (int)Math.Min(100, (readTotal * 100L) / totalBytes);
                        if (pct != lastPercent)
                        {
                            lastPercent = pct;
                            onProgressPercent(pct);
                        }
                    }
                }
            }

            onProgressPercent?.Invoke(100);
        }

        /// <summary>
        /// Tạo kịch bản .cmd tạm thời chờ Microsoft Word đóng hẳn rồi mới chạy V-docx_Setup.exe,
        /// giúp quá trình cài đè nâng cấp không bị lỗi khóa tệp DLL.
        /// </summary>
        public static string CreateSafeUpdateLauncherScript(string installerExePath, string scriptDirectory)
        {
            if (string.IsNullOrWhiteSpace(installerExePath))
            {
                throw new ArgumentException("Đường dẫn tệp cài đặt không hợp lệ.", nameof(installerExePath));
            }

            if (string.IsNullOrWhiteSpace(scriptDirectory))
            {
                scriptDirectory = Path.GetTempPath();
            }

            if (!Directory.Exists(scriptDirectory))
            {
                Directory.CreateDirectory(scriptDirectory);
            }

            string scriptPath = Path.Combine(scriptDirectory, "Vdocx_LaunchUpdate.cmd");
            string escapedExe = installerExePath.Replace("\"", "\"\"");

            var sb = new StringBuilder();
            sb.AppendLine("@echo off");
            sb.AppendLine("chcp 65001 >nul");
            sb.AppendLine("title Cap nhat V-docx");
            sb.AppendLine("echo Dang cho Microsoft Word dong han de bat dau cap nhat V-docx...");
            sb.AppendLine("set /a WAIT_COUNT=0");
            sb.AppendLine(":WAIT_WORD");
            sb.AppendLine("tasklist /FI \"IMAGENAME eq WINWORD.EXE\" 2>NUL | find /I \"WINWORD.EXE\" >NUL");
            sb.AppendLine("if errorlevel 1 goto RUN_SETUP");
            sb.AppendLine("set /a WAIT_COUNT+=1");
            sb.AppendLine("if %WAIT_COUNT% GEQ 20 goto RUN_SETUP");
            sb.AppendLine("timeout /t 1 /nobreak >NUL");
            sb.AppendLine("goto WAIT_WORD");
            sb.AppendLine(":RUN_SETUP");
            sb.AppendLine($"start \"\" \"{escapedExe}\"");
            sb.AppendLine("exit /b 0");

            File.WriteAllText(scriptPath, sb.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            return scriptPath;
        }

        private static void EnableTls12()
        {
            try
            {
                // Giá trị 3072 = SecurityProtocolType.Tls12 (tương thích cả net48 và netstandard2.0)
                ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072;
            }
            catch
            {
                // Bỏ qua trên môi trường không hỗ trợ thay đổi SecurityProtocol
            }
        }

        private static string UnescapeJsonString(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            return raw
                .Replace("\\r\\n", "\r\n")
                .Replace("\\n", "\r\n")
                .Replace("\\r", "\r")
                .Replace("\\t", "\t")
                .Replace("\\\"", "\"")
                .Replace("\\\\", "\\");
        }
    }
}
