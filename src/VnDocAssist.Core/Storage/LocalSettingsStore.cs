using System;
using System.IO;
using System.Runtime.Serialization.Json;
using VnDocAssist.Core.Models;

namespace VnDocAssist.Core.Storage
{
    /// <summary>
    /// Lưu trữ cấu hình đơn vị, danh sách người ký và từ điển cá nhân dưới dạng JSON cục bộ
    /// trong %AppData%\VnDocAssist\settings.json. Hỗ trợ xuất/nhập file JSON để chia sẻ trong cơ quan.
    /// </summary>
    public sealed class LocalSettingsStore
    {
        private readonly string _settingsFilePath;

        public LocalSettingsStore()
            : this(GetDefaultSettingsPath())
        {
        }

        public LocalSettingsStore(string settingsFilePath)
        {
            _settingsFilePath = settingsFilePath ?? throw new ArgumentNullException(nameof(settingsFilePath));
        }

        public string SettingsFilePath => _settingsFilePath;

        public static string GetDefaultSettingsPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "VnDocAssist", "settings.json");
        }

        public AgencySettings Load()
        {
            return LoadFromFile(_settingsFilePath);
        }

        public AgencySettings LoadFromFile(string filePath)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                {
                    var defaults = new AgencySettings();
                    defaults.EnsureDefaults();
                    return defaults;
                }

                using (var stream = File.OpenRead(filePath))
                {
                    var serializer = new DataContractJsonSerializer(typeof(AgencySettings));
                    var loaded = serializer.ReadObject(stream) as AgencySettings;
                    if (loaded == null)
                    {
                        loaded = new AgencySettings();
                    }

                    loaded.EnsureDefaults();
                    return loaded;
                }
            }
            catch
            {
                var fallback = new AgencySettings();
                fallback.EnsureDefaults();
                return fallback;
            }
        }

        public void Save(AgencySettings settings)
        {
            SaveToFile(settings, _settingsFilePath);
        }

        public void SaveToFile(AgencySettings settings, string filePath)
        {
            if (settings == null)
            {
                throw new ArgumentNullException(nameof(settings));
            }
            if (string.IsNullOrWhiteSpace(filePath))
            {
                throw new ArgumentNullException(nameof(filePath));
            }

            settings.EnsureDefaults();

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            using (var stream = File.Create(filePath))
            {
                var serializer = new DataContractJsonSerializer(typeof(AgencySettings));
                serializer.WriteObject(stream, settings);
            }
        }
    }
}
