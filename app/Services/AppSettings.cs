using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Script.Serialization;

namespace KmsActivator.Services
{
    /// <summary>User settings persisted to %APPDATA%\KMSActivator\config.json.</summary>
    public sealed class AppSettings
    {
        public string Language = "en";
        public string Theme = "Light";
        public string KmsServer = AppConfig.KmsServer;

        private static string ConfigPath
        {
            get
            {
                var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "KMSActivator");
                return Path.Combine(dir, "config.json");
            }
        }

        public static AppSettings Load()
        {
            var settings = new AppSettings { Language = Localization.CurrentLanguage };
            try
            {
                if (File.Exists(ConfigPath))
                {
                    var json = File.ReadAllText(ConfigPath);
                    var raw = new JavaScriptSerializer().Deserialize<Dictionary<string, string>>(json);
                    if (raw != null)
                    {
                        // Versions before 4.0 wrote "KMSServer": ignore key case.
                        var data = new Dictionary<string, string>(raw, StringComparer.OrdinalIgnoreCase);
                        if (data.ContainsKey("Language") && !string.IsNullOrEmpty(data["Language"])) settings.Language = data["Language"];
                        if (data.ContainsKey("Theme") && !string.IsNullOrEmpty(data["Theme"])) settings.Theme = data["Theme"];
                        if (data.ContainsKey("KmsServer") && !string.IsNullOrEmpty(data["KmsServer"])) settings.KmsServer = data["KmsServer"];
                    }
                }
            }
            catch { }
            return settings;
        }

        public void Save()
        {
            try
            {
                var dir = Path.GetDirectoryName(ConfigPath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                var data = new Dictionary<string, string>
                {
                    { "Language", Language },
                    { "Theme", Theme },
                    { "KmsServer", KmsServer },
                };
                File.WriteAllText(ConfigPath, new JavaScriptSerializer().Serialize(data));
            }
            catch { }
        }
    }
}
