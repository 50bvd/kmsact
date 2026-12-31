using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Web.Script.Serialization;

namespace KmsActivator.Services
{
    /// <summary>
    /// Loads the locales/*.json files (embedded in the assembly) and resolves
    /// strings with fallback to English, ported from Resources/Languages.ps1.
    /// </summary>
    public static class Localization
    {
        private static readonly Dictionary<string, Dictionary<string, string>> Languages =
            new Dictionary<string, Dictionary<string, string>>(StringComparer.OrdinalIgnoreCase);

        public static string CurrentLanguage { get; set; } = "en";

        static Localization()
        {
            var asm = Assembly.GetExecutingAssembly();
            var serializer = new JavaScriptSerializer();

            foreach (var resourceName in asm.GetManifestResourceNames())
            {
                // e.g. "KmsActivator.locales.en.json"
                if (!resourceName.Contains(".locales.") || !resourceName.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
                    continue;

                var fileName = resourceName.Substring(resourceName.IndexOf(".locales.", StringComparison.Ordinal) + ".locales.".Length);
                var lang = fileName.Substring(0, fileName.Length - ".json".Length);

                try
                {
                    using (var stream = asm.GetManifestResourceStream(resourceName))
                    using (var reader = new StreamReader(stream))
                    {
                        var json = reader.ReadToEnd();
                        var dict = serializer.Deserialize<Dictionary<string, string>>(json);
                        if (dict != null)
                            Languages[lang] = new Dictionary<string, string>(dict, StringComparer.Ordinal);
                    }
                }
                catch
                {
                    // Skip a malformed locale rather than crash.
                }
            }

            CurrentLanguage = DetectSystemLanguage();
        }

        private static string DetectSystemLanguage()
        {
            try
            {
                var code = CultureInfo.CurrentUICulture.TwoLetterISOLanguageName;
                if (Languages.ContainsKey(code)) return code;
            }
            catch { }
            return "en";
        }

        /// <summary>Available language codes (e.g. en, fr, de, es, it).</summary>
        public static IEnumerable<string> AvailableLanguages => Languages.Keys;

        /// <summary>The language's own name (e.g. "English" for en).</summary>
        public static string NameOf(string language)
        {
            return Languages.TryGetValue(language, out var strings) && strings.TryGetValue("name", out var name) ? name : language;
        }

        /// <summary>Resolve a key: current language, then English, then the key itself.</summary>
        public static string Get(string key)
        {
            if (Languages.TryGetValue(CurrentLanguage, out var lang) && lang.TryGetValue(key, out var value))
                return value;
            if (Languages.TryGetValue("en", out var en) && en.TryGetValue(key, out var fallback))
                return fallback;
            return key;
        }

        /// <summary>Resolve a key and format it with {0}, {1}, ... arguments.</summary>
        public static string Get(string key, params object[] args)
        {
            var template = Get(key);
            try { return string.Format(template, args); }
            catch { return template; }
        }
    }
}
