using System;
using System.IO;
using System.Text;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;
using Newtonsoft.Json.Serialization;

namespace OutlookOof.Core.Storage
{
    public static class JsonStore
    {
        public static readonly JsonSerializerSettings Settings = CreateSettings();

        public static T Load<T>(string path, Func<T> fallback)
        {
            if (!File.Exists(path))
            {
                return fallback();
            }

            try
            {
                var json = File.ReadAllText(path, Encoding.UTF8);
                if (string.IsNullOrWhiteSpace(json)) return fallback();
                var value = JsonConvert.DeserializeObject<T>(json, Settings);
                return value == null ? fallback() : value;
            }
            catch (Exception)
            {
                TryBackupCorrupted(path);
                return fallback();
            }
        }

        public static void Save<T>(string path, T value)
        {
            var directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);

            var json = JsonConvert.SerializeObject(value, Settings);
            var temp = path + ".tmp";
            File.WriteAllText(temp, json, new UTF8Encoding(false));

            if (File.Exists(path))
            {
                try
                {
                    File.Replace(temp, path, null);
                    return;
                }
                catch (Exception)
                {
                    // Certains volumes ne supportent pas File.Replace.
                    File.Delete(path);
                }
            }

            File.Move(temp, path);
        }

        public static string Serialize(object value)
        {
            return JsonConvert.SerializeObject(value, Settings);
        }

        public static T Deserialize<T>(string json)
        {
            return JsonConvert.DeserializeObject<T>(json, Settings);
        }

        private static void TryBackupCorrupted(string path)
        {
            try
            {
                var backup = path + ".corrupt-" + DateTime.Now.ToString("yyyyMMdd-HHmmss");
                File.Copy(path, backup, true);
            }
            catch (Exception)
            {
                // Ignore : le fichier sera recree.
            }
        }

        private static JsonSerializerSettings CreateSettings()
        {
            var settings = new JsonSerializerSettings
            {
                ContractResolver = new CamelCasePropertyNamesContractResolver(),
                Formatting = Formatting.Indented,
                NullValueHandling = NullValueHandling.Ignore,
                DateParseHandling = DateParseHandling.None,
                DateTimeZoneHandling = DateTimeZoneHandling.Unspecified
            };
            settings.Converters.Add(new StringEnumConverter(new CamelCaseNamingStrategy()));
            return settings;
        }
    }
}
