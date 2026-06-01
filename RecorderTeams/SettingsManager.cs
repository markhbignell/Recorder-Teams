using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace RecorderTeams
{
    public static class SettingsManager
    {
        private static readonly string FilePath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "MyApp", "knockout-settings.json"
        );

        public static KnockoutSettings Load()
        {
            try
            {
                if (!File.Exists(FilePath))
                    return new KnockoutSettings();

                var json = File.ReadAllText(FilePath);
                return JsonSerializer.Deserialize<KnockoutSettings>(json) ?? new KnockoutSettings();
            }
            catch
            {
                return new KnockoutSettings();
            }
        }

        private static readonly JsonSerializerOptions _jsonOptions = new()
        {
            WriteIndented = true
        };

        public static void Save(KnockoutSettings settings)
        {
            var dir = Path.GetDirectoryName(FilePath)!;
            Directory.CreateDirectory(dir); // Safe even if it already exists

            var json = JsonSerializer.Serialize(settings, _jsonOptions); // ✅ Cached instance
            File.WriteAllText(FilePath, json);
        }
    }
}
