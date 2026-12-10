using System.Text.Json;

namespace ccgen
{
    /// <summary>
    /// Конфигурация подключения к API внешней системы «Модульный журнал».
    /// </summary>
    public class MjConfig
    {
        /// <summary>
        /// Базовый URL сервера mj, например https://modul-dev.stankin.ru
        /// </summary>
        public string? BaseUrl { get; set; }

        /// <summary>
        /// API-ключ пользователя mj (заголовок X-API-Key).
        /// </summary>
        public string? ApiKey { get; set; }
    }

    /// <summary>
    /// Корневая модель файла конфигурации ccgen.json.
    /// </summary>
    public class AppConfig
    {
        /// <summary>
        /// Секция подключения к mj.
        /// </summary>
        public MjConfig? Mj { get; set; }
    }

    /// <summary>
    /// Итоговые параметры подключения после слияния всех источников.
    /// </summary>
    public class ResolvedConnection
    {
        /// <summary>
        /// Базовый URL сервера mj без завершающего слэша.
        /// </summary>
        public string BaseUrl { get; set; } = "";

        /// <summary>
        /// API-ключ mj.
        /// </summary>
        public string ApiKey { get; set; } = "";
    }

    /// <summary>
    /// Загрузка и слияние конфигурации ccgen.
    /// </summary>
    /// <remarks>
    /// Порядок приоритета источников (от высшего к низшему):
    /// аргументы командной строки (-u/-k), переменные окружения
    /// MJ_API_URL/MJ_API_KEY, файл ccgen.json в рабочем каталоге
    /// или рядом с исполняемым файлом.
    /// </remarks>
    public static class ConfigLoader
    {
        /// <summary>
        /// Имя файла конфигурации.
        /// </summary>
        public const string ConfigFileName = "ccgen.json";

        /// <summary>
        /// Загружает файл конфигурации из рабочего каталога или каталога exe.
        /// </summary>
        /// <returns>Модель конфигурации; пустая, если файл не найден.</returns>
        public static AppConfig LoadFile()
        {
            string? path = FindConfigFile();
            if (path == null)
                return new AppConfig();

            var json = File.ReadAllText(path);
            var cfg = JsonSerializer.Deserialize<AppConfig>(json, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true,
                ReadCommentHandling = JsonCommentHandling.Skip,
            });
            return cfg ?? new AppConfig();
        }

        /// <summary>
        /// Ищет файл конфигурации: сначала рабочий каталог, затем каталог exe.
        /// </summary>
        /// <returns>Полный путь к файлу или null, если не найден.</returns>
        public static string? FindConfigFile()
        {
            var cwdPath = Path.Combine(Directory.GetCurrentDirectory(), ConfigFileName);
            if (File.Exists(cwdPath))
                return cwdPath;

            var exePath = Path.Combine(AppContext.BaseDirectory, ConfigFileName);
            if (File.Exists(exePath))
                return exePath;

            return null;
        }

        /// <summary>
        /// Сливает конфигурацию из файла, переменных окружения и аргументов CLI.
        /// </summary>
        /// <param name="cliUrl">URL из аргумента -u или null.</param>
        /// <param name="cliKey">Ключ из аргумента -k или null.</param>
        /// <returns>Итоговые параметры подключения.</returns>
        public static ResolvedConnection Resolve(string? cliUrl, string? cliKey)
        {
            var file = LoadFile();

            var url = cliUrl
                ?? Environment.GetEnvironmentVariable("MJ_API_URL")
                ?? file.Mj?.BaseUrl
                ?? "";

            var key = cliKey
                ?? Environment.GetEnvironmentVariable("MJ_API_KEY")
                ?? file.Mj?.ApiKey
                ?? "";

            return new ResolvedConnection
            {
                BaseUrl = url.TrimEnd('/'),
                ApiKey = key,
            };
        }
    }
}
