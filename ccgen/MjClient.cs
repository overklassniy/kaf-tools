using System.Net.Http.Json;
using System.Text.Json;

namespace ccgen
{
    /// <summary>
    /// HTTP-клиент API внешней системы «Модульный журнал».
    /// </summary>
    /// <remarks>
    /// Аутентификация — заголовок X-API-Key, ключ наследует права владельца.
    /// Для получения студентов у владельца ключа должно быть право students.view.
    /// </remarks>
    public class MjClient
    {
        private readonly HttpClient _http;
        private readonly string _baseUrl;

        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true,
        };

        /// <summary>
        /// Создаёт клиент по итоговым параметрам подключения.
        /// </summary>
        /// <param name="connection">Параметры подключения из конфигурации.</param>
        public MjClient(ResolvedConnection connection)
        {
            _baseUrl = connection.BaseUrl.TrimEnd('/');
            _http = new HttpClient();
            _http.DefaultRequestHeaders.Add("X-API-Key", connection.ApiKey);
            _http.Timeout = TimeSpan.FromSeconds(100);
        }

        /// <summary>
        /// Получает текущую версию журнала.
        /// </summary>
        /// <returns>Текущая версия журнала с годом и семестром.</returns>
        public async Task<JournalVersionDto> GetCurrentVersionAsync()
        {
            return await GetJson<JournalVersionDto>("/api/v1/journal-versions/current")
                ?? throw new InvalidOperationException("Пустой ответ о текущей версии журнала");
        }

        /// <summary>
        /// Получает версию журнала по идентификатору.
        /// </summary>
        /// <param name="versionId">Идентификатор версии журнала.</param>
        /// <returns>Версия журнала с годом и семестром.</returns>
        public async Task<JournalVersionDto> GetVersionAsync(int versionId)
        {
            return await GetJson<JournalVersionDto>($"/api/v1/journal-versions/{versionId}")
                ?? throw new InvalidOperationException($"Пустой ответ о версии журнала {versionId}");
        }

        /// <summary>
        /// Получает всех студентов выборки постранично.
        /// </summary>
        /// <param name="journalVersionId">
        /// Идентификатор версии журнала для фильтрации; null — версия по умолчанию
        /// (текущая, определяется сервером).
        /// </param>
        /// <returns>Полный список студентов выборки.</returns>
        /// <remarks>
        /// Серверной фильтрации по имени группы нет, поэтому выкачиваются все
        /// студенты версии постранично по 200 записей. Первая страница читается
        /// отдельно для получения total, остальные — параллельно.
        /// Неактивные студенты сервером по умолчанию не возвращаются.
        /// </remarks>
        public async Task<List<StudentDto>> GetAllStudentsAsync(int? journalVersionId)
        {
            const int perPage = 200;

            var first = await GetStudentsPageAsync(1, perPage, journalVersionId);
            var result = new List<StudentDto>(first.Students);

            int pages = (int)Math.Ceiling(first.Total / (double)perPage);
            if (pages > 1)
            {
                var tasks = Enumerable.Range(2, pages - 1)
                    .Select(p => GetStudentsPageAsync(p, perPage, journalVersionId))
                    .ToArray();
                foreach (var page in await Task.WhenAll(tasks))
                    result.AddRange(page.Students);
            }

            return result;
        }

        /// <summary>
        /// Получает одну страницу списка студентов.
        /// </summary>
        /// <param name="page">Номер страницы.</param>
        /// <param name="perPage">Размер страницы.</param>
        /// <param name="journalVersionId">Идентификатор версии журнала или null для версии по умолчанию.</param>
        /// <returns>Страница со студентами и общим числом записей.</returns>
        private async Task<StudentsPageDto> GetStudentsPageAsync(int page, int perPage, int? journalVersionId)
        {
            var url = $"/api/v1/students?page={page}&per_page={perPage}";
            if (journalVersionId.HasValue)
                url += $"&journal_version_id={journalVersionId.Value}";

            return await GetJson<StudentsPageDto>(url)
                ?? throw new InvalidOperationException($"Пустой ответ списка студентов, страница {page}");
        }

        /// <summary>
        /// Выполняет GET-запрос и десериализует JSON-ответ.
        /// </summary>
        /// <remarks>
        /// При ошибке HTTP выбрасывает InvalidOperationException с кодом,
        /// фрагментом ответа и подсказкой для типичных случаев:
        /// 401 — невалидный ключ, 403 — не хватает прав (нужно students.view).
        /// </remarks>
        /// <typeparam name="T">Модель ответа API.</typeparam>
        /// <param name="relativeUrl">Относительный URL endpoint-а API.</param>
        /// <returns>Десериализованный ответ API.</returns>
        /// <exception cref="InvalidOperationException">Сервер вернул ошибку HTTP.</exception>
        private async Task<T?> GetJson<T>(string relativeUrl)
        {
            var response = await _http.GetAsync(_baseUrl + relativeUrl);
            var body = await response.Content.ReadAsStringAsync();

            if (!response.IsSuccessStatusCode)
            {
                var hint = (int)response.StatusCode switch
                {
                    401 => " Проверьте API-ключ.",
                    403 => " Не хватает прав: владельцу ключа нужно право students.view.",
                    404 => " Адрес не найден — проверьте базовый URL сервера mj.",
                    _ => "",
                };
                var excerpt = body.Length > 300 ? body.Substring(0, 300) : body;
                throw new InvalidOperationException(
                    $"Ошибка API mj: HTTP {(int)response.StatusCode} при GET {relativeUrl}.{hint}\n{excerpt}");
            }

            return JsonSerializer.Deserialize<T>(body, JsonOptions);
        }
    }
}
