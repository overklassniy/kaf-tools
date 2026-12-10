using System.Text.Json.Serialization;

namespace ccgen
{
    /// <summary>
    /// Модель ответа mj API о версии журнала (элемент списка или текущая версия).
    /// </summary>
    /// <remarks>
    /// Соответствует JournalVersionListItem mj: GET /api/v1/journal-versions/current.
    /// </remarks>
    public class JournalVersionDto
    {
        /// <summary>
        /// Идентификатор версии журнала.
        /// </summary>
        [JsonPropertyName("id")]
        public int Id { get; set; }

        /// <summary>
        /// Учебный год (год начала): для «2026/2027» хранится 2026.
        /// </summary>
        [JsonPropertyName("year")]
        public int Year { get; set; }

        /// <summary>
        /// Семестр: 1 — осенний, 2 — весенний.
        /// </summary>
        [JsonPropertyName("semester")]
        public int Semester { get; set; }

        /// <summary>
        /// Признак текущей версии.
        /// </summary>
        [JsonPropertyName("is_current")]
        public bool IsCurrent { get; set; }

        /// <summary>
        /// Отображаемое название версии, например «2026/2027 — 1 семестр (осенний)».
        /// </summary>
        [JsonPropertyName("display_name")]
        public string? DisplayName { get; set; }

        /// <summary>
        /// Учебный год в формате контрольной карты: «2026/2027».
        /// </summary>
        public string AcademicYear => $"{Year}/{Year + 1}";
    }

    /// <summary>
    /// Модель ответа mj API о студенте.
    /// </summary>
    /// <remarks>
    /// Соответствует элементу списка GET /api/v1/students.
    /// Идентификатор студента совпадает с номером зачётной книжки —
    /// проверено по модели mj (students.id autoincrement=False,
    /// колонка экспорта «Зачёт. книжка» выводит id).
    /// </remarks>
    public class StudentDto
    {
        /// <summary>
        /// Идентификатор студента, он же номер зачётной книжки.
        /// </summary>
        [JsonPropertyName("id")]
        public long Id { get; set; }

        /// <summary>
        /// Фамилия.
        /// </summary>
        [JsonPropertyName("last_name")]
        public string? LastName { get; set; }

        /// <summary>
        /// Имя; может быть null у иностранных студентов.
        /// </summary>
        [JsonPropertyName("first_name")]
        public string? FirstName { get; set; }

        /// <summary>
        /// Отчество; может быть null.
        /// </summary>
        [JsonPropertyName("patronymic")]
        public string? Patronymic { get; set; }

        /// <summary>
        /// Идентификатор группы.
        /// </summary>
        [JsonPropertyName("group_id")]
        public int GroupId { get; set; }

        /// <summary>
        /// Название группы.
        /// </summary>
        [JsonPropertyName("group_name")]
        public string? GroupName { get; set; }

        /// <summary>
        /// Признак активности (неактивные скрыты из импорта).
        /// </summary>
        [JsonPropertyName("is_active")]
        public bool IsActive { get; set; }
    }

    /// <summary>
    /// Страница ответа GET /api/v1/students без группировки.
    /// </summary>
    public class StudentsPageDto
    {
        /// <summary>
        /// Студенты текущей страницы.
        /// </summary>
        [JsonPropertyName("students")]
        public List<StudentDto> Students { get; set; } = new List<StudentDto>();

        /// <summary>
        /// Общее число студентов в выборке.
        /// </summary>
        [JsonPropertyName("total")]
        public int Total { get; set; }

        /// <summary>
        /// Номер страницы.
        /// </summary>
        [JsonPropertyName("page")]
        public int Page { get; set; }

        /// <summary>
        /// Размер страницы.
        /// </summary>
        [JsonPropertyName("per_page")]
        public int PerPage { get; set; }
    }
}
