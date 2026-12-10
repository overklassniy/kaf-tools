namespace utils
{
    /// <summary>
    /// Модель студента для списков групп и контрольных карт.
    /// </summary>
    /// <remarks>
    /// Имена свойств сохраняют исторический контракт JSON, поэтому часть обозначений может отличаться от принятой в проекте терминологии.
    /// </remarks>
    public class Student
    {
        /// <summary>
        /// Имя студента.
        /// </summary>
        public string Name { set; get; }

        /// <summary>
        /// Фамилия студента.
        /// </summary>
        public string Surname { set; get; }

        /// <summary>
        /// Отчество студента.
        /// </summary>
        public string Lastname { set; get; }

        /// <summary>
        /// Признак того, что студент является старостой группы.
        /// </summary>
        public bool IsHeadman { set; get; } = false;

        /// <summary>
        /// Номер зачётной книжки студента. 0 — номер неизвестен.
        /// </summary>
        /// <remarks>
        /// При получении данных из API внешней системы совпадает с id студента.
        /// </remarks>
        public long RecordBookNumber { set; get; } = 0;

        /// <summary>
        /// Дополнительные сведения о студенте из дополнительной колонки списка.
        /// </summary>
        /// <remarks>
        /// Имя свойства содержит историческое написание «Extainfo» и сохранено для совместимости с JSON.
        /// </remarks>
        public string Extainfo { set; get; }
    }

    /// <summary>
    /// Модель студенческой группы.
    /// </summary>
    public class Group
    {
        /// <summary>
        /// Название группы в исходном виде.
        /// </summary>
        public string Name { set; get; }

        /// <summary>
        /// Нормализованное название группы, извлечённое из исходного названия.
        /// </summary>
        public string StandardName { set; get; }

        /// <summary>
        /// Направление подготовки в исходном виде.
        /// </summary>
        public string Direction { set; get; }

        /// <summary>
        /// Нормализованное направление, извлечённое из исходного направления.
        /// </summary>
        public string StandardDirection { set; get; }

        /// <summary>
        /// Студенты группы.
        /// </summary>
        public List<Student> Students { set; get; } = new List<Student>();
    }

    /// <summary>
    /// Контейнер списка групп для сериализации в JSON.
    /// </summary>
    public class GroupList
    {
        /// <summary>
        /// Список групп.
        /// </summary>
        public List<Group> Groups { set; get; } = new List<Group>();
    }

    /// <summary>
    /// Модель дисциплины для инструментов расписания.
    /// </summary>
    /// <remarks>
    /// Модель оставлена для совместимости с заделом под инструменты расписания.
    /// </remarks>
    public class Discipline
    {
        /// <summary>
        /// Название дисциплины.
        /// </summary>
        public string Name { set; get; }

        /// <summary>
        /// Учебный поток дисциплины.
        /// </summary>
        public string Stream { set; get; }

        /// <summary>
        /// Данные о лекторе дисциплины.
        /// </summary>
        public string Lektor { set; get; }

        /// <summary>
        /// Сведения о практических занятиях.
        /// </summary>
        public Dictionary<string, string> Practice { set; get; } = new Dictionary<string, string>();

        /// <summary>
        /// Сведения о лабораторных занятиях.
        /// </summary>
        public Dictionary<string, string> Laboratories { set; get; } = new Dictionary<string, string>();
    }

    /// <summary>
    /// Модель расписания для инструментов расписания.
    /// </summary>
    /// <remarks>
    /// Контейнер дисциплин оставлен для совместимости с заделом под инструменты расписания.
    /// </remarks>
    public class ScheduleInfo
    {
        /// <summary>
        /// Список дисциплин расписания.
        /// </summary>
        public List<Discipline> disciplines { set; get; } = new List<Discipline>();
    }
}
