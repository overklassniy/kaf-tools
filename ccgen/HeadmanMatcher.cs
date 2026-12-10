using utils;

namespace ccgen
{
    /// <summary>
    /// Сопоставление старост из xls-файлов списков групп со студентами,
    /// полученными из API.
    /// </summary>
    /// <remarks>
    /// Во внешней системе понятия «староста» нет, поэтому при указании -x DIR
    /// выполняется гибридная схема: xls-файлы разбираются тем же парсером, что
    /// и в gparce, жирные фамилии сопоставляются со студентами API по
    /// нормализованному ФИО внутри группы с совпадающим именем.
    /// Сопоставление по ФИО хрупкое: разнобой в написании и однофамильцы
    /// дают промахи, поэтому все несопоставленные жирные ФИО выводятся
    /// как предупреждения.
    /// </remarks>
    public static class HeadmanMatcher
    {
        /// <summary>
        /// Проставляет признак IsHeadman студентам групп по данным xls-файлов каталога.
        /// </summary>
        /// <param name="groups">Группы со студентами (из API или JSON).</param>
        /// <param name="xlsdir">Каталог xls-файлов со списками групп.</param>
        /// <returns>Число сопоставленных старост.</returns>
        public static int Apply(GroupList groups, string xlsdir)
        {
            var xlsGroups = XlsGroupParser.ParseDirectory(xlsdir);

            // Индекс групп API по нормализованным именам
            var apiByName = new Dictionary<string, utils.Group>();
            foreach (var g in groups.Groups)
            {
                if (g.Name != null)
                    apiByName[Normalize(g.Name)] = g;
            }

            int matched = 0;
            foreach (var xg in xlsGroups.Groups)
            {
                var headmen = xg.Students.Where(s => s.IsHeadman).ToList();
                if (headmen.Count == 0)
                    continue;

                // Имя группы в xls может отличаться от имени в API:
                // сначала пробуем стандартизованное имя, затем полное
                utils.Group? apiGroup = null;
                if (!string.IsNullOrWhiteSpace(xg.StandardName))
                    apiByName.TryGetValue(Normalize(xg.StandardName), out apiGroup);
                if (apiGroup == null && !string.IsNullOrWhiteSpace(xg.Name))
                    apiByName.TryGetValue(Normalize(xg.Name), out apiGroup);

                if (apiGroup == null)
                {
                    Console.Error.WriteLine($"Предупреждение: группа «{xg.Name}» из xls не найдена в данных API, старосты пропущены");
                    continue;
                }

                foreach (var headman in headmen)
                {
                    var key = NormalizeFio(headman.Surname, headman.Name, headman.Lastname);
                    var found = apiGroup.Students.FirstOrDefault(s =>
                        NormalizeFio(s.Surname, s.Name, s.Lastname) == key);

                    if (found != null)
                    {
                        found.IsHeadman = true;
                        matched++;
                    }
                    else
                    {
                        Console.Error.WriteLine($"Предупреждение: староста «{headman.Surname} {headman.Name} {headman.Lastname}» группы «{xg.Name}» не сопоставлен со студентами API");
                    }
                }
            }

            return matched;
        }

        /// <summary>
        /// Нормализует ФИО для сравнения: нижний регистр, ё в е, схлопывание пробелов.
        /// </summary>
        private static string NormalizeFio(string? surname, string? name, string? lastname)
        {
            return Normalize($"{surname} {name} {lastname}");
        }

        /// <summary>
        /// Нормализует строку для сравнения.
        /// </summary>
        private static string Normalize(string? s)
        {
            if (s == null)
                return "";
            return string.Join(" ", s.ToLowerInvariant().Replace('ё', 'е')
                .Split(' ', StringSplitOptions.RemoveEmptyEntries));
        }
    }
}
