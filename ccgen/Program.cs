using OfficeOpenXml;
using System.Text;
using System.Text.Json;
using ccgen;
using utils;

ExcelPackage.License.SetNonCommercialPersonal("Gavrilov AG");

Console.InputEncoding = Encoding.UTF8;
Console.OutputEncoding = Encoding.UTF8;

// Параметры командной строки
string inputJson = "";
string outFileName = "";
string paternFile = "cc_pattern.xlsx";
string groupFilter = "";
string xlsHeadmanDir = "";
string cliUrl = null;
string cliKey = null;
string yearOverride = "";
int versionId = 0;
bool singleFile = false;

for (int i = 0; i < args.Length; ++i)
{
    switch (args[i])
    {
        case "-?":
            Console.WriteLine();
            Console.WriteLine("ccgen [ПАРАМЕТРЫ]");
            Console.WriteLine();
            Console.WriteLine("ПАРАМЕТРЫ:");
            Console.WriteLine("   -o PATH — путь к файлу (с -g) или каталогу результата");
            Console.WriteLine("   -p FILE — файл шаблона, по умолчанию cc_pattern.xlsx");
            Console.WriteLine("   -g — вывод в один файл");
            Console.WriteLine("   -grp LIST — имена групп через запятую, по умолчанию все группы версии");
            Console.WriteLine("   -v ID — идентификатор версии журнала, по умолчанию текущая");
            Console.WriteLine("   -x DIR — каталог xls для определения старост по жирному шрифту");
            Console.WriteLine("   -i FILE — входной JSON-файл вместо API (режим совместимости)");
            Console.WriteLine("   -y YEAR — учебный год для режима JSON, например 2026/2027");
            Console.WriteLine("   -u URL — базовый URL сервера mj (переопределяет конфигурацию)");
            Console.WriteLine("   -k KEY — API-ключ mj (переопределяет конфигурацию)");
            Console.WriteLine();
            Console.WriteLine("      Источники данных о студентах: API системы «Модульный журнал»");
            Console.WriteLine("      (конфигурация ccgen.json, переменные MJ_API_URL/MJ_API_KEY или -u/-k)");
            Console.WriteLine("      либо JSON-файл формата gparce в режиме совместимости.");
            Console.WriteLine();
            Console.WriteLine("      Теги в файле шаблона:");
            Console.WriteLine("      %group% — имя группы");
            Console.WriteLine("      %year% — учебный год");
            Console.WriteLine("      %nstud% — номер студента по порядку");
            Console.WriteLine("      %zach% — номер зачётной книжки");
            Console.WriteLine("      %surname%, %name%, %patr% — фамилия, имя, отчество по столбцам");
            Console.WriteLine("      %studN% — ФИО первого студента, где N=");
            Console.WriteLine("         1 — ФИО занимает 3 ячейки");
            Console.WriteLine("         2 — ФИО занимает 1 ячейку");
            Console.WriteLine("         3 — ФИО занимает 1 ячейку в формате Фамилия И. О.");
            Console.WriteLine("         4 — ФИО занимает 1 ячейку в формате Фамилия Имя");
            Console.WriteLine("         5 — ФИО занимает 1 ячейку в формате Фамилия Имя О.");
            Console.WriteLine();
            return;
        case "-i": inputJson = args[++i]; break;
        case "-o": outFileName = args[++i]; break;
        case "-p": paternFile = args[++i]; break;
        case "-g": singleFile = true; break;
        case "-grp": groupFilter = args[++i]; break;
        case "-v": versionId = int.Parse(args[++i]); break;
        case "-x": xlsHeadmanDir = args[++i]; break;
        case "-y": yearOverride = args[++i]; break;
        case "-u": cliUrl = args[++i]; break;
        case "-k": cliKey = args[++i]; break;
    }
}

if (outFileName == "")
{
    Console.WriteLine("Не задан путь вывода -o");
    return;
}

if (!File.Exists(paternFile))
{
    Console.WriteLine($"Файл шаблона не найден: {paternFile}");
    return;
}

// Загрузка данных о студентах
GroupList grlist;
string year;

// Стандартный ввод читается до конца потока; пустой поток в скриптах JSON-вводом не считается
string stdinJson = "";
if (Console.IsInputRedirected)
{
    stdinJson = Console.In.ReadToEnd();
}

if (stdinJson.Trim() != "" && inputJson != "")
{
    Console.WriteLine("Неоднозначный ввод");
    return;
}

bool jsonMode = stdinJson.Trim() != "" || inputJson != "";

if (jsonMode)
{
    string json;
    if (stdinJson.Trim() != "")
    {
        json = stdinJson;
    }
    else
    {
        json = File.ReadAllText(inputJson, Encoding.UTF8);
    }

    grlist = JsonSerializer.Deserialize<GroupList>(json) ?? new GroupList();

    // Год: из -y либо вычисляется из текущей даты — учебный год начинается в сентябре
    if (yearOverride != "")
    {
        year = yearOverride;
    }
    else
    {
        var now = DateTime.Now;
        int y = now.Month >= 9 ? now.Year : now.Year - 1;
        year = $"{y}/{y + 1}";
    }
}
else
{
    // Режим API внешней системы
    var connection = ConfigLoader.Resolve(cliUrl, cliKey);
    if (connection.BaseUrl == "" || connection.ApiKey == "")
    {
        Console.WriteLine("Не заданы параметры подключения к mj: создайте ccgen.json,");
        Console.WriteLine("задайте MJ_API_URL/MJ_API_KEY или передайте -u URL -k KEY");
        return;
    }

    var client = new MjClient(connection);
    try
    {
        var version = versionId > 0
            ? await client.GetVersionAsync(versionId)
            : await client.GetCurrentVersionAsync();
        year = version.AcademicYear;
        Console.WriteLine($"Версия журнала: {version.DisplayName ?? year}");

        Console.WriteLine("Загрузка студентов из API...");
        var students = await client.GetAllStudentsAsync(versionId > 0 ? versionId : null);
        Console.WriteLine($"Получено студентов: {students.Count}");

        // Группировка студентов по имени группы — серверного списка групп в API нет
        grlist = new GroupList();
        foreach (var gr in students.GroupBy(s => s.GroupName ?? ""))
        {
            if (gr.Key == "")
                continue;
            var group = new utils.Group { Name = gr.Key };
            foreach (var s in gr.OrderBy(s => s.LastName ?? "").ThenBy(s => s.FirstName ?? ""))
            {
                group.Students.Add(new Student
                {
                    Surname = s.LastName ?? "",
                    Name = s.FirstName ?? "",
                    Lastname = s.Patronymic ?? "",
                    RecordBookNumber = s.Id,
                });
            }
            grlist.Groups.Add(group);
        }
        grlist.Groups.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.Ordinal));
    }
    catch (Exception ex)
    {
        Console.WriteLine($"Ошибка обращения к API: {ex.Message}");
        return;
    }
}

// Фильтр групп
if (groupFilter != "")
{
    var wanted = groupFilter.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
    var found = new HashSet<string>();
    grlist.Groups = grlist.Groups.Where(g =>
    {
        if (wanted.Contains(g.Name))
        {
            found.Add(g.Name);
            return true;
        }
        return false;
    }).ToList();

    foreach (var w in wanted.Where(w => !found.Contains(w)))
        Console.WriteLine($"Предупреждение: группа «{w}» не найдена");
}

if (grlist.Groups.Count == 0)
{
    Console.WriteLine("Нет групп для генерации");
    return;
}

// Определение старост из xls-файлов
if (xlsHeadmanDir != "")
{
    var matched = HeadmanMatcher.Apply(grlist, xlsHeadmanDir);
    Console.WriteLine($"Старосты из xls: сопоставлено {matched}");
}

// Генерация
var templatePackage = new ExcelPackage(new FileInfo(paternFile));

if (singleFile)
{
    var package = new ExcelPackage();
    foreach (var gr in grlist.Groups)
        TemplateEngine.RenderGroup(templatePackage, package, gr, year);

    TemplateEngine.FixSheetSelection(package);
    package.SaveAs($"{outFileName}.xlsx");
    Console.WriteLine($"Записан файл {outFileName}.xlsx");
}
else
{
    Directory.CreateDirectory(outFileName);
    foreach (var gr in grlist.Groups)
    {
        var package = new ExcelPackage();
        TemplateEngine.RenderGroup(templatePackage, package, gr, year);
        TemplateEngine.FixSheetSelection(package);

        var fileName = gr.Name ?? "group";
        foreach (var ch in Path.GetInvalidFileNameChars())
            fileName = fileName.Replace(ch, '_');

        package.SaveAs(Path.Combine(outFileName, $"{fileName}.xlsx"));
    }
    Console.WriteLine($"Записано файлов: {grlist.Groups.Count} в каталог {outFileName}");
}
