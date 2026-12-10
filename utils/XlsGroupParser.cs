using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System.Text.RegularExpressions;

namespace utils
{
    /// <summary>
    /// Парсер xls/xlsx-файлов со списками групп в модель <see cref="GroupList"/>.
    /// </summary>
    /// <remarks>
    /// Алгоритм: в каждом файле на каждом листе ищется ячейка со значением "1".
    /// Если под ней идёт столбик порядковых номеров 1, 2, 3..., он считается
    /// списком группы: фамилия, имя, отчество читаются из трёх соседних колонок
    /// справа. Староста определяется по жирному начертанию фамилии.
    /// Имя и направление группы берутся из строки над первым номером.
    /// Обработанные диапазоны исключаются из дальнейшего обхода для оптимизации.
    /// </remarks>
    public static class XlsGroupParser
    {
        /// <summary>
        /// Разбирает все xls/xlsx-файлы каталога в список групп.
        /// </summary>
        /// <param name="xlsdir">Каталог с файлами списков групп.</param>
        /// <returns>Список групп, отсортированный по имени группы.</returns>
        /// <remarks>
        /// Файлы обрабатываются параллельно; добавление групп в общий
        /// список защищено блокировкой, так как List&lt;T&gt; не потокобезопасен.
        /// </remarks>
        public static GroupList ParseDirectory(string xlsdir)
        {
            var fl = Directory.GetFiles(xlsdir, "*.xls*");

            GroupList groups = new GroupList();

            Regex gr_regex = new Regex("[А-Я]{3}(-[0-9]{2}){2}");
            Regex direction_regex = new Regex("[0-9]{2}(.[0-9]{2}){2}");

            object sync = new object();

            Parallel.ForEach(fl, f =>
            {
                FileInfo fi = new FileInfo(f);
                NPOI.SS.UserModel.IWorkbook wb;

                using FileStream file = new FileStream(fi.FullName, FileMode.Open, FileAccess.Read);
                if (fi.Extension == ".xls")
                {
                    wb = new HSSFWorkbook(file);
                }
                else
                {
                    wb = new XSSFWorkbook(file);
                }
                file.Close();

                for (int _i = 0; _i < wb.NumberOfSheets; ++_i)
                {
                    var ws = wb.GetSheetAt(_i);

                    List<Rect> rects = new List<Rect>();

                    for (int row = 0; row < ws.LastRowNum; row++)
                    {
                        var _r = ws.GetRow(row);
                        if (_r == null) continue;
                        for (int col = 0; col < _r.LastCellNum; col++)
                        {
                            ICell cell = _r.GetCell(col);

                            // Проверка, входит ли текущая ячейка в исключённый диапазон
                            if (rects.Select(x => x.IsThere(row, col)).Any(x => x == true))
                                continue;

                            // Ищем ячейку со значением 1; если под ней столбик
                            // 1 2 3 ..., то это список группы — считываем его,
                            // пока последовательность не закончится
                            if (cell?.ToString() == "1")
                            {
                                utils.Group group = new utils.Group();

                                Rect r = new Rect { Row1 = row - 1, Col1 = col, Col2 = col + 3, Row2 = row };

                                for (int i = 0; i < 99; ++i)
                                {
                                    var val = ws.GetRow(row + i)?.GetCell(col)?.ToString();

                                    if (val == null) break;
                                    if (!Int32.TryParse(val, out var num))
                                        num = 0;
                                    if (num - 1 == i || num == 0)
                                    {
                                        r.Row2 = i;

                                        var sn = ws.GetRow(row + i).GetCell(col + 1)?.ToString();
                                        var n = ws.GetRow(row + i).GetCell(col + 2)?.ToString();
                                        var ln = ws.GetRow(row + i).GetCell(col + 3)?.ToString();
                                        var extra = ws.GetRow(row + i).GetCell(col + 4)?.ToString();

                                        if (sn == null || sn == "")
                                            break;

                                        Student student = new Student
                                        {
                                            Surname = sn,
                                            Name = n,
                                            Lastname = ln,
                                            Extainfo = extra
                                        };

                                        if (ws.GetRow(row + i).GetCell(col + 1).CellStyle.GetFont(wb).IsBold)
                                            student.IsHeadman = true;
                                        group.Students.Add(student);
                                    }
                                    else
                                        break;
                                }
                                // Добавляем текущий диапазон, в котором список группы,
                                // в запрещённый для оптимизации обхода ячеек
                                rects.Add(r);

                                if (group.Students.Count > 1)
                                {
                                    group.Name = ws.GetRow(row - 1).GetCell(col + 1)?.ToString()?.Trim();
                                    group.Direction = ws.GetRow(row - 1).GetCell(col + 3)?.ToString()?.Trim();

                                    var match = gr_regex.Match(group.Name);
                                    if (match.Success)
                                        group.StandardName = match.Groups[0].Value;
                                    lock (sync)
                                    {
                                        groups.Groups.Add(group);
                                    }
                                    if (group.Direction != null)
                                    {
                                        var matches = direction_regex.Matches(group.Direction);
                                        foreach (Match m in matches)
                                        {
                                            group.StandardDirection += m.Groups[0].Value + " ";
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            });

            groups.Groups.Sort((a, b) => a.Name.CompareTo(b.Name));

            return groups;
        }
    }

    /// <summary>
    /// Прямоугольный диапазон на листе Excel.
    /// </summary>
    public class Rect
    {
        /// <summary>
        /// Верхняя граница диапазона, включительно.
        /// </summary>
        public int Row1 { set; get; }

        /// <summary>
        /// Левая граница диапазона, включительно.
        /// </summary>
        public int Col1 { set; get; }

        /// <summary>
        /// Нижняя граница диапазона, включительно.
        /// </summary>
        public int Row2 { set; get; }

        /// <summary>
        /// Правая граница диапазона, включительно.
        /// </summary>
        public int Col2 { set; get; }

        /// <summary>Проверяет, попадает ли ячейка в прямоугольный диапазон.</summary>
        /// <param name="row">Номер строки ячейки.</param>
        /// <param name="col">Номер столбца ячейки.</param>
        /// <returns>Признак попадания ячейки в диапазон.</returns>
        public bool IsThere(int row, int col)
        {
            return row >= Row1 && row <= Row2 && col >= Col1 && col <= Col2;
        }
    }
}
