using OfficeOpenXml;
using System.Text;
using utils;

namespace ccgen
{
    /// <summary>
    /// Движок заполнения шаблона контрольной карты данными группы.
    /// </summary>
    /// <remarks>
    /// Теги в шаблоне (каждый столбцовый тег задаёт начало вертикального ряда,
    /// студент i пишется в строку tagRow + i):
    /// %group% — имя группы; %year% — учебный год; %nstud% — порядковый номер;
    /// %zach% — номер зачётной книжки; %surname%/%name%/%patr% — ФИО по столбцам;
    /// %stud1%-%stud5% — режимы совместимости ФИО.
    /// Зона студентов — строка первого столбцового тега и следующие за ней строки
    /// с одинаковым стилем в колонке тега; её размер подгоняется под число студентов.
    /// </remarks>
    public static class TemplateEngine
    {
        private const int ScanLimit = 100;

        /// <summary>
        /// Найденные в листе позиции тегов.
        /// </summary>
        private class TagMap
        {
            public List<(int Row, int Col)> Group = new();
            public List<(int Row, int Col)> Year = new();
            public List<(int Row, int Col)> NStud = new();
            public List<(int Row, int Col)> Zach = new();
            public List<(int Row, int Col)> Surname = new();
            public List<(int Row, int Col)> Name = new();
            public List<(int Row, int Col)> Patr = new();
            public Dictionary<int, List<(int Row, int Col)>> StudModes = new();
        }

        /// <summary>
        /// Копирует все листы шаблона в выходную книгу и заполняет их данными группы.
        /// </summary>
        /// <param name="templatePackage">Книга шаблона.</param>
        /// <param name="outPackage">Выходная книга группы.</param>
        /// <param name="group">Данные группы со студентами.</param>
        /// <param name="year">Учебный год строкой вида «2026/2027».</param>
        public static void RenderGroup(ExcelPackage templatePackage, ExcelPackage outPackage, utils.Group group, string year)
        {
            int sheetNum = 1;
            foreach (var templateSheet in templatePackage.Workbook.Worksheets)
            {
                var sheetName = MakeSheetName(group.Name, sheetNum, outPackage);
                sheetNum++;
                var sheet = outPackage.Workbook.Worksheets.Add(sheetName, templateSheet);
                RenderSheet(sheet, group, year);
            }
        }

        /// <summary>
        /// Формирует имя листа «ИмяГруппы N» с учётом лимита Excel в 31 символ
        /// и уникальности внутри книги.
        /// </summary>
        private static string MakeSheetName(string groupName, int num, ExcelPackage package)
        {
            string baseName = $"{groupName} {num}";
            // Недопустимые для имён листов символы заменяются пробелом
            foreach (var ch in new[] { '\\', '/', '?', '*', '[', ']', ':' })
                baseName = baseName.Replace(ch, ' ');
            if (baseName.Length > 31)
                baseName = baseName.Substring(0, 31);

            var name = baseName;
            int suffix = 2;
            while (package.Workbook.Worksheets.Any(ws => ws.Name == name))
            {
                var tail = $"~{suffix++}";
                name = baseName.Length + tail.Length <= 31
                    ? baseName + tail
                    : baseName.Substring(0, 31 - tail.Length) + tail;
            }
            return name;
        }

        /// <summary>
        /// Заполняет один скопированный лист данными группы.
        /// </summary>
        private static void RenderSheet(ExcelWorksheet sheet, utils.Group group, string year)
        {
            var tags = ScanTags(sheet);
            int studentCount = group.Students.Count;

            // Зона студентов: строка первого столбцового тега плюс следующие
            // за ней однообразно размеченные строки шаблона
            int tagRow = FindTagRow(tags);
            int areaRows = 0;
            int uniformCol = 0;
            if (tagRow > 0)
                (areaRows, uniformCol) = DetectStudentArea(sheet, tagRow);

            if (tagRow > 0 && areaRows > 0)
            {
                // Подгонка зоны под максимум: студенты + запасные строки.
                // Запасные строки пустые и удаляются после замера — вставок
                // после заполнения не происходит, данные не сдвигаются.
                int needed = studentCount + RowFitter.MaxSpareRows;
                AdjustStudentArea(sheet, tagRow, areaRows, needed);
            }

            FillTags(sheet, tags, group, year, tagRow);
            RelocateYear(sheet, tags);

            // Автоширина столбцов ФИО по контенту
            AutoFitNameColumns(sheet, tags, tagRow, studentCount);

            // Замер и уменьшение запасных строк по расчёту влезания на страницу
            if (tagRow > 0 && areaRows > 0)
            {
                int spare = ComputeSpareForSheet(sheet, tagRow, studentCount);
                int excess = RowFitter.MaxSpareRows - spare;
                if (excess > 0)
                {
                    int deleteFrom = tagRow + studentCount + spare + 1;
                    sheet.DeleteRow(deleteFrom, excess);
                }
            }

            SetupPrint(sheet);
        }

        /// <summary>
        /// Сканирует лист в поиске тегов в диапазоне 100x100 ячеек.
        /// </summary>
        private static TagMap ScanTags(ExcelWorksheet sheet)
        {
            var map = new TagMap();
            for (int i = 1; i < ScanLimit; ++i)
                for (int j = 1; j < ScanLimit; ++j)
                {
                    var s = sheet.Cells[i, j].Value?.ToString();
                    switch (s)
                    {
                        case "%group%": map.Group.Add((i, j)); break;
                        case "%year%": map.Year.Add((i, j)); break;
                        case "%nstud%": map.NStud.Add((i, j)); break;
                        case "%zach%": map.Zach.Add((i, j)); break;
                        case "%surname%": map.Surname.Add((i, j)); break;
                        case "%name%": map.Name.Add((i, j)); break;
                        case "%patr%": map.Patr.Add((i, j)); break;
                        case "%stud1%": AddStudMode(map, 1, i, j); break;
                        case "%stud2%": AddStudMode(map, 2, i, j); break;
                        case "%stud3%": AddStudMode(map, 3, i, j); break;
                        case "%stud4%": AddStudMode(map, 4, i, j); break;
                        case "%stud5%": AddStudMode(map, 5, i, j); break;
                    }
                }
            return map;
        }

        private static void AddStudMode(TagMap map, int mode, int row, int col)
        {
            if (!map.StudModes.ContainsKey(mode))
                map.StudModes[mode] = new List<(int, int)>();
            map.StudModes[mode].Add((row, col));
        }

        /// <summary>
        /// Находит строку первого столбцового тега зоны студентов.
        /// </summary>
        private static int FindTagRow(TagMap tags)
        {
            var rows = new List<int>();
            rows.AddRange(tags.NStud.Select(x => x.Row));
            rows.AddRange(tags.Surname.Select(x => x.Row));
            rows.AddRange(tags.Name.Select(x => x.Row));
            rows.AddRange(tags.Patr.Select(x => x.Row));
            rows.AddRange(tags.Zach.Select(x => x.Row));
            foreach (var kv in tags.StudModes)
                rows.AddRange(kv.Value.Select(x => x.Row));
            return rows.Count > 0 ? rows.Min() : 0;
        }

        /// <summary>
        /// Определяет размер зоны студентов: строка тега плюс следующие за ней
        /// строки с тем же стилем в колонке тега, что и у строки tagRow + 1.
        /// </summary>
        /// <returns>Число строк зоны и колонка, по которой велось сравнение стилей.</returns>
        private static (int Rows, int Col) DetectStudentArea(ExcelWorksheet sheet, int tagRow)
        {
            // Колонка первого найденного тега в строке тега
            int col = 1;
            for (int j = 1; j < ScanLimit; ++j)
            {
                var s = sheet.Cells[tagRow, j].Value?.ToString();
                if (s != null && s.StartsWith("%") && s.EndsWith("%"))
                {
                    col = j;
                    break;
                }
            }

            var referenceStyle = sheet.Cells[tagRow + 1, col].StyleID;
            int rows = 1; // строка тега всегда входит в зону
            for (int r = tagRow + 1; r < tagRow + ScanLimit; ++r)
            {
                if (sheet.Cells[r, col].StyleID != referenceStyle)
                    break;
                rows++;
            }
            return (rows, col);
        }

        /// <summary>
        /// Подгоняет размер зоны студентов: удаляет лишние строки или вставляет
        /// недостающие со стилем последней строки зоны.
        /// </summary>
        private static void AdjustStudentArea(ExcelWorksheet sheet, int tagRow, int areaRows, int needed)
        {
            if (needed < areaRows)
            {
                // Удаляем хвост зоны — блок подписей сдвигается вверх
                sheet.DeleteRow(tagRow + needed, areaRows - needed);
            }
            else if (needed > areaRows)
            {
                // Вставляем строки в конец зоны со стилем её последней строки
                sheet.InsertRow(tagRow + areaRows, needed - areaRows, tagRow + areaRows - 1);
            }
        }

        /// <summary>
        /// Заполняет все найденные теги данными группы.
        /// </summary>
        private static void FillTags(ExcelWorksheet sheet, TagMap tags, utils.Group group, string year, int tagRow)
        {
            foreach (var (row, col) in tags.Group)
                sheet.Cells[row, col].Value = group.Name;

            foreach (var (row, col) in tags.Year)
                sheet.Cells[row, col].Value = year;

            for (int i = 0; i < group.Students.Count; ++i)
            {
                var student = group.Students[i];

                foreach (var (row, col) in tags.NStud)
                    WriteCell(sheet, row + i, col, i + 1, student.IsHeadman);

                foreach (var (row, col) in tags.Zach)
                {
                    if (student.RecordBookNumber > 0)
                        WriteCell(sheet, row + i, col, student.RecordBookNumber, student.IsHeadman);
                    else if (student.IsHeadman)
                        SetBold(sheet, row + i, col);
                }

                foreach (var (row, col) in tags.Surname)
                    WriteCell(sheet, row + i, col, student.Surname ?? "", student.IsHeadman);

                foreach (var (row, col) in tags.Name)
                    WriteCell(sheet, row + i, col, student.Name ?? "", student.IsHeadman);

                foreach (var (row, col) in tags.Patr)
                    WriteCell(sheet, row + i, col, student.Lastname ?? "", student.IsHeadman);

                foreach (var kv in tags.StudModes)
                    FillStudMode(sheet, kv.Key, kv.Value, student, i);
            }
        }

        /// <summary>
        /// Заполняет режимы совместимости ФИО %stud1%-%stud5% для одного студента.
        /// </summary>
        private static void FillStudMode(ExcelWorksheet sheet, int mode, List<(int Row, int Col)> positions, Student student, int i)
        {
            foreach (var (row, col) in positions)
            {
                switch (mode)
                {
                    case 1:
                        // ФИО занимает 3 соседние ячейки по горизонтали
                        WriteCell(sheet, row + i, col + 0, student.Surname ?? "", student.IsHeadman);
                        WriteCell(sheet, row + i, col + 1, student.Name ?? "", student.IsHeadman);
                        WriteCell(sheet, row + i, col + 2, student.Lastname ?? "", student.IsHeadman);
                        break;
                    case 2:
                        WriteCell(sheet, row + i, col, JoinParts(student.Surname, student.Name, student.Lastname), student.IsHeadman);
                        break;
                    case 3:
                        // Фамилия И. О.
                        WriteCell(sheet, row + i, col, FormatInitials(student, nameInitial: true, patrInitial: true, fullName: false), student.IsHeadman);
                        break;
                    case 4:
                        // Фамилия Имя; многословные части сокращаются после первого слова
                        WriteCell(sheet, row + i, col, JoinParts(AbbreviateMultiWord(student.Surname), AbbreviateMultiWord(student.Name)), student.IsHeadman);
                        break;
                    case 5:
                        // Фамилия Имя О.; многословные части сокращаются после первого слова
                        WriteCell(sheet, row + i, col, FormatInitials(student, nameInitial: false, patrInitial: true, fullName: true), student.IsHeadman);
                        break;
                }
            }
        }

        /// <summary>
        /// Соединяет непустые части ФИО пробелами.
        /// </summary>
        private static string JoinParts(params string?[] parts)
        {
            return string.Join(" ", parts.Where(p => !string.IsNullOrWhiteSpace(p)).Select(p => p!.Trim()));
        }

        /// <summary>
        /// Сокращает многословную часть ФИО: первое слово пишется полностью,
        /// последующие — первой буквой с точкой («Бонге Каньиме» -> «Бонге К.»).
        /// </summary>
        private static string AbbreviateMultiWord(string? part)
        {
            if (string.IsNullOrWhiteSpace(part))
                return "";
            var words = part.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries);
            var sb = new StringBuilder(words[0]);
            for (int k = 1; k < words.Length; ++k)
                sb.Append(' ').Append(words[k][0]).Append('.');
            return sb.ToString();
        }

        /// <summary>
        /// Форматирует ФИО с инициалами по режимам %stud3% и %stud5%.
        /// </summary>
        private static string FormatInitials(Student student, bool nameInitial, bool patrInitial, bool fullName)
        {
            var fio = AbbreviateMultiWord(student.Surname);
            if (!string.IsNullOrWhiteSpace(student.Name))
                fio += " " + (nameInitial ? student.Name.Trim()[0] + "." : AbbreviateMultiWord(student.Name));
            if (!string.IsNullOrWhiteSpace(student.Lastname))
                fio += " " + (patrInitial ? student.Lastname.Trim()[0] + "." : AbbreviateMultiWord(student.Lastname));
            return fio;
        }

        /// <summary>
        /// Записывает значение в ячейку и выделяет её жирным для старосты.
        /// </summary>
        private static void WriteCell(ExcelWorksheet sheet, int row, int col, object value, bool bold)
        {
            var cell = sheet.Cells[row, col];
            cell.Value = value;
            if (bold)
                cell.Style.Font.Bold = true;
        }

        /// <summary>
        /// Выделяет ячейку жирным без записи значения.
        /// </summary>
        private static void SetBold(ExcelWorksheet sheet, int row, int col)
        {
            sheet.Cells[row, col].Style.Font.Bold = true;
        }

        /// <summary>
        /// Применяет автоширину к столбцам с тегами ФИО по заполненным строкам.
        /// </summary>
        private static void AutoFitNameColumns(ExcelWorksheet sheet, TagMap tags, int tagRow, int studentCount)
        {
            if (tagRow <= 0 || studentCount <= 0)
                return;

            var columns = new HashSet<int>();
            columns.UnionWith(tags.Surname.Select(x => x.Col));
            columns.UnionWith(tags.Name.Select(x => x.Col));
            columns.UnionWith(tags.Patr.Select(x => x.Col));
            foreach (var kv in tags.StudModes)
            {
                // %stud1% занимает 3 колонки, остальные режимы — одну
                foreach (var x in kv.Value)
                {
                    columns.Add(x.Col);
                    if (kv.Key == 1)
                    {
                        columns.Add(x.Col + 1);
                        columns.Add(x.Col + 2);
                    }
                }
            }

            int lastRow = tagRow + studentCount - 1;
            foreach (var col in columns)
            {
                try
                {
                    sheet.Cells[tagRow, col, lastRow, col].AutoFitColumns();
                }
                catch (Exception)
                {
                    // Ручной расчёт ширины при сбое текстомера EPPlus
                    double maxLen = 0;
                    for (int r = tagRow; r <= lastRow; ++r)
                    {
                        var len = sheet.Cells[r, col].Value?.ToString()?.Length ?? 0;
                        if (len > maxLen) maxLen = len;
                    }
                    sheet.Column(col).Width = maxLen * 1.1 + 2;
                }
            }
        }

        /// <summary>
        /// Переносит ячейку учебного года в предпоследнюю колонку таблицы:
        /// год пишется в строку тега %year% в колонку на одну левее правого края
        /// использованного диапазона листа, исходная позиция тега очищается.
        /// </summary>
        private static void RelocateYear(ExcelWorksheet sheet, TagMap tags)
        {
            if (tags.Year.Count == 0)
                return;
            int lastCol = sheet.Dimension?.End?.Column ?? 0;
            if (lastCol < 3)
                return;
            int targetCol = lastCol - 1;

            foreach (var (row, col) in tags.Year)
            {
                if (col == targetCol)
                    continue;
                var source = sheet.Cells[row, col];
                var target = sheet.Cells[row, targetCol];
                target.StyleID = source.StyleID;
                target.Value = source.Value;
                source.Value = null;
            }
        }

        /// <summary>
        /// Замеряет лист и вычисляет число запасных строк по правилу влезания.
        /// </summary>
        private static int ComputeSpareForSheet(ExcelWorksheet sheet, int tagRow, int studentCount)
        {
            // Высоты строк: подпись-фиксированная часть — всё вне зоны студентов.
            // Зона после подгонки: [tagRow .. tagRow + studentCount + MaxSpare - 1]
            int areaEnd = tagRow + studentCount + RowFitter.MaxSpareRows - 1;
            int lastRow = sheet.Dimension?.End?.Row ?? areaEnd;

            double fixedHeight = 0;
            for (int r = 1; r <= lastRow; ++r)
            {
                if (r >= tagRow && r <= areaEnd)
                    continue;
                fixedHeight += GetRowHeight(sheet, r);
            }

            double studentRowHeight = GetRowHeight(sheet, tagRow);

            // Ширина контента — сумма ширин колонок в использованном диапазоне
            int lastCol = sheet.Dimension?.End?.Column ?? 15;
            double widthUnits = 0;
            for (int c = 1; c <= lastCol; ++c)
                widthUnits += GetColumnWidth(sheet, c);

            return RowFitter.ComputeSpareRows(studentCount, fixedHeight, studentRowHeight, widthUnits);
        }

        /// <summary>
        /// Высота строки в пунктах: пользовательская или высота по умолчанию.
        /// </summary>
        private static double GetRowHeight(ExcelWorksheet sheet, int row)
        {
            try
            {
                var h = sheet.Row(row).Height;
                // EPPlus возвращает -1 или высоту по умолчанию для незаданных строк
                if (h > 0)
                    return h;
            }
            catch (Exception) { }
            return RowFitter.DefaultRowHeightPt;
        }

        /// <summary>
        /// Ширина колонки в символьных единицах Excel.
        /// </summary>
        private static double GetColumnWidth(ExcelWorksheet sheet, int col)
        {
            try
            {
                var w = sheet.Column(col).Width;
                if (w > 0)
                    return w;
            }
            catch (Exception) { }
            return 9.14;
        }

        /// <summary>
        /// Настройка печати листа: А4 книжная, влезание в одну страницу по ширине.
        /// </summary>
        private static void SetupPrint(ExcelWorksheet sheet)
        {
            sheet.PrinterSettings.FitToPage = true;
            sheet.PrinterSettings.FitToWidth = 1;
            sheet.PrinterSettings.FitToHeight = 0;
            sheet.PrinterSettings.PaperSize = ePaperSize.A4;
            sheet.PrinterSettings.Orientation = eOrientation.Portrait;
        }

        /// <summary>
        /// Оставляет выделенным только первый лист книги.
        /// </summary>
        /// <param name="package">Книга, в которой нужно исправить выделение листов.</param>
        /// <remarks>
        /// Исправляет баг: скопированные листы сохраняют tabSelected из шаблона,
        /// а первый добавленный лист EPPlus выделяет сам — в файле оказывались
        /// выделенными два листа и печатались оба. Сеттер TabSelected=true
        /// снимает выделение с остальных листов (документация EPPlus).
        /// </remarks>
        public static void FixSheetSelection(ExcelPackage package)
        {
            foreach (var ws in package.Workbook.Worksheets)
                ws.View.SetTabSelected(false);

            if (package.Workbook.Worksheets.Count > 0)
            {
                package.Workbook.Worksheets[0].View.TabSelected = true;
                package.Workbook.View.ActiveTab = 0;
            }
        }
    }
}
