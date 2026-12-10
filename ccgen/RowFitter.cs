namespace ccgen
{
    /// <summary>
    /// Расчёт влезания контрольной карты на страницу А4.
    /// </summary>
    /// <remarks>
    /// Эвристика: точный масштаб вычисляет сам Excel при печати, здесь
    /// используется оценка высоты строк и ширины колонок с запасом
    /// <see cref="SafetyMargin"/> в сторону уменьшения запасных строк.
    /// Масштабирование по ширине (FitToWidth): если контент шире страницы, Excel равномерно
    /// ужимает всё, и на страницу по высоте помещается больше строк —
    /// это учитывается через масштабный коэффициент.
    /// </remarks>
    public static class RowFitter
    {
        /// <summary>
        /// Запас при оценке влезания: оценка высоты умножается на этот коэффициент.
        /// При неуверенности лучше выдать меньше запасных строк, чем лишнюю страницу.
        /// </summary>
        public const double SafetyMargin = 1.05;

        /// <summary>
        /// Высота строки по умолчанию в шаблоне, пункты (sheetFormatPr defaultRowHeight).
        /// </summary>
        public const double DefaultRowHeightPt = 14.5;

        /// <summary>
        /// Полезная высота страницы А4 книжной ориентации с полями шаблона
        /// (0.75 дюйма сверху и снизу): 841.89 пункта минус 108 пунктов полей.
        /// Колонтитулы (0.3 дюйма) умещаются внутри полей.
        /// </summary>
        public const double PrintableHeightPt = 733.89;

        /// <summary>
        /// Полезная ширина страницы А4 с полями шаблона (0.25 дюйма слева и справа):
        /// 595.3 пункта минус 36 пунктов полей.
        /// </summary>
        public const double PrintableWidthPt = 559.3;

        /// <summary>
        /// Приблизительная ширина одной символьной единицы колонки Excel
        /// в пунктах (7px при 96dpi) плюс паддинг ячейки.
        /// </summary>
        public const double CharUnitPt = 6.5;

        /// <summary>
        /// Максимальное число запасных пустых строк после списка студентов.
        /// </summary>
        public const int MaxSpareRows = 3;

        /// <summary>
        /// Вычисляет число запасных строк по правилу: студенты + до 3 запасных,
        /// не увеличивающих минимальное число страниц.
        /// </summary>
        /// <param name="studentCount">Число студентов в группе.</param>
        /// <param name="fixedHeightPt">Суммарная высота строк вне зоны студентов
        /// (шапка, строка тегов учитывается как первая строка студентов), пункты.</param>
        /// <param name="studentRowHeightPt">Высота одной строки студента, пункты.</param>
        /// <param name="contentWidthUnits">Суммарная ширина колонок в символьных единицах Excel.</param>
        /// <returns>Число запасных строк от 0 до <see cref="MaxSpareRows"/>.</returns>
        public static int ComputeSpareRows(int studentCount, double fixedHeightPt, double studentRowHeightPt, double contentWidthUnits)
        {
            int minPages = MinPages(studentCount, fixedHeightPt, studentRowHeightPt, contentWidthUnits);
            for (int spare = MaxSpareRows; spare >= 0; --spare)
            {
                if (FitsInPages(studentCount + spare, minPages, fixedHeightPt, studentRowHeightPt, contentWidthUnits))
                    return spare;
            }
            return 0;
        }

        /// <summary>
        /// Минимальное число страниц, на которое помещается список из studentCount студентов.
        /// </summary>
        /// <param name="studentCount">Число студентов в группе.</param>
        /// <param name="fixedHeightPt">Суммарная высота строк вне зоны студентов, пункты.</param>
        /// <param name="studentRowHeightPt">Высота одной строки студента, пункты.</param>
        /// <param name="contentWidthUnits">Суммарная ширина колонок в символьных единицах Excel.</param>
        /// <returns>Минимальное число страниц.</returns>
        public static int MinPages(int studentCount, double fixedHeightPt, double studentRowHeightPt, double contentWidthUnits)
        {
            for (int pages = 1; pages < 100; ++pages)
            {
                if (FitsInPages(studentCount, pages, fixedHeightPt, studentRowHeightPt, contentWidthUnits))
                    return pages;
            }
            return 100;
        }

        /// <summary>
        /// Проверяет, помещается ли контент с rowCount строками студентов в pages страниц.
        /// </summary>
        /// <remarks>
        /// Масштаб по ширине: Excel при FitToWidth=1 ужимает контент до ширины
        /// страницы; тот же коэффициент уменьшает высоты, поэтому эффективная
        /// высота страницы в единицах контента равна printableHeight / scale.
        /// </remarks>
        /// <param name="rowCount">Число строк зоны студентов.</param>
        /// <param name="pages">Число страниц, на которые должен поместиться контент.</param>
        /// <param name="fixedHeightPt">Суммарная высота строк вне зоны студентов, пункты.</param>
        /// <param name="studentRowHeightPt">Высота одной строки студента, пункты.</param>
        /// <param name="contentWidthUnits">Суммарная ширина колонок в символьных единицах Excel.</param>
        /// <returns>Признак того, что контент помещается на заданное число страниц.</returns>
        public static bool FitsInPages(int rowCount, int pages, double fixedHeightPt, double studentRowHeightPt, double contentWidthUnits)
        {
            double contentWidthPt = contentWidthUnits * CharUnitPt;
            double scale = Math.Min(1.0, PrintableWidthPt / contentWidthPt);
            double effectivePageHeight = PrintableHeightPt / scale;
            double contentHeight = (fixedHeightPt + rowCount * studentRowHeightPt) * SafetyMargin;
            return contentHeight <= effectivePageHeight * pages;
        }
    }
}
