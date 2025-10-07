import logging
import re

import openpyxl
from openpyxl.utils import range_boundaries

logger = logging.getLogger(__name__)

DAYS_BY_ROW = {
    range(8, 22): "Понедельник",
    range(22, 36): "Вторник",
    range(36, 50): "Среда",
    range(50, 64): "Четверг",
    range(64, 78): "Пятница",
    range(78, 92): "Суббота",
}


class ExcelParserService:

    def __init__(self, excel_path: str):
        self.excel_path = excel_path
        self.schedule = []

    def __call__(self, *args, **kwargs):
        self._parsing_timetable()
        for item in self.schedule:
            print(item)

    def _parsing_timetable(self):
        logger.info("Parsing timetable from excel file")
        self._open_excel_file()
        self._parse_group()
        self._parse_time()
        return self._collect_data()

    def _collect_data(self):
        for row in range(8, self.sheet.max_row + 1):
            if row not in self.times:
                continue
            day = self._get_day_for_row(row)
            for group_name, info in self.groups_info.items():
                # Берем левый столбец группы
                col_to_check = info["cols"][0]
                subject_cell = self.sheet.cell(row=row, column=col_to_check)

                if subject_cell.value and str(subject_cell.value).strip():
                    # Определяем тип недели, подгруппу и повторяемость один раз для всей ячейки
                    if info["is_big"]:
                        week_type, subgroup, repeat = self._get_position_info_big_group(subject_cell, info["cols"])
                    else:
                        week_type, subgroup, repeat = self._get_position_info_small_group(subject_cell, info["cols"])

                    # Разделяем содержимое на строки, чтобы собрать предмет, учителя, кабинет
                    # lines = str(subject_cell.value).split('\n')
                    # line = ' '.join(lines.split()).split(" ")
                    line = self._clean_line(subject_cell.value)
                    subject, type_of_classes, teacher, audience = self._parsing_line(line)
                    # for line in lines:
                    #     parts = line.split()
                    try:
                        self.schedule.append({
                            "day": day, # str
                            "time": self.times[row], # str
                            "group": group_name,
                            # (
                            #  "Укажите номер подгруппы: 1 или 2 для разных занятий. "
                            #  "Для совместных укажите 3 (означает: для всей группы)."
                            # ),
                            "subgroup": subgroup,
                        #     TYPE_OF_WEEK_CHOICES = [
                        #     (NUMERATOR, "Числитель"),
                        #     (DENOMINATOR, "Знаменатель"),
                        # ]
                            "week_type": week_type,
                            # TYPE_OF_CLASSES_CHOICES = [
                            #     (LECTURE, "Лекция"),
                            #     (PRACTICE, "Практическое занятие"),
                            #     (LABORATORY, "Лабораторное занятие"),
                            # ]
                            "type_of_classes": type_of_classes,
                            "subject": subject,
                            "teacher": teacher,
                            # RULE_OF_REPEATS = [
                            #     (WITHOUT_REPETITION, "Без повторения"),
                            #     (EveryWeek, "Каждую неделю"),
                            #     (EveryTwoWeeks, "Каждые 2 недели"),
                            # ]
                            "repeat": repeat,
                            "audience": audience,
                        })
                    except Exception as e:
                        print(f"Ошибка при разборе строки '{line}' в колонке {col_to_check}, строка {row}: {e}")
        return self.schedule

    def _get_subject_name_and_type_of_classes(self, subject_data: str):
        subject_data = subject_data.split(".")
        type_of_classes = subject_data[0]
        subject_name = subject_data[1]
        return subject_name, type_of_classes

    def _get_teachers(self, teachers: list[str]):
        if len(teachers) == 2:
            return str(teachers[0] + teachers[1])
        elif len(teachers) > 2:
            return [f"{teachers[i]} {teachers[i+1]}" for i in range(0, len(teachers), 2)]
        # subject_data = ' '.join(subject_data.split()).split(" ")
        # teacher = subject_data[:-1]
        # if len(teacher) > 2:
        #     teacher = "несколько преподав"
        # audience = subject_data[-1]
        # return teacher, audience

    def _clean_line(self, cell: str):
        # Заменяем все пробелы (включая \n, \t) на один пробел и удаляем лишние
        cleaned = re.sub(r'\s+', ' ', cell.strip())

        # # Разделяем по пробелу, но учитываем, что "пр." и "История России" должны быть отдельно
        # parts = re.split(r' ', cleaned, maxsplit=3)  # Делим не более 3 раз
        #
        parts = cleaned.split()
        # # Если частей меньше 4, возможно, что-то пропущено (например, аудитория)
        # if len(parts) < 4:
        #     parts.extend([''] * (4 - len(parts)))  # Заполняем пустыми строками

        return parts

    def _parsing_line(self, line: list[str]):
        subject_name, type_of_classes = self._get_subject_name_and_type_of_classes(subject_data=line[0])
        audience = line[-1]
        del line[-1]
        del line[0]
        # teacher, audience = self._get_teacher_and_audience(subject_data=line[1])
        teachers = self._get_teachers(teachers=line)
        return subject_name, type_of_classes, teachers, audience

    def _detected_page_in_excel(self):
        """Возвращает количество листов в Excel-файле"""
        return len(self.excel_file.sheetnames)

    def _get_day_for_row(self, row):
        """Метод по строчке определяет день недели предмета."""
        for rows_range, day_name in DAYS_BY_ROW.items():
            if row in rows_range:
                return day_name
        return None

    def _parse_time(self):
        logger.info("Выполняется сбор данных времени")
        times = {}
        try:
            for row in range(8, self.sheet.max_row + 1, 2):
                cell = self.sheet[f"B{row}"]
                if cell.value and cell.value.strip():
                    times[row] = cell.value.strip()  # верхняя строка времени
                    times[row + 1] = cell.value.strip()  # нижняя строка времени
        except Exception as e:
            print(f"Ошибка при считывании времени: {e}")
            raise
        self.times = times

    def _open_excel_file(self):
        logger.info("Opening Excel file.")
        self.excel_file = openpyxl.load_workbook(self.excel_path)
        self.sheet = self.excel_file.active
        self.page = self._detected_page_in_excel()
        self.merged_cells = self.sheet.merged_cells.ranges

    def _parse_group(self):
        logger.info("Выполняется подcчет кол-ва групп на странице")
        groups_info = {}

        try:
            col = 3
            row = 7

            merged_map = {}
            for m_range in self.merged_cells:
                min_col, min_row, max_col, max_row = m_range.bounds
                if min_row == row and max_row == row:  # только строка с группами
                    merged_map[min_col] = max_col

            while col <= self.sheet.max_column:
                cell = self.sheet.cell(row=row, column=col)

                if cell.value:
                    group_name = str(cell.value).split()[-1]

                    if col in merged_map:
                        # Группа объединена на 2 столбца — значит 2 подгруппы
                        groups_info[group_name] = {
                            "cols": list(range(col, merged_map[col] + 1)),
                            "is_big": True,
                        }
                        col = merged_map[col] + 1
                    else:
                        # Группа в одном столбце
                        groups_info[group_name] = {
                            "cols": [col],
                            "is_big": False,
                        }
                        col += 1
                else:
                    col += 1
            logger.info("Группы посчитаны")
            self.groups_info = groups_info
        except Exception as e:
            print(f"Ошибка при считывании групп: {e}")
            raise

    def _get_position_info_small_group(self, cell, group_cols):
        """
        Определяет тип недели, подгруппу и повторяемость для группы с 1 подгруппой.
        group_cols — список из одного столбца.
        """
        merged_ranges = [
            m for m in cell.parent.merged_cells.ranges if cell.coordinate in m
        ]

        # Если объединено на 2 строки — значит каждую неделю
        if merged_ranges:
            min_col, min_row, max_col, max_row = range_boundaries(merged_ranges[0].coord)
            merged_height = max_row - min_row + 1
            if merged_height >= 2:
                return "каждую неделю", 1, "каждую неделю"

        # Если не объединено — значит раз в 2 недели
        # Определяем верхняя или нижняя строка пары
        is_top_row = (cell.row % 2 != 0)  # пример: 9 → True (числитель), 10 → False (знаменатель)
        if is_top_row:
            return "числитель", 1, "раз в 2 недели"
        return "знаменатель", 1, "раз в 2 недели"

    def _get_position_info_big_group(self, cell, group_cols):
        """
        Определяет тип недели, подгруппу и повторяемость для группы с 2 подгруппами.
        group_cols — список из двух столбцов.
        """
        merged_ranges = [
            m for m in cell.parent.merged_cells.ranges if cell.coordinate in m
        ]

        is_top_row = (cell.row % 2 != 0)  # числитель или знаменатель
        is_left_col = (cell.column == group_cols[0])

        # Определяем "номер" позиции (1-4)
        if is_top_row and is_left_col:
            cell_num = 1
        elif is_top_row and not is_left_col:
            cell_num = 2
        elif not is_top_row and is_left_col:
            cell_num = 3
        else:
            cell_num = 4

        if merged_ranges:
            min_col, min_row, max_col, max_row = range_boundaries(merged_ranges[0].coord)
            merged_width = max_col - min_col + 1
            merged_height = max_row - min_row + 1

            # Объединено на ширину всей группы и высоту 1 строки — раз в 2 недели
            if merged_width == len(group_cols) and merged_height == 1:
                if cell_num in (1, 2):
                    return "числитель", 3, "раз в 2 недели"
                return "знаменатель", 3, "раз в 2 недели"

            # Объединено на ширину всей группы и высоту 2 строки — каждую неделю
            if merged_width == len(group_cols) and merged_height == 2:
                return "автоматически", 3, "каждую неделю"

        # Если нет объединений
        if cell_num == 1:
            return "числитель", 1, "раз в 2 недели"
        if cell_num == 2:
            return "числитель", 2, "раз в 2 недели"
        if cell_num == 3:
            return "знаменатель", 1, "раз в 2 недели"
        if cell_num == 4:
            return "знаменатель", 2, "раз в 2 недели"


# пр.Основы формирования личности Слепокуров А.А. 46
# Основы формирования личности Слепокуров А.А.