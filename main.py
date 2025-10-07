import re

import openpyxl
from openpyxl.utils import range_boundaries

file_path = 'timetable_test.xlsx'

try:
    print("Загрузка Excel файла...")
    wb = openpyxl.load_workbook(file_path)
    sheet = wb.active
    print("Файл успешно загружен.")
except Exception as e:
    print(f"Ошибка при загрузке файла: {e}")
    raise

DAYS_BY_ROW = {
    range(8, 22): "Понедельник",
    range(22, 36): "Вторник",
    range(36, 50): "Среда",
    range(50, 64): "Четверг",
    range(64, 78): "Пятница",
    range(78, 92): "Суббота",
}

def get_day_for_row(row):
    for rows_range, day_name in DAYS_BY_ROW.items():
        if row in rows_range:
            return day_name
    return None

# Получаем дни недели
# days = {}
# try:
#     print("Считываем дни недели...")
#     for row in range(8, sheet.max_row + 1):
#         cell = sheet[f'A{row}']
#         if cell.value and cell.value.strip():
#             days[row] = cell.value.strip()
#     print(f"Дни недели считаны: {days}")
# except Exception as e:
#     print(f"Ошибка при считывании дней недели: {e}")
#     raise

# Получаем пары времени
times = {}
try:
    print("Считываем пары времени...")
    for row in range(8, sheet.max_row + 1, 2):
        cell = sheet[f'B{row}']
        if cell.value and cell.value.strip():
            times[row] = cell.value.strip()  # верхняя строка времени
            times[row + 1] = cell.value.strip()  # нижняя строка времени
    print(f"Пары времени считаны: {list(times.items())}")
except Exception as e:
    print(f"Ошибка при считывании времени: {e}")
    raise

# Получаем группы
from openpyxl.utils import get_column_letter

groups_info = {}

try:
    print("Считываем группы...")
    col = 3  # C — это 3-й столбец
    row = 7

    merged_map = {}
    for m_range in sheet.merged_cells.ranges:
        min_col, min_row, max_col, max_row = m_range.bounds
        if min_row == row and max_row == row:  # только строка с группами
            merged_map[min_col] = max_col

    while col <= sheet.max_column:
        cell = sheet.cell(row=row, column=col)

        if cell.value:
            group_name = str(cell.value).split()[-1]

            if col in merged_map:
                # Группа объединена на 2 столбца — значит 2 подгруппы
                groups_info[group_name] = {
                    "cols": list(range(col, merged_map[col] + 1)),
                    "is_big": True
                }
                col = merged_map[col] + 1
            else:
                # Группа в одном столбце
                groups_info[group_name] = {
                    "cols": [col],
                    "is_big": False
                }
                col += 1
        else:
            col += 1

    print(f"Группы считаны: {groups_info}")

except Exception as e:
    print(f"Ошибка при считывании групп: {e}")
    raise


def get_position_info_small_group(cell, group_cols):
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
    else:
        return "знаменатель", 1, "раз в 2 недели"


def get_position_info_big_group(cell, group_cols):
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
            else:
                return "знаменатель", 3, "раз в 2 недели"

        # Объединено на ширину всей группы и высоту 2 строки — каждую неделю
        if merged_width == len(group_cols) and merged_height == 2:
            return "автоматически", 3, "каждую неделю"

    # Если нет объединений
    if cell_num == 1:
        return "числитель", 1, "раз в 2 недели"
    elif cell_num == 2:
        return "числитель", 2, "раз в 2 недели"
    elif cell_num == 3:
        return "знаменатель", 1, "раз в 2 недели"
    elif cell_num == 4:
        return "знаменатель", 2, "раз в 2 недели"


def get_subject_name_and_type_of_classes(subject_data: str):
    subject_data = subject_data.split(".")
    type_of_classes = subject_data[0]
    subject_name = subject_data[1]
    return subject_name, type_of_classes


def get_teacher_and_audience(subject_data: str):
    subject_data = ' '.join(subject_data.split()).split(" ")
    teacher = subject_data[:-1]
    if len(teacher) > 2:
        teacher = "несколько преподав"
    audience = subject_data[-1]
    return teacher, audience


def parsing_line(line: list[str]):
    subject_name, type_of_classes = get_subject_name_and_type_of_classes(subject_data=line[0])
    teacher, audience = get_teacher_and_audience(subject_data=line[1])
    return subject_name, type_of_classes, teacher, audience


def clean_line(cell: str):
    # Заменяем все пробелы (включая \n, \t) на один пробел и удаляем лишние
    cleaned = re.sub(r'\s+', ' ', cell.strip())

    # Разделяем по пробелу, но учитываем, что "пр." и "История России" должны быть отдельно
    parts = re.split(r' ', cleaned, maxsplit=3)  # Делим не более 3 раз

    # Если частей меньше 4, возможно, что-то пропущено (например, аудитория)
    if len(parts) < 4:
        parts.extend([''] * (4 - len(parts)))  # Заполняем пустыми строками

    return parts


def get_position_info(cell, group_cols):
    """
    Определяет тип недели, подгруппу и повторяемость.
    Работает для больших (2 подгруппы) и маленьких (1 подгруппа) групп.
    """
    merged_ranges = [
        m for m in cell.parent.merged_cells.ranges if cell.coordinate in m
    ]

    group_cols_sorted = sorted(group_cols)
    group_width = len(group_cols_sorted)

    # Проверка: верхняя или нижняя строка пары
    is_top_row = ((cell.row - group_cols_sorted[0]) % 2 == 0)  # тут cell.row, не col
    is_left_col = (cell.column == group_cols_sorted[0])

    # ===== Маленькая группа =====
    if group_width == 1:
        if merged_ranges:
            min_col, min_row, max_col, max_row = range_boundaries(merged_ranges[0].coord)
            merged_height = max_row - min_row + 1
            # Если объединено на 2 строки — значит "каждую неделю"
            if merged_height >= 2:
                return "каждую неделю", 1, "каждую неделю"

        # Если не объединено — значит "раз в 2 недели"
        if is_top_row:
            return "числитель", 1, "раз в 2 недели"
        else:
            return "знаменатель", 1, "раз в 2 недели"

    # ===== Большая группа (2 подгруппы) =====
    # Определяем номер ячейки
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

        # Если объединено на ширину всей группы и высоту 1 строки
        if merged_width == group_width and merged_height == 1:
            if cell_num in (1, 2):
                return "числитель", 3, "раз в 2 недели"
            elif cell_num in (3, 4):
                return "знаменатель", 3, "раз в 2 недели"

        # Если объединено на ширину всей группы и высоту 2 строки
        if merged_width == group_width and merged_height == 2:
            return "автоматически", 3, "каждую неделю"

    # Если нет объединений
    if cell_num == 1:
        return "числитель", 1, "раз в 2 недели"
    elif cell_num == 2:
        return "числитель", 2, "раз в 2 недели"
    elif cell_num == 3:
        return "знаменатель", 1, "раз в 2 недели"
    elif cell_num == 4:
        return "знаменатель", 2, "раз в 2 недели"


# Работает!!!
# def get_position_info(cell, group_cols):
#     """
#     Определяет номер клетки (1-4), тип недели, подгруппу и повторяемость.
#     """
#     merged_ranges = [
#         m for m in cell.parent.merged_cells.ranges if cell.coordinate in m
#     ]
#     group_cols_sorted = sorted(group_cols)
#
#     # Определяем, верхняя или нижняя строка пары
#     is_top_row = (cell.row % 2 == 0)  # можно адаптировать под твои реальные ряды
#     is_left_col = (cell.column == group_cols_sorted[0])
#
#     # Определяем номер клетки
#     if is_top_row and is_left_col:
#         cell_num = 1
#     elif is_top_row and not is_left_col:
#         cell_num = 2
#     elif not is_top_row and is_left_col:
#         cell_num = 3
#     else:
#         cell_num = 4
#
#     # Если объединена
#     if merged_ranges:
#         min_col, min_row, max_col, max_row = range_boundaries(merged_ranges[0].coord)
#         merged_width = max_col - min_col + 1
#         merged_height = max_row - min_row + 1
#
#         # 1+2 или 3+4 (по строке)
#         if merged_width == 2 and merged_height == 1:
#             if cell_num in (1, 2):
#                 return "числитель", 3, "раз в 2 недели"
#             elif cell_num in (3, 4):
#                 return "знаменатель", 3, "раз в 2 недели"
#
#         # 1+4 (по диагонали или весь блок)
#         if merged_width == 2 and merged_height == 2:
#             return "автоматически", 3, "каждую неделю"
#
#     # Если не объединена — обычный случай
#     if cell_num == 1:
#         return "числитель", 1, "раз в 2 недели"
#     elif cell_num == 2:
#         return "числитель", 2, "раз в 2 недели"
#     elif cell_num == 3:
#         return "знаменатель", 1, "раз в 2 недели"
#     elif cell_num == 4:
#         return "знаменатель", 2, "раз в 2 недели"


# Список для результата
schedule = []

try:
    print("Парсинг расписания...")
    for row in range(8, sheet.max_row + 1):
        if row not in times:
            continue

        # Определяем день недели
        # day_rows = [r for r in sorted(days.keys()) if r <= row]
        # day = days[day_rows[-1]] if day_rows else None
        day = get_day_for_row(row)

        for group_name, info in groups_info.items():
            # Берем левый столбец группы
            col_to_check = info["cols"][0]
            subject_cell = sheet.cell(row=row, column=col_to_check)

            if subject_cell.value and str(subject_cell.value).strip():
                # Определяем тип недели, подгруппу и повторяемость один раз для всей ячейки
                if info["is_big"]:
                    week_type, subgroup, repeat = get_position_info_big_group(subject_cell, info["cols"])
                else:
                    week_type, subgroup, repeat = get_position_info_small_group(subject_cell, info["cols"])

                # Разделяем содержимое на строки, чтобы собрать предмет, учителя, кабинет
                # lines = str(subject_cell.value).split('\n')
                # line = ' '.join(lines.split()).split(" ")
                lines = clean_line(subject_cell.value)
                subject, type_of_classes, teacher, audience = parsing_line(lines)
                # for line in lines:
                #     parts = line.split()
                try:
                    schedule.append({
                        "day": day,
                        "time": times[row],
                        "group": group_name,
                        "subgroup": subgroup,
                        "week_type": week_type,
                        "type_of_classes": type_of_classes,
                        "subject": subject,
                        "teacher": teacher,
                        "repeat": repeat,
                        "audience": audience,
                    })
                except Exception as e:
                    print(f"Ошибка при разборе строки '{lines}' в колонке {col_to_check}, строка {row}: {e}")
    print(f"Парсинг завершён. Найдено записей: {len(schedule)}")
except Exception as e:
    print(f"Ошибка при парсинге расписания: {e}")
    raise

# Проверка результата
for item in schedule:
    print(item)
