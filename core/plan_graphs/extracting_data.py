import pandas as pd
from pathlib import Path
from typing import Union, Optional, List, Tuple
import openpyxl
from typing import Union, Optional
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.cell_range import CellRange

def universal_multiheader_extractor(
        filepath: Union[str, Path],
        sheet_name: Union[str, int] = 0,
        header_rows_count: int = 4,
        # Количество строк, занимаемых всей шапкой (все уровни: основной, подзаголовки 1, 2 и т.д.)
        data_start_offset: int = 0,  # Дополнительный сдвиг после шапки (если есть пустые строки перед данными)
        footer_rows_count: int = 0,  # Количество строк в подвале, которые нужно пропустить (с конца таблицы)
        usecols: Optional[Union[str, List[int], str]] = None,  # Столбцы для чтения: "B:H", [1,2,3] или None (все)
        engine: str = "openpyxl",  # Движок чтения: openpyxl для .xlsx (рекомендуется)
        dtype: Optional[dict] = None,  # Типы данных для колонок (если нужно принудительно задать)
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Универсальная функция для чтения Excel с многоуровневой шапкой и пропуском верхних/нижних строк.
    - Обрабатывает объединённые ячейки в шапке путём сбора значений по столбцам (сверху вниз).
    - Формирует составные имена колонок из всех уровней (например: "Расписание → Сентябрь → Пн").
    - Пропускает заданное количество строк в шапке и подвале.
    - Возвращает чистые данные + шапку для отладки.
    - Оставляет место для твоей кастомной функции обработки (your_custom_data_processor).

    Параметры:
        filepath            - Путь к файлу Excel.
        sheet_name          - Имя или номер листа.
        header_rows_count   - Сколько строк занимает шапка (включая все подзаголовки).
        data_start_offset   - Пустые строки после шапки перед данными.
        footer_rows_count   - Строки в конце, которые не нужны (итоги, подписи и т.д.).
        usecols             - Ограничение столбцов.
        engine              - Движок pandas для чтения.
        dtype               - Словарь типов {col_name: type} — если нужно.

    Возвращает:
        (clean_data_df, header_df) — данные с нормальными колонками + исходная шапка.
    """
    # Шаг 1: Читаем весь лист без автоматического парсинга заголовков
    # Это позволяет вручную обработать многоуровневую структуру
    raw_df = pd.read_excel(
        filepath,
        sheet_name=sheet_name,
        header=None,  # Не угадываем заголовки автоматически
        usecols=usecols,
        engine=engine,
        dtype=str if dtype is None else dtype,  # По умолчанию всё как строки — проще чистить
    )

    # Заменяем NaN на пустые строки (важно для объединённых ячеек — они читаются как NaN)
    raw_df = raw_df.fillna("")

    # Шаг 2: Определяем границы шапки, данных и подвала
    # Полная длина таблицы
    total_rows = raw_df.shape[0]

    # Начало данных: после шапки + offset
    data_start_row = header_rows_count + data_start_offset

    # Конец данных: до подвала (если footer > 0, отрезаем последние строки)
    data_end_row = total_rows - footer_rows_count if footer_rows_count > 0 else total_rows

    # Извлекаем части
    header_df = raw_df.iloc[0:header_rows_count].copy()  # Только шапка (для формирования колонок)
    data_df = raw_df.iloc[data_start_row:data_end_row].copy()  # Только данные

    # Шаг 3: Универсальное разбиение шапки на уровни и формирование имён колонок
    # Для каждого столбца собираем все непустые значения из шапки (сверху вниз)
    columns = []
    for col_idx in range(header_df.shape[1]):
        # Получаем значения по столбцу в шапке, убираем пробелы и пустоты
        level_values = header_df.iloc[:, col_idx].str.strip()
        level_values = level_values[level_values != ""]  # Только непустые

        if level_values.empty:
            col_name = f"unnamed_col_{col_idx:02d}"  # Если столбец пустой в шапке
        else:
            # Убираем дубликаты уровней (если значение повторяется на уровнях)
            unique_levels = []
            prev_val = None
            for val in level_values:
                if val != prev_val:
                    unique_levels.append(val)
                prev_val = val

            # Склеиваем уровни через " → " (можно изменить на "_", "/" или " ")
            col_name = " → ".join(unique_levels)

            # Дополнительная нормализация: убираем переносы строк, лишние пробелы
            col_name = col_name.replace("\n", " ").replace("  ", " ").strip()

        columns.append(col_name)

    # Шаг 4: Присваиваем имена колонок данным
    data_df.columns = columns

    # Шаг 5: Убираем полностью пустые строки в данных (если они попали)
    data_df = data_df.dropna(how="all").reset_index(drop=True)

    # Шаг 6: Место для твоей кастомной функции обработки данных
    # Здесь ты можешь вставить логику: очистка, переименование колонок, типизация, фильтры и т.д.
    # ↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓↓
    data_df = your_custom_data_processor(data_df)  # ← Напиши эту функцию ниже!
    # ↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑

    # Шаг 7: Возвращаем очищенные данные и шапку (шапку можно использовать для отладки)
    return data_df, header_df


def your_custom_data_processor(df: pd.DataFrame) -> pd.DataFrame:
    """
    Твоя функция для кастомной обработки данных после чтения.
    Здесь можно:
    - Переименовать колонки (например, на snake_case)
    - Привести типы (str → int/float/datetime)
    - Удалить/фильтровать строки/столбцы
    - Обработать специфические значения (NaN, ошибки, даты)
    - Добавить вычисляемые колонки
    - И т.д.

    Пример реализации (расскомментируй и доработай под себя):
    """
    # Пример: Нормализация имён колонок (lower, replace spaces with _, etc.)
    df.columns = [
        col.lower().replace(" → ", "_").replace(" ", "_").replace("-", "_")
        for col in df.columns
    ]

    # Пример: Приведение типов (если знаешь структуру)
    # df['date'] = pd.to_datetime(df['date'], errors='coerce')
    # df['qty'] = pd.to_numeric(df['qty'], errors='coerce')
    # df['price'] = pd.to_numeric(df['price'], errors='coerce')

    # Пример: Удаление строк с определёнными значениями
    # df = df[~df['comment'].str.contains("удалить", na=False)]

    # Пример: Заполнение NaN
    # df = df.fillna({"status": "unknown", "value": 0})

    # Пример: Добавление колонки
    # df['total'] = df['qty'] * df['price']

    # Возвращаем обработанный датафрейм
    return df


from openpyxl.utils import range_boundaries
from openpyxl.worksheet.cell_range import CellRange


def crop_excel_rows(
        input_path: Union[str, Path],
        output_path: Union[str, Path],
        start_row: int = 1,
        end_row: Optional[int] = None,
        sheet_name: Union[str, int] = 0,
        create_new_file: bool = True,
        keep_only_this_sheet: bool = True,   # ← НОВЫЙ ПАРАМЕТР
) -> None:

    input_path = Path(input_path)
    if not input_path.is_file():
        raise FileNotFoundError(f"Файл не найден: {input_path}")

    if output_path is None:
        output_path = input_path.with_stem(input_path.stem + "_cropped")

    output_path = Path(output_path)

    wb = openpyxl.load_workbook(input_path, data_only=True)

    # ─────────────────────────────
    # Выбор листа
    # ─────────────────────────────
    if isinstance(sheet_name, int):
        ws = wb.worksheets[sheet_name]
    else:
        ws = wb[sheet_name]

    if end_row is None:
        end_row = ws.max_row

    if start_row < 1:
        start_row = 1
    if end_row < start_row:
        raise ValueError("end_row должен быть >= start_row")

    print(f"Обрабатываем лист: {ws.title}")
    print(f"Оставляем строки: {start_row} – {end_row}")

    # ─────────────────────────────
    # 1. Сохраняем merged ranges
    # ─────────────────────────────
    original_merges = list(ws.merged_cells.ranges)
    ws.merged_cells.ranges = []

    # ─────────────────────────────
    # 2. Удаляем строки
    # ─────────────────────────────
    if start_row > 1:
        ws.delete_rows(1, start_row - 1)

    rows_kept = end_row - start_row + 1
    if ws.max_row > rows_kept:
        ws.delete_rows(rows_kept + 1, ws.max_row - rows_kept)

    # ─────────────────────────────
    # 3. Восстанавливаем merged ranges
    # ─────────────────────────────
    new_merges = []

    for merge_range in original_merges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merge_range))

        if max_row < start_row or min_row > end_row:
            continue

        new_min_row = max(min_row, start_row) - start_row + 1
        new_max_row = min(max_row, end_row) - start_row + 1

        if new_min_row <= new_max_row:
            new_range = CellRange(
                min_col=min_col,
                min_row=new_min_row,
                max_col=max_col,
                max_row=new_max_row
            )
            new_merges.append(new_range)

    for merge in new_merges:
        ws.merge_cells(str(merge))

    # ─────────────────────────────
    # 4. Удаляем остальные листы
    # ─────────────────────────────
    if keep_only_this_sheet:
        sheets_to_remove = [sheet for sheet in wb.sheetnames if sheet != ws.title]
        for sheet in sheets_to_remove:
            del wb[sheet]

    # Активным делаем текущий лист
    wb.active = 0

    # ─────────────────────────────
    # 5. Сохраняем файл
    # ─────────────────────────────
    wb.save(output_path)

    print(f"Сохранено: {output_path}")
    print(f"Листов в файле: {len(wb.sheetnames)}")
    print(f"Размер: {ws.max_row} строк, {ws.max_column} столбцов")

# ────────────────────────────────────────────────
#  Примеры использования
# ───────────────────────────────────────────────


if __name__ == "__main__":
    # ┌───────────────────────────────────────────────────────────────┐
    # │          Настройки — меняй здесь под текущий файл            │
    # └───────────────────────────────────────────────────────────────┘
    ORIGINAL_FILE = Path(r"C:\Users\Artsiom\PycharmProjects\Сonverter\core\input_data\Расписание 2023-2024.xlsx")
    SHEET = "ОСЕНЬ"

    # Нужно ли сначала обрезать файл?
    DO_CROP = True

    # Если обрезаем — какие строки оставляем (нумерация Excel: 1,2,3...)
    CROP_START_ROW = 13      # ← подбери под свой файл
    CROP_END_ROW   = 55    # ← подбери, или None = до конца листа

    # Куда сохранить обрезанную версию
    CROPPED_FILE = Path(r"C:\Users\Artsiom\PycharmProjects\Сonverter\core\plan_graphs\excel_files\cropped_version.xlsx")

    # Параметры парсера
    PARSER_PARAMS = dict(
        filepath=None,           # будет подставлено ниже
        sheet_name="ОСЕНЬ",
        header_rows_count=3,     # ← подбери точно
        data_start_offset=0,
        footer_rows_count=0,
        usecols="A:Q",
        dtype=None,
    )

    # ┌───────────────────────────────────────────────────────────────┐
    # │                     Логика выполнения                         │
    # └───────────────────────────────────────────────────────────────┘

    working_file = ORIGINAL_FILE

    if DO_CROP:
        print("\n" + "═" * 70)
        print("  1. Обрезаем файл...")
        print("═" * 70)

        crop_excel_rows(
            input_path=ORIGINAL_FILE,
            output_path=CROPPED_FILE,
            start_row=CROP_START_ROW,
            end_row=CROP_END_ROW,
            sheet_name=SHEET,
            create_new_file=True,
        )

        working_file = CROPPED_FILE
        print(f"\nОбрезанный файл готов: {working_file}")

        # Даём возможность посмотреть файл вручную
        print("\nМожно открыть файл и проверить границы данных.")
        print("Нажмите Enter, чтобы продолжить парсинг (или Ctrl+C для остановки)")
        input()

    else:
        print("Обрезка пропущена → работаем с исходным файлом")

    # ─── Запускаем основной парсер ──────────────────────────────────────
    print("\n" + "═" * 70)
    print("  2. Запускаем парсер многоуровневой шапки")
    print("═" * 70)

    PARSER_PARAMS["filepath"] = working_file

    try:
        clean_df, header_df = universal_multiheader_extractor(**PARSER_PARAMS)

        print("\nПервые 6 строк результата:")
        print(clean_df.head(6))

        print("\nКолонки после обработки:")
        print(clean_df.columns.tolist())

        print("\nРазмер таблицы:", clean_df.shape)

        # Если хочешь — можно сразу сохранить результат
        # clean_df.to_excel("result_clean.xlsx", index=False)

        # Для отладки шапки
        # print("\nШапка (как pandas её прочитал):")
        # print(header_df)

    except Exception as e:
        print("\nОшибка при парсинге:")
        print(e)
        raise

    print("\nГотово.")