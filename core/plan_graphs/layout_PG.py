import os
import xlsxwriter


def create_plan_graphics():
    folder = "excel_files"
    os.makedirs(folder, exist_ok=True)

    filepath = os.path.join(folder, "План_графики_макет.xlsx")
    workbook = xlsxwriter.Workbook(filepath)
    worksheet = workbook.add_worksheet("План")

    disciplines = [
        'Тактическая подготовка, раздел "Тактическая подготовка"',
        'Тактическая подготовка, раздел "Военная топография"',
        'Тактическая подготовка, раздел "Инженерная подготовка"',
        'Тактическая подготовка, раздел "РХБ защита"',
        'Тактическая подготовка, раздел "Подготовка по связи"',
        'Тактическая подготовка, раздел "Военно-медицинская подготовка"',
        'Тактика ЗРВ ВВС и войск ПВО',
        'Тактика войсковой ПВО',
        'Военно-техническая подготовка',
        'Военно-специальная подготовка',
        'Строевая подготовка',
        'Общевоинские уставы ВС РБ',
        'Огневая подготовка',
        'Идеологическая подготовка',
        'Техническая подготовка',
        'Специальная подготовка'
    ]

    date_cols = 30
    rows_per_disc = 12
    header_rows = 3
    start_date_col = 6

    last_col = start_date_col + date_cols - 1

    # ---------- ФОРМАТЫ ----------
    header_fmt = workbook.add_format({
        'bold': True,
        'align': 'center',
        'valign': 'vcenter',
        'text_wrap': True,
        'border': 1
    })

    cell_fmt = workbook.add_format({
        'border': 1
    })

    left_fmt = workbook.add_format({
        'border': 1,
        'text_wrap': True,
        'valign': 'vcenter'
    })

    thick_bottom_fmt = workbook.add_format({
        'border': 1,
        'bottom': 2
    })

    # ---------- ШИРИНЫ ----------
    worksheet.set_column(0, 0, 45)
    worksheet.set_column(1, 1, 20)
    worksheet.set_column(2, 5, 16)
    worksheet.set_column(start_date_col, last_col, 4)

    # ---------- ШАПКА ----------
    worksheet.merge_range(0, 0, 2, 0,
                          "Наименование учебной дисциплины",
                          header_fmt)

    worksheet.merge_range(0, 1, 2, 1,
                          "Номер учебной группы",
                          header_fmt)

    worksheet.merge_range(0, 2, 0, 5,
                          "Количество аудиторных часов",
                          header_fmt)

    worksheet.write(1, 2, "Всего", header_fmt)
    worksheet.write(1, 3, "1 семестр", header_fmt)
    worksheet.write(1, 4, "2 семестр", header_fmt)
    worksheet.write(1, 5, "Итоговая практика", header_fmt)

    # Верхняя группировка семестров
    worksheet.merge_range(0, start_date_col, 0,
                          start_date_col + 14,
                          "1 семестр", header_fmt)

    worksheet.merge_range(0, start_date_col + 15, 0,
                          start_date_col + 24,
                          "2 семестр", header_fmt)

    worksheet.merge_range(0, start_date_col + 25, 0,
                          last_col,
                          "Итоговая практика", header_fmt)

    # Месяцы
    months = ['Сентябрь', 'Октябрь', 'Ноябрь',
              'Февраль', 'Март', 'Апрель',
              'Май', 'Июль']
    spans = [5, 5, 5, 3, 3, 3, 3, 3]

    col = start_date_col
    for month, span in zip(months, spans):
        worksheet.merge_range(1, col, 1, col + span - 1,
                              month, header_fmt)
        col += span

    # Номера дней
    for i in range(date_cols):
        worksheet.write(2, start_date_col + i,
                        str(i + 1), header_fmt)

    worksheet.set_row(0, 40)
    worksheet.set_row(1, 30)
    worksheet.set_row(2, 18)

    # ---------- ОСНОВНЫЕ БЛОКИ ----------
    current_row = header_rows

    for name in disciplines:
        start = current_row
        end = start + rows_per_disc - 1

        worksheet.merge_range(start, 0, end, 0,
                              name, left_fmt)

        worksheet.merge_range(start, 1, end, 1,
                              "", left_fmt)

        for r in range(start, end + 1):
            worksheet.set_row(r, 20)
            for c in range(2, last_col + 1):
                worksheet.write(r, c, "", cell_fmt)

        # толстая нижняя граница блока
        for c in range(0, last_col + 1):
            worksheet.write(end, c, "",
                            thick_bottom_fmt)

        current_row += rows_per_disc

    worksheet.freeze_panes(header_rows, 0)

    workbook.close()
    return filepath


if __name__ == "__main__":
    print("Создан файл:", create_plan_graphics())
