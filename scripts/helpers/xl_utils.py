"""
Утилиты для записи данных в xlwt Workbook.
Вынесены в отдельный модуль для устранения циклических зависимостей.
"""


def make_row(sheet, row_number, values, col=0):
    """Записать список значений в строку листа xlwt.

    :param sheet: xlwt Worksheet
    :param row_number: номер строки (0-based)
    :param values: список значений
    :param col: начальный номер столбца (по умолчанию 0)
    """
    for i in range(col, col + len(values)):
        sheet.write(row_number, i, values[i - col])


def make_col(sheet, values, col=0, row=0):
    """Записать список значений в столбец листа xlwt.

    :param sheet: xlwt Worksheet
    :param values: список значений
    :param col: номер столбца (по умолчанию 0)
    :param row: начальная строка (0-based, по умолчанию 0)
    """
    for i in range(row, row + len(values)):
        sheet.write(i, col, values[i - row])
