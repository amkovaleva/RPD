import os
import re

import xlrd
import xlwt

from config import DOP_INFO_DIR, TITLE_INFO_PATH
from helpers import (
    APPROUWE_INFO,
    SPEC_CODES,
    FileType,
    build_result_filename,
    get_spec_names_by_year,
    make_row,
)

__all__ = ["loadTitleData", "make_one_file_for_titles"]

YEAR_SHEET_RE = re.compile(r"\d{4}")

FIRST_ROW_FOR_TITLES = [
    "Направление", "Год приема", 'Курс', "Цикл", "Дисциплина", "Кафедра",
    "НМК", "Факультет", "Дата кафедры", "№пр. кафедры", "Дата НМК",
    "№пр. НМК", "Название кафедры", "Направление", "Профиль",
    "Утверждено", "Код направления",
]


def _cell(sheet, row, col, default=""):
    """Безопасное чтение ячейки (xlrd кидает IndexError за границей)."""
    try:
        return sheet.cell_value(row, col)
    except IndexError:
        return default


def _to_int(value):
    """Число из ячейки xls; None, если значение не число."""
    if value in (None, ""):
        return None
    try:
        return int(float(str(value).replace(",", ".")))
    except (TypeError, ValueError):
        return None


def _kaf_key(value):
    """Ключ кафедры: int для чисел, иначе строка."""
    number = _to_int(value)
    if number is not None:
        return number
    text = str(value or "").strip()
    return text or None


def loadTitleData():
    data = {}
    try:
        doc = xlrd.open_workbook(TITLE_INFO_PATH)
    except Exception as exc:
        print(f"Не удалось открыть {TITLE_INFO_PATH}: {exc}")
        return data

    for sheet_i in range(doc.nsheets):
        sheet = doc.sheet_by_index(sheet_i)
        name = str(sheet.name).strip()
        if not YEAR_SHEET_RE.fullmatch(name):
            print(f"Пропущен лист «{name}»: имя не похоже на год")
            continue

        year = int(name)
        data[year] = {}
        row = 1
        while row < sheet.nrows and _cell(sheet, row, 0):
            kaf = _kaf_key(_cell(sheet, row, 0))
            if kaf is not None:
                data[year][kaf] = [
                    _cell(sheet, row, col) for col in range(1, 8)
                ]
            row += 1

    return data


def make_one_file_for_titles(year):
    year = int(year)
    result_file = xlwt.Workbook()
    disc_sheet = result_file.add_sheet("Дисциплины")
    prac_sheet = result_file.add_sheet("Практики")
    for sheet in (disc_sheet, prac_sheet):
        make_row(sheet, 0, FIRST_ROW_FOR_TITLES)

    write_d_row = 1
    write_p_row = 1

    titles_data = loadTitleData()
    # Не используем статический SPEC_DATA: год мог измениться после импорта.
    spec_data = get_spec_names_by_year(year)

    for spec in SPEC_CODES:
        info_path = os.path.join(
            DOP_INFO_DIR, build_result_filename(FileType.UP, spec=spec)
        )
        if not os.path.isfile(info_path):
            print("not file " + info_path)
            continue

        try:
            doc = xlrd.open_workbook(info_path)
        except Exception as exc:
            print(f"Не удалось открыть {info_path}: {exc}")
            continue

        for sheet_i in range(1, doc.nsheets):
            sheet = doc.sheet_by_index(sheet_i)
            sheet_name = str(sheet.name).strip()
            if not YEAR_SHEET_RE.fullmatch(sheet_name):
                continue
            spec_key = f"{spec}_{sheet_name}"
            spec_names = spec_data.get(spec_key)
            if spec_names is None:
                print(f"Нет описания направления {spec_key}")
                continue
            spec_name, profile_name = spec_names

            reed_row = 0
            indexes = []
            while reed_row < sheet.nrows and _cell(sheet, reed_row, 0):
                kaf = _cell(sheet, reed_row, 5)
                index = _cell(sheet, reed_row, 3)
                if index in indexes:
                    reed_row += 1
                    continue

                indexes.append(index)
                is_disc = not str(index).endswith(")")
                cur_sheet = disc_sheet if is_disc else prac_sheet
                write_row = write_d_row if is_disc else write_p_row

                start_year = _to_int(_cell(sheet, reed_row, 1))
                course = _to_int(_cell(sheet, reed_row, 2))
                if start_year is None or course is None:
                    print(f"Некорректный год/курс в {info_path}, "
                          f"строка {reed_row + 1}")
                    reed_row += 1
                    continue
                year_title = min(year, start_year - 1 + course)

                for i in range(6):
                    cur_sheet.write(write_row, i, _cell(sheet, reed_row, i))

                if kaf:
                    kaf_key = _kaf_key(kaf)
                    values = (
                        titles_data.get(year_title, {}).get(kaf_key)
                        if kaf_key is not None else None
                    )
                    if values:
                        for no, value in enumerate(values):
                            cur_sheet.write(write_row, 6 + no, value)
                    else:
                        print(f"Нет реквизитов для {year_title} года, кафедра {kaf}")

                cur_sheet.write(write_row, 13, spec_name)
                cur_sheet.write(write_row, 14, profile_name)
                cur_sheet.write(write_row, 15, APPROUWE_INFO.get(year_title, ""))

                raw_code = str(_cell(sheet, reed_row, 0)).split("_")[0]
                if len(raw_code) >= 5 and raw_code.isdigit():
                    code = f"{raw_code[:2]}.{raw_code[2:4]}.{raw_code[4:]}"
                else:
                    code = raw_code
                cur_sheet.write(write_row, 16, code)

                if is_disc:
                    write_d_row += 1
                else:
                    write_p_row += 1

                reed_row += 1

    output = os.path.join(
        DOP_INFO_DIR, build_result_filename(FileType.TITLE)
    )
    result_file.save(output)
    return output
