import os

import xlrd

from config import DOP_INFO_DIR, RPD_DIR
from helpers import build_result_filename, FileType


def _check_disc(path, discipline_name, is_alt=False):
    """Проверяет наличие РПД, ничего не переименовывая."""
    for ext in (".doc", ".docx", ".rtf", ".pdf"):
        if os.path.isfile(os.path.join(path, f"{discipline_name}{ext}")):
            return True

    if not is_alt:
        # Иногда «й» хранится как «и» + комбинируемый бриф.
        alt_name = discipline_name.replace("й", "й")
        if alt_name != discipline_name:
            if _check_disc(path, alt_name, True):
                return True
        print(f"-----   РПД {discipline_name} отсутствует")

    return False


def _check_years(spec_doc, specialization_dir_path, spec):
    for year in os.listdir(specialization_dir_path):
        if os.path.isfile(os.path.join(specialization_dir_path, year)):
            continue
        year_in_up = False
        for i in range(1, spec_doc.nsheets):
            sheet = spec_doc.sheet_by_index(i)
            if sheet.name == year:
                year_in_up = True
                break
        if not year_in_up:
            print(f"{year} год отсутствует")

    for i in range(1, spec_doc.nsheets):
        sheet = spec_doc.sheet_by_index(i)
        year_dir = os.path.join(RPD_DIR, spec, sheet.name)
        if not os.path.exists(year_dir):
            print(f"{sheet.name} год отсутствует в РПД")


def _check_year(spec_doc, year_path, year):
    print(f"--- {year} год")
    try:
        sheet = 0
        for i in range(1, spec_doc.nsheets):
            cur_sheet = spec_doc.sheet_by_index(i)
            if cur_sheet.name == year:
                sheet = cur_sheet
        if not sheet:
            print(f"Лист {year} не найден")
            return

        disciplines = []
        for cur_row in range(sheet.nrows):
            if not sheet.cell(cur_row, 0).value:
                break

            if "(Д)" in sheet.cell(cur_row, 3).value or "(Г)" in sheet.cell(cur_row, 3).value:
                continue

            discipline = sheet.cell(cur_row, 4).value.strip()
            disciplines.append(discipline)
            _check_disc(year_path, discipline)

        for file_name in os.listdir(year_path):
            if file_name.startswith(("~$", ".")):
                continue

            file_path = os.path.join(year_path, file_name)
            if not os.path.isfile(file_path):
                continue

            cur_disc, ext = os.path.splitext(file_name)
            if ext.lower() not in (".doc", ".docx", ".rtf", ".pdf"):
                # Служебные файлы (desktop.ini, *.bak, ~WRL*.tmp) не РПД.
                continue

            cur_disc = cur_disc.strip()
            if cur_disc not in disciplines:
                print(f"-----   РПД {cur_disc} лишняя")

    except Exception as e:
        print(f"error while check {year} year. {e}")


def _check_spec(spec):
    specialization_dir_path = os.path.join(RPD_DIR, spec)
    spec_info_path = os.path.join(DOP_INFO_DIR, build_result_filename(FileType.UP, spec=spec))

    if not os.path.exists(spec_info_path):
        print(f"НЕТ информации по направлению {spec}. {spec_info_path}")
        return

    print(f"Направление {spec}")

    spec_doc = xlrd.open_workbook(spec_info_path)
    _check_years(spec_doc, specialization_dir_path, spec)

    for year in os.listdir(specialization_dir_path):
        year_path = os.path.join(specialization_dir_path, year)
        if os.path.isfile(year_path):
            continue

        _check_year(spec_doc, year_path, year)


def check_rpds_with_up():
    for spec in os.listdir(RPD_DIR):

        if spec[0] == '_':
            continue

        if os.path.isfile(os.path.join(RPD_DIR, spec)):
            continue

        _check_spec(spec)
