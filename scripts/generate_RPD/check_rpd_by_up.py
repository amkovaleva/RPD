import os

import xlrd

from config import *
from helpers import build_result_filename, FileType


def _check_disc(path, discipline_name, discipline_up_name=""):
    is_exists = False
    for ext in [".doc", ".docx", ".rtf", ".pdf"]:
        disc_path = os.path.join(path, f"{discipline_name}{ext}")
        if os.path.exists(disc_path) and os.path.isfile(disc_path):
            is_exists = True
            if len(discipline_up_name):
                os.rename(disc_path, os.path.join(path, f"{discipline_up_name}{ext}"))
            break
    if (not is_exists) and (not len(discipline_up_name)):
        is_exists = _check_disc(path, discipline_name.replace("й", "й"), discipline_name)
        if not is_exists:
            print(f"-----   РПД {discipline_name} отсутствует")

    return is_exists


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
            print(f"{year} год лишний")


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
            if not os.path.isfile(os.path.join(year_path, file_name)):
                continue

            cur_disc = file_name.split(".")
            cur_disc.pop()
            cur_disc = ".".join(cur_disc).strip()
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
