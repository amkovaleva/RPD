import os

import xlrd
import xlwt

from config import DOP_INFO_DIR, TITLE_INFO_PATH
from helpers import (
    APPROUWE_INFO,
    SPEC_CODES,
    SPEC_DATA,
    FileType,
    build_result_filename,
    make_row,
)

__all__ = ["loadTitleData", "make_one_file_for_titles"]



FIRST_ROW_FOR_TITLES = ["Направление", "Год приема",  'Курс', "Цикл", "Дисциплина", "Кафедра", "НМК", "Факультет",
                        "Дата кафедры", "№пр. кафедры", "Дата НМК", "№пр. НМК", "Название кафедры", "Направление",
                        "Профиль", "Утверждено", "Код направления"]

def loadTitleData():
    data = {}
    doc = xlrd.open_workbook(TITLE_INFO_PATH)
    sheet_count = doc.nsheets
    for sheet_i in range(0, sheet_count):
        sheet = doc.sheet_by_index(sheet_i)
        year = int(sheet.name)
        data[year] = {}
        reed_row = 1
        while reed_row < sheet.nrows and sheet.cell(reed_row, 0).value:
            kaf = sheet.cell_value(reed_row, 0)
            data[year][kaf] = []
            for i in range(1, 8):
                data[year][kaf].append(sheet.cell_value(reed_row, i))

            reed_row += 1
    return data


def make_one_file_for_titles(year):
    result_file = xlwt.Workbook()
    disc_sheet = {}
    prac_sheet = {}
    for sheet_name in ['Дисциплины', 'Практики']:
        sheet = result_file.add_sheet(sheet_name)
        make_row(sheet, 0, FIRST_ROW_FOR_TITLES)
        if sheet_name == 'Дисциплины':
            disc_sheet = sheet
        else:
            prac_sheet = sheet

    write_d_row = 1
    write_p_row = 1

    titles_data = loadTitleData()

    for spec in SPEC_CODES:
        info_path = os.path.join(DOP_INFO_DIR, build_result_filename(FileType.UP, spec=spec))
        if not os.path.isfile(info_path):
            print("not file " + info_path)
            continue

        doc = xlrd.open_workbook(info_path)
        sheet_count = doc.nsheets
        for sheet_i in range(1, sheet_count):
            sheet = doc.sheet_by_index(sheet_i)
            spec_name, profile_name = SPEC_DATA[f"{spec}_{sheet.name}"]
            reed_row = 0
            indexes = []
            while reed_row < sheet.nrows and sheet.cell(reed_row, 0).value:
                kaf = sheet.cell_value(reed_row, 5)
                index = sheet.cell_value(reed_row, 3)
                if index in indexes:
                    reed_row += 1
                    continue

                indexes.append(index)
                is_disc = index[-1] != ")"
                cur_sheet = disc_sheet if is_disc else prac_sheet
                write_row = write_d_row if is_disc else write_p_row

                year_title = min(year, int(sheet.cell_value(reed_row, 1)) - 1 + int(sheet.cell_value(reed_row, 2)))
                for i in range(0, 6):
                    cur_sheet.write(write_row, i, sheet.cell_value(reed_row, i))

                if kaf:
                    for no, value in enumerate(titles_data[year_title][int(kaf)]):
                        cur_sheet.write(write_row, 6 + no, value)

                cur_sheet.write(write_row, 13, spec_name)
                cur_sheet.write(write_row, 14, profile_name)

                cur_sheet.write(write_row, 15, APPROUWE_INFO[year_title])
                s = sheet.cell_value(reed_row, 0).split("_")[0]
                cur_sheet.write(write_row, 16,  s[:2] + "." + s[2:4] + "." + s[4:])

                if is_disc:
                    write_d_row += 1
                else:
                    write_p_row += 1

                reed_row += 1

    result_file.save(os.path.join(DOP_INFO_DIR, build_result_filename(FileType.TITLE)))
