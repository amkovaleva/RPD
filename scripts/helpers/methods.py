import os

from helpers._dir_info import make_directories_in_I
from generate_RPD import *
from .constants import SPEC_CODES, SPEC_DATA
from config import TOTAL_RPD_DIR


def generate_zach_exam_result_file():
    # Информация по зачетам и экзаменам
    make_zach_exam_result_file()


def generate_info_from_kaf_cards(kaf, nagr_filename="", first_row_index=0):  # first_row_index = 1 для ДУ
    if nagr_filename == "":
        parse_cards_from_folder(kaf)
    else:
        parse_cards_from_file(kaf, nagr_filename, first_row_index)


def generate_full_base_info_from_ups(year):
    # базовое преобразование УПов в файлы по направлениям с разбивкой по годам приема
    get_data_from_ups()
    # нагрузка на указанный учебный год
    get_base_ups_info_on_year(year)
    # нагрузка на указанный учебный год по типам
    get_up_info_by_types()
    # !!! нужно в получившемся файле "_result_by_types" проставить преподавателей и разбить на подгруппы и  потоки


def generate_semester_info_for_timetable(semester):
    if semester == 1:
        # вытягиваем информацию о дисциплинах, которые нужно вносить в расписание и делим семестры (2 вкладки)
        get_info_for_semesters_audit()
    # те��ерь формируем таблицу для расписания
    get_info_for_semester_rasp(semester)
    # !!! проверить сформированные подгруппы. +  Без проблем импортируются те, которые имеют одно разделение. Остальные нужно будет править или импортировать частями


def get_info_about_session(pdf_path):
    print('\n'.join(get_students_results(pdf_path)))


def generate_rpd_titles_info(year):
    make_one_file_for_titles(year)


def check_rpds_by_up():
    check_rpds_with_up()


def make_pdfs_of_rpd(specs=None, years=None):
    if specs is None:
        specs = SPEC_CODES
    for oop_code in specs:
        word_rpd_to_pdf_for_spec(oop_code, years)


def make_dirs_in_I():
    make_directories_in_I()


def copy_rpd_to_oop_dir():
    copy_rpd_to_oop(TOTAL_RPD_DIR)


def make_oop_dirs_in(core_dir):
    for oop_code in SPEC_DATA:
        [code, profile, year] = oop_code.split("_")
        code = code + "_" + profile

        dir_to_create = core_dir

        for sub_dir in [code, year]:
            dir_to_create = os.path.join(dir_to_create, sub_dir)
            if not os.path.exists(dir_to_create):
                os.makedirs(dir_to_create)
