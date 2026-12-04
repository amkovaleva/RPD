import os

from helpers._dir_info import make_directories_in_I
from generate_RPD import *
from .constants import SPEC_CODES, SPEC_DATA
from config import TOTAL_RPD_DIR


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
