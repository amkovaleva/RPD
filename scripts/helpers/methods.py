import os

from ._dir_info import make_directories_in_I
from .constants import SPEC_DATA
from config import TOTAL_RPD_DIR



def make_dirs_in_I():
    make_directories_in_I()


def copy_rpd_to_oop_dir():
    # Ленивый импорт разрывает цикл helpers <-> generate_RPD.
    from generate_RPD import copy_rpd_to_oop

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
