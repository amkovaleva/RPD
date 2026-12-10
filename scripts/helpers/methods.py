import os

from ._dir_info import make_directories_in_I
from .constants import get_spec_names_by_year
from config import TOTAL_RPD_DIR



def make_dirs_in_I():
    make_directories_in_I()


def copy_rpd_to_oop_dir():
    """Копирует готовые РПД из ``TOTAL_RPD_DIR`` в ``OOP_DIR``."""
    # Ленивый импорт разрывает цикл helpers <-> generate_RPD.
    from generate_RPD import copy_rpd_to_oop

    return copy_rpd_to_oop(TOTAL_RPD_DIR)


def make_oop_dirs_in(core_dir):
    # SPEC_DATA — снимок на момент импорта; здесь нужен актуальный год.
    for oop_code in get_spec_names_by_year():
        # Ключ вида "010302_03_2026": год — последняя часть, код — всё
        # остальное. Работает и для кодов с другим числом "_".
        parts = oop_code.split("_")
        if len(parts) < 2:
            continue
        year = parts[-1]
        code = "_".join(parts[:-1])

        dir_to_create = core_dir

        for sub_dir in [code, year]:
            dir_to_create = os.path.join(dir_to_create, sub_dir)
            if not os.path.exists(dir_to_create):
                os.makedirs(dir_to_create)
