"""Утилиты для работы с именами файлов."""

import os
from enum import Enum, auto


class FileType(Enum):
    UP = "_result_"
    TITLE = "_result_for_titles"
    RUP = "_result_rups"
    BY_TYPES = "_result_by_types"
    BY_SEMESTER = "_result_by_semesters"
    AS_NARINSKAYA = "_result_as_from_narinskaya"
    FOR_AUDIT = "_result_for_audit"
    FOR_RASP = "_result_for_rasp"


def build_result_filename(
    ftype: FileType,
    *parts: str,
    suffix: str = ".xls",
    year: int = 0,
    is_year_of_priem: bool = False,
    spec: str = "",
    semester: int = 0,
) -> str:
    """Сформировать имя файла результата.

    Примеры:
        build_result_filename(FileType.UP, spec="100301_01")
        -> "_result_100301_01.xls"

        build_result_filename(FileType.BY_SEMESTER, year=2026, is_year_of_priem=True)
        -> "_result_by_semesters_2026г.п.xls"

        build_result_filename(FileType.FOR_RASP, semester=1)
        -> "_result_for_rasp_1.xls"
    """
    prefix = ftype.value

    # Специальная логика для BY_SEMESTER / BY_TYPES
    if ftype in (FileType.BY_SEMESTER, FileType.BY_TYPES):
        suffix_part = "г.п" if is_year_of_priem else ""
        if suffix_part:
            return f"{prefix}_{year}{suffix_part}{suffix}"
        return f"{prefix}_{year}{suffix}"

    # Специальная логика для UP
    if ftype == FileType.UP:
        return f"{prefix}{spec}{suffix}"

    # Специальная логика для FOR_RASP
    if ftype == FileType.FOR_RASP:
        return f"{prefix}_{semester}{suffix}"

    # Универсальный вариант: prefix + parts
    name = f"{prefix}_{'_'.join(parts)}"
    return f"{name}{suffix}"


def save_path(filepath: str) -> str:
    """Полный путь к файлу в DOP_INFO_DIR."""
    from config import DOP_INFO_DIR

    return os.path.join(DOP_INFO_DIR, filepath)
