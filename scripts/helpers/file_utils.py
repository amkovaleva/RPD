"""Утилиты для работы с именами файлов."""

from enum import Enum


class FileType(Enum):
    """Типы результирующих файлов, которые реально используются."""

    UP = "_result_"
    TITLE = "_result_for_titles"


def build_result_filename(
    ftype: FileType,
    *parts: str,
    suffix: str = ".xls",
    spec: str = "",
) -> str:
    """Сформировать имя файла результата.

    Примеры:
        build_result_filename(FileType.UP, spec="100301_01")
        -> "_result_100301_01.xls"

        build_result_filename(FileType.TITLE)
        -> "_result_for_titles.xls"
    """
    if ftype is FileType.UP:
        return f"{ftype.value}{spec}{suffix}"

    name = ftype.value
    if parts:
        name = f"{name}_{'_'.join(parts)}"
    return f"{name}{suffix}"
