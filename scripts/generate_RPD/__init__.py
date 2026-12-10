"""Публичный API пакета ``generate_RPD``.

Импорт намеренно ленивый: ``import generate_RPD`` не должен требовать
``xlrd``/``xlwt``/``python-docx``, если нужна, например, только
``make_pdfs_of_rpd``. Модуль подгружается при первом обращении к имени.
"""

from __future__ import annotations

import importlib
from typing import Dict, Tuple

__all__ = [
    "make_whole_rpds",
    "check_rpds_with_up",
    "clean_pdfs_of_rpd",
    "create_rpd_archives",
    "copy_rpd_to_oop",
    "copy_dir",
    "split_to_folders",
    "loadTitleData",
    "make_one_file_for_titles",
    "make_pdfs_of_rpd",
    "convert_doc_to_docx",
    "extract_literature",
    "compare_dirs",
]

_EXPORTS: Dict[str, Tuple[str, str]] = {
    "make_whole_rpds": (".add_title", "make_whole_rpds"),
    "check_rpds_with_up": (".check_rpd_by_up", "check_rpds_with_up"),
    "clean_pdfs_of_rpd": (".clean_rpd_pdfs", "clean_pdfs_of_rpd"),
    "create_rpd_archives": (".create_zip", "create_rpd_archives"),
    "copy_rpd_to_oop": (".create_zip", "copy_rpd_to_oop"),
    "copy_dir": (".rpd_stamp", "copy_dir"),
    "split_to_folders": (".rpd_stamp", "split_to_folders"),
    "loadTitleData": (".info_from_up_to_rpd_titles", "loadTitleData"),
    "make_one_file_for_titles": (
        ".info_from_up_to_rpd_titles", "make_one_file_for_titles"
    ),
    "make_pdfs_of_rpd": (".word_to_pdf", "make_pdfs_of_rpd"),
    "convert_doc_to_docx": (".convert_doc_to_docx", "convert_doc_to_docx"),
    "extract_literature": (".extract_literature", "extract_literature"),
    "compare_dirs": (".compere_rpd_versions", "compare_dirs"),
}


def __getattr__(name: str):
    try:
        module_name, attribute = _EXPORTS[name]
    except KeyError as exc:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}") from exc

    module = importlib.import_module(module_name, __name__)
    value = getattr(module, attribute)
    globals()[name] = value
    return value


def __dir__():
    return sorted(__all__)
