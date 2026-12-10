"""Удаление папок с готовыми PDF из дерева РПД."""

from __future__ import annotations

import os
import shutil
from typing import Iterable, Optional

from config import RPD_DIR
from helpers.common import PDF_DIR_NAMES, is_service_name

__all__ = ["clean_pdfs_of_rpd"]


def clean_pdfs_of_rpd(
    specs: Optional[Iterable[str]] = None,
    *,
    dry_run: bool = False,
) -> int:
    """Удаляет ``pdf``, ``pdf (1)`` и ``pdf (2)`` в каталогах РПД.

    :param specs: коды направлений; по умолчанию все каталоги в ``RPD_DIR``
    :param dry_run: только показать, что будет удалено
    :return: число удалённых (или запланированных) папок
    """
    if not os.path.isdir(RPD_DIR):
        print(f"!!! НЕТ ПАПКИ {RPD_DIR}")
        return 0

    if specs is None:
        specializations = [
            name for name in sorted(os.listdir(RPD_DIR))
            if not is_service_name(name)
            and os.path.isdir(os.path.join(RPD_DIR, name))
        ]
    elif isinstance(specs, str):
        specializations = [specs]
    else:
        specializations = list(specs)

    removed = 0
    for oop_code in specializations:
        specialization_dir_path = os.path.join(RPD_DIR, oop_code)
        if not os.path.isdir(specialization_dir_path):
            continue

        for year_dir in sorted(os.listdir(specialization_dir_path)):
            input_dir_path = os.path.join(specialization_dir_path, year_dir)
            if not os.path.isdir(input_dir_path):
                continue

            for name in PDF_DIR_NAMES:
                pdf_path = os.path.join(input_dir_path, name)
                if not os.path.isdir(pdf_path):
                    continue
                if dry_run:
                    print(f"[ПЛАН] удалить {pdf_path}")
                else:
                    shutil.rmtree(pdf_path, ignore_errors=True)
                removed += 1

    return removed
