"""Подготовка подписанных РПД: плоские имена и раскладка по каталогам.

Плоское имя, которое создаёт :func:`copy_dir`, хранит структуру явно::

    _<направление>_<год>_d_<файл>
    _<направление>_<год>_p_<файл>   # практика

``d``/``p`` отделяют служебную часть от имени файла, поэтому подчёркивания
в названии дисциплины больше не ломают разбор. Старые имена
(``_<направление>_<год>_pr_<файл>``) тоже поддерживаются.
"""

from __future__ import annotations

import os
import re
import shutil
from typing import Optional, Tuple

from config import (
    MERGED_RPD_DIR,
    NEED_STAMP_RPD_DIR,
    STAMPED_RPD_DIR,
    TOTAL_RPD_DIR,
)

__all__ = ["copy_dir", "split_to_folders"]

_YEAR_RE = re.compile(r"^\d{4}$")
_KIND_DISCIPLINE = "d"
_KIND_PRACTICE = "p"


def copy_dir(from_dir=MERGED_RPD_DIR, to_dir=NEED_STAMP_RPD_DIR, prefix=""):
    """Копирует дерево ``from_dir`` в ``to_dir`` плоскими именами.

    Служебные каталоги (``_``, ``.``, ``~``) пропускаются. Для практик
    используется отдельный маркер ``p``, поэтому имя файла с ``_``
    сохраняется полностью.
    """
    if not os.path.isdir(from_dir):
        print(f"!!! НЕТ ПАПКИ {from_dir}")
        return 0

    os.makedirs(to_dir, exist_ok=True)
    return _copy_tree(from_dir, to_dir, prefix, ())


def _copy_tree(current_dir: str, to_dir: str, prefix: str,
               parts: Tuple[str, ...], *, practice: bool = False) -> int:
    copied = 0
    try:
        entries = list(os.scandir(current_dir))
    except OSError as exc:
        print(f"!!! Не удалось прочитать {current_dir}: {exc}")
        return 0

    for entry in entries:
        name = entry.name
        if not name or name.startswith(("_", ".", "~")):
            continue

        try:
            is_dir = entry.is_dir()
        except OSError:
            continue

        if is_dir:
            if name == "pr":
                # Практики лежат в подпапке pr, но в плоском имени
                # обозначаются маркером p, а не отдельным компонентом.
                copied += _copy_tree(
                    entry.path, to_dir, prefix, parts, practice=True
                )
            else:
                copied += _copy_tree(
                    entry.path, to_dir, prefix, parts + (name,),
                    practice=practice,
                )
            continue

        kind = _KIND_PRACTICE if practice else _KIND_DISCIPLINE
        target_name = prefix + "_" + "_".join(parts + (kind, name))
        target_path = os.path.join(to_dir, target_name)
        try:
            shutil.copy2(entry.path, target_path)
            copied += 1
        except OSError as exc:
            print(f"!!! Не удалось скопировать {entry.path}: {exc}")

    return copied


def _parse_flat_name(file_name: str) -> Optional[Tuple[str, str, bool, str]]:
    """Разбирает плоское имя на (направление, год, практика, файл).

    Год — первый четырёхзначный компонент после направления. Маркер
    ``d``/``p`` необязателен (старые имена без него тоже читаются).
    """
    stripped = file_name[1:] if file_name.startswith("_") else file_name
    parts = stripped.split("_")
    if len(parts) < 2:
        return None

    year_index = None
    for index, part in enumerate(parts):
        if index > 0 and _YEAR_RE.match(part):
            year_index = index
            break
    if year_index is None:
        return None

    specialization = "_".join(parts[:year_index]).strip()
    year = parts[year_index]
    rest = parts[year_index + 1:]
    if not specialization or not rest:
        return None

    is_practice = False
    if rest[0] in (_KIND_DISCIPLINE, _KIND_PRACTICE):
        is_practice = rest[0] == _KIND_PRACTICE
        rest = rest[1:]
    elif rest[0] == "pr":
        # Формат до появления явного маркера.
        is_practice = True
        rest = rest[1:]

    if not rest:
        return None

    return specialization, year, is_practice, "_".join(rest)


def split_to_folders(from_dir=STAMPED_RPD_DIR, to_dir=TOTAL_RPD_DIR):
    """Раскладывает плоские файлы обратно в ``<направление>/<год>[/pr]``."""
    if not os.path.isdir(from_dir):
        print(f"!!! НЕТ ПАПКИ {from_dir}")
        return 0

    os.makedirs(to_dir, exist_ok=True)
    copied = 0
    skipped = 0

    for file_name in sorted(os.listdir(from_dir)):
        file_path = os.path.join(from_dir, file_name)
        if not os.path.isfile(file_path):
            continue

        parsed = _parse_flat_name(file_name)
        if parsed is None:
            print(f"!!! Не удалось разобрать имя {file_name}")
            skipped += 1
            continue

        specialization, year, is_practice, target_name = parsed
        new_dir = os.path.join(to_dir, specialization, year)
        if is_practice:
            new_dir = os.path.join(new_dir, "pr")

        os.makedirs(new_dir, exist_ok=True)
        try:
            shutil.copy2(file_path, os.path.join(new_dir, target_name))
            copied += 1
        except OSError as exc:
            print(f"!!! Не удалось скопировать {file_path}: {exc}")
            skipped += 1

    if skipped:
        print(f"Пропущено файлов: {skipped}")
    return copied
