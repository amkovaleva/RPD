"""Архивы готовых РПД и раскладка в каталоги описаний ООП."""

from __future__ import annotations

import glob
import os
import re
import shutil
import zipfile
from typing import Iterable, List, Optional

from config import OOP_DIR, TOTAL_RPD_DIR
from helpers.common import is_service_name

__all__ = [
    "create_rpd_archives",
    "copy_files",
    "copy_rpd_to_oop",
    "normalize_spec_code",
]

_SPEC_CODE_RE = re.compile(r"^\d{6}_\d{2}$")
_DIGITS_RE = re.compile(r"\D+")


def _resolve_by_profile(digits: str, text: str) -> str:
    """Определяет код профиля по названию, если он однозначен.

    Каталог может называться ``09.03.01 Прикладная математика``. В
    ``SPEC_INFO`` одному коду может соответствовать несколько профилей,
    поэтому без названия профиля код не угадывается.
    """
    from helpers.constants import SPEC_INFO

    candidates = [code for code in SPEC_INFO if code.startswith(digits)]
    known = bool(candidates)
    if not candidates:
        candidates = list(SPEC_INFO)

    lower = text.casefold()
    for key in ("profile", "name", "short"):
        matched = []
        for code in candidates:
            value = str(SPEC_INFO[code].get(key) or "").casefold()
            if value and value in lower:
                matched.append(code)
        if matched:
            if len(matched) == 1:
                return matched[0]
            if known:
                return ""
            break
    if len(candidates) == 1:
        return candidates[0]
    # Для неизвестного направления сохраняем прежнее поведение: код из цифр.
    return "" if known else digits


def normalize_spec_code(name: str) -> str:
    """Приводит имя каталога к коду вида ``010302_03``.

    Поддерживаются оба варианта: ``010302_03`` и ``09.03.01 Профиль``.
    Если известному коду соответствует несколько профилей и выбрать один
    нельзя, возвращается пустая строка: вызывающий код сообщит об ошибке
    вместо записи в чужой каталог.
    """
    text = (name or "").strip()
    if not text:
        return ""

    token = text.split()[0]
    if _SPEC_CODE_RE.match(token):
        return token

    digits = _DIGITS_RE.sub("", token)
    if len(digits) >= 8:
        return f"{digits[:6]}_{digits[6:8]}"
    if len(digits) == 6:
        return _resolve_by_profile(digits, text)
    return re.sub(r"[^\w.-]+", "_", token).strip("_")


def _remove_file(path: str) -> None:
    try:
        os.remove(path)
    except OSError:
        pass


def _write_archive(archive_path: str, files: Iterable[str]) -> bool:
    """Создаёт zip атомарно. Возвращает True, если архив создан."""
    files = list(files)
    if not files:
        # Убираем устаревший архив, если PDF больше нет.
        _remove_file(archive_path)
        return False

    part_path = archive_path + ".part"
    _remove_file(part_path)
    try:
        with zipfile.ZipFile(
            part_path,
            mode="w",
            compression=zipfile.ZIP_DEFLATED,
            allowZip64=True,
        ) as archive:
            for file_path in files:
                archive.write(file_path, os.path.basename(file_path))
        os.replace(part_path, archive_path)
        return True
    except (OSError, zipfile.BadZipFile) as exc:
        _remove_file(part_path)
        print(f"!!! Не удалось создать архив {archive_path}: {exc}")
        return False


def create_rpd_archives(
    root: Optional[str] = None,
    *,
    dry_run: bool = False,
) -> List[str]:
    """Создаёт архивы дисциплин и практик по каждому году.

    :param root: каталог с итоговыми РПД; по умолчанию ``TOTAL_RPD_DIR``
    :param dry_run: только показать, что будет создано
    :return: список созданных архивов
    """
    root = os.path.abspath(root or TOTAL_RPD_DIR)
    if not os.path.isdir(root):
        print(f"!!! НЕТ ПАПКИ {root}")
        return []

    created: List[str] = []
    for specialization in sorted(os.listdir(root)):
        if is_service_name(specialization):
            continue
        specialization_dir = os.path.join(root, specialization)
        if not os.path.isdir(specialization_dir):
            continue

        spec_code = normalize_spec_code(specialization)
        if not spec_code:
            print(f"!!! Не удалось определить код направления: {specialization}")
            continue

        for year in sorted(os.listdir(specialization_dir)):
            if is_service_name(year):
                continue
            year_dir = os.path.join(specialization_dir, year)
            if not os.path.isdir(year_dir):
                continue

            disc_files = sorted(glob.glob(os.path.join(year_dir, "*.pdf")))
            pr_files = sorted(glob.glob(os.path.join(year_dir, "pr", "*.pdf")))

            targets = (
                (
                    os.path.join(root, f"РП дисциплин_{spec_code}_{year}.zip"),
                    disc_files,
                ),
                (
                    os.path.join(root, f"РП практик_{spec_code}_{year}.zip"),
                    pr_files,
                ),
            )
            for archive_path, files in targets:
                if dry_run:
                    print(f"[ПЛАН] {archive_path}: {len(files)} файл(ов)")
                    continue
                if _write_archive(archive_path, files):
                    created.append(archive_path)

    return created


def copy_files(from_dir: str, to_dir: str) -> int:
    """Копирует файлы верхнего уровня. Возвращает число копий."""
    if not os.path.isdir(from_dir):
        return 0
    os.makedirs(to_dir, exist_ok=True)

    copied = 0
    for file_name in sorted(os.listdir(from_dir)):
        if is_service_name(file_name):
            continue
        source = os.path.join(from_dir, file_name)
        if not os.path.isfile(source):
            continue
        try:
            shutil.copy2(source, os.path.join(to_dir, file_name))
            print(f"Copy: {source} -> {os.path.join(to_dir, file_name)}")
            copied += 1
        except OSError as exc:
            print(f"!!! Не удалось скопировать {source}: {exc}")
    return copied


def copy_rpd_to_oop(
    merged_dir: Optional[str] = None,
    oop_dir: Optional[str] = None,
    *,
    dry_run: bool = False,
) -> int:
    """Раскладывает готовые РПД в ``OOP_DIR/<код>/<год>``.

    ``merged_dir`` — источник (по умолчанию ``TOTAL_RPD_DIR``), ``oop_dir`` —
    корень описаний ООП (по умолчанию ``OOP_DIR``). Возвращает число
    скопированных файлов.
    """
    merged_dir = os.path.abspath(merged_dir or TOTAL_RPD_DIR)
    oop_dir = os.path.abspath(oop_dir or OOP_DIR)

    if not os.path.isdir(merged_dir):
        print(f"!!! НЕТ ПАПКИ {merged_dir}")
        return 0
    if not dry_run and not os.path.isdir(oop_dir):
        os.makedirs(oop_dir)

    copied = 0
    for specialization in sorted(os.listdir(merged_dir)):
        if is_service_name(specialization):
            continue
        specialization_dir_path = os.path.join(merged_dir, specialization)
        if not os.path.isdir(specialization_dir_path):
            continue

        spec_code = normalize_spec_code(specialization)
        if not spec_code:
            print(f"!!! Не удалось определить код направления: {specialization}")
            continue

        print(f"Специализация {specialization}")
        for year in sorted(os.listdir(specialization_dir_path)):
            if is_service_name(year):
                continue
            input_dir_path = os.path.join(specialization_dir_path, year)
            if not os.path.isdir(input_dir_path):
                continue

            print(f"--- {year} год приема")
            oop_spec_dir = os.path.join(oop_dir, spec_code, year)
            to_rpd = os.path.join(oop_spec_dir, "Рабочие программы дисциплин")
            to_pr = os.path.join(oop_spec_dir, "Рабочие программы практик")

            if dry_run:
                print(f"[ПЛАН] {to_rpd} <- {input_dir_path}")
                print(f"[ПЛАН] {to_pr} <- {input_dir_path}\\pr")
                continue

            for target in (to_rpd, to_pr):
                if os.path.isdir(target):
                    shutil.rmtree(target)

            copied += copy_files(input_dir_path, to_rpd)
            copied += copy_files(os.path.join(input_dir_path, "pr"), to_pr)

    return copied


def archive_admission_years(base_dir, out_dir, fmt='zip'):
    """Архивирует каждую папку «год приема» в out_dir.

    Структура на входе: base_dir/<направление>/<год приема>/*
    На выходе:          out_dir/ООП_<направление>_<год приема>.<fmt>
    """
    os.makedirs(out_dir, exist_ok=True)
    created = []

    for direction in sorted(os.listdir(base_dir)):
        d_path = os.path.join(base_dir, direction)
        if not os.path.isdir(d_path):
            continue
        for year in sorted(os.listdir(d_path)):
            y_path = os.path.join(d_path, year)
            if not os.path.isdir(y_path):
                continue
            archive_base = os.path.join(out_dir, f"ООП_{direction}_{year}")
            created.append(shutil.make_archive(archive_base, fmt, root_dir=y_path))

    return created


archive_admission_years( OOP_DIR, OOP_DIR)
