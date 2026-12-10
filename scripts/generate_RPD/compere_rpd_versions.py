"""Сравнение двух деревьев .docx с одинаковой структурой.

Модуль ничего не выполняет при импорте — вызовите :func:`compare_dirs`.
"""

from __future__ import annotations

import hashlib
import os
import zipfile
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Tuple
from xml.etree import ElementTree as ET

__all__ = [
    "CompareResult",
    "collect_docx_map",
    "compare_dirs",
    "docx_text_hash",
    "extract_docx_text",
    "is_year_dir",
    "relpath_from",
]

W_NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


@dataclass
class CompareResult:
    """Результат сравнения двух деревьев."""

    only_a: List[str] = field(default_factory=list)
    only_b: List[str] = field(default_factory=list)
    diffs: List[str] = field(default_factory=list)
    unreadable: List[str] = field(default_factory=list)
    common: List[str] = field(default_factory=list)

    @property
    def equal(self) -> bool:
        return not (self.only_a or self.only_b or self.diffs or self.unreadable)

    def to_dict(self) -> dict:
        return {
            "only_a": list(self.only_a),
            "only_b": list(self.only_b),
            "diffs": list(self.diffs),
            "unreadable": list(self.unreadable),
            "common": list(self.common),
        }


def extract_docx_text(path: str) -> str:
    """Извлекает текст из .docx, нормализует пробелы."""
    with zipfile.ZipFile(path) as z:
        with z.open('word/document.xml') as f:
            tree = ET.parse(f)
    root = tree.getroot()

    paragraphs = []
    for p in root.iter(f'{W_NS}p'):
        texts = [t.text or '' for t in p.iter(f'{W_NS}t')]
        paragraphs.append(''.join(texts))

    return '\n'.join(paragraphs).strip()


def docx_text_hash(path: str) -> Optional[str]:
    """Хэш нормализованного текста .docx. None, если файл не читается."""
    try:
        text = extract_docx_text(path)
        return hashlib.sha256(text.encode('utf-8')).hexdigest()
    except Exception:
        return None


def relpath_from(root: str, path: str) -> str:
    """Относительный путь от корня (для сопоставления структур)."""
    return os.path.relpath(path, root)


def collect_docx_map(root: str) -> Dict[str, str]:
    """Собирает .docx в ``root`` как ``{относительный_путь: абсолютный}``.

    Служебные каталоги (``_Титулы``, ``_Итог``, ``.git`` и т.п.) и
    временные файлы Word пропускаются.
    """
    result: Dict[str, str] = {}
    if not os.path.isdir(root):
        return result

    for current_root, dirs, files in os.walk(root):
        dirs[:] = sorted(
            name for name in dirs
            if not name.startswith(("_", ".", "~"))
        )
        for name in files:
            if not name.lower().endswith('.docx') or name.startswith('~$'):
                continue
            abs_path = os.path.join(current_root, name)
            rel = relpath_from(root, abs_path).replace('\\', '/')
            result[rel] = abs_path
    return result


def is_year_dir(name: str, year_len: int = 4) -> bool:
    prefix = name[:year_len]
    return len(prefix) == year_len and prefix.isdigit()


def _year_of(rel_path: str, year_len: int) -> Optional[str]:
    for part in rel_path.split('/'):
        if is_year_dir(part, year_len):
            return part[:year_len]
    return None


def _normalize_years(years) -> Optional[set]:
    if years is None:
        return None
    if isinstance(years, (str, int)):
        return {str(years)}
    return {str(year) for year in years}


def compare_dirs(
    dir_a: str,
    dir_b: str,
    year_len: int = 4,
    verbose: bool = False,
    years: Optional[Iterable[str]] = None,
) -> CompareResult:
    """Сравнивает две директории с одинаковой структурой.

    Сравнение идёт по относительным путям .docx-файлов и по их тексту.
    :param years: если задано, учитываются только файлы из этих годов приёма
    :return: :class:`CompareResult` (результат также печатается)
    """
    map_a = collect_docx_map(dir_a)
    map_b = collect_docx_map(dir_b)
    for label, path, mapping in (("A", dir_a, map_a), ("B", dir_b, map_b)):
        if not os.path.isdir(path):
            print(f"!!! НЕТ ПАПКИ {label}: {path}")
        elif not mapping and verbose:
            print(f"В {label} нет .docx: {path}")

    if verbose:
        print(f"Файлов .docx в A ({dir_a}): {len(map_a)}")
        print(f"Файлов .docx в B ({dir_b}): {len(map_b)}")

    only_a = sorted(set(map_a) - set(map_b))
    only_b = sorted(set(map_b) - set(map_a))
    common = sorted(set(map_a) & set(map_b))

    selected_years = _normalize_years(years)
    if selected_years is not None:
        def allowed(rel: str) -> bool:
            return _year_of(rel, year_len) in selected_years

        only_a = [rel for rel in only_a if allowed(rel)]
        only_b = [rel for rel in only_b if allowed(rel)]
        common = [rel for rel in common if allowed(rel)]

    diffs: List[str] = []
    unreadable: List[str] = []
    for rel in common:
        h_a = docx_text_hash(map_a[rel])
        h_b = docx_text_hash(map_b[rel])
        if h_a is None or h_b is None:
            unreadable.append(rel)
            continue
        if h_a != h_b:
            diffs.append(rel)

    result = CompareResult(
        only_a=only_a,
        only_b=only_b,
        diffs=diffs,
        unreadable=unreadable,
        common=common,
    )
    _print_result(result, map_a, map_b, year_len)
    return result


def _print_result(
    result: CompareResult,
    map_a: Dict[str, str],
    map_b: Dict[str, str],
    year_len: int,
) -> None:
    if result.only_a:
        print(f"\n=== Файлы только в A ({len(result.only_a)}) ===")
        for rel in result.only_a:
            print(f"  [ТОЛЬКО В A] {rel}")

    if result.only_b:
        print(f"\n=== Файлы только в B ({len(result.only_b)}) ===")
        for rel in result.only_b:
            print(f"  [ТОЛЬКО В B] {rel}")

    if result.diffs:
        print(f"\n=== Файлы с отличающимся содержимым ({len(result.diffs)}) ===")
        by_year: Dict[str, List[str]] = {}
        for rel in result.diffs:
            year = _year_of(rel, year_len) or '(без года)'
            by_year.setdefault(year, []).append(rel)
        for year in sorted(by_year):
            print(f"\n  --- Год {year} ---")
            for rel in by_year[year]:
                print(f"    [ОТЛИЧАЕТСЯ] {rel}")
                print(f"        A: {map_a[rel]}")
                print(f"        B: {map_b[rel]}")

    if result.unreadable:
        print(f"\n=== Файлы, которые не удалось прочитать ({len(result.unreadable)}) ===")
        for rel in result.unreadable:
            print(f"  [НЕ ЧИТАЕТСЯ] {rel}")

    print("\n=== ИТОГ ===")
    print(f"  Только в A:            {len(result.only_a)}")
    print(f"  Только в B:            {len(result.only_b)}")
    print(f"  Отличается содержимое: {len(result.diffs)}")
    print(f"  Не читается:           {len(result.unreadable)}")
    print(f"  Совпадает:             "
          f"{len(result.common) - len(result.diffs) - len(result.unreadable)}")
