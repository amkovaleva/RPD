"""Общие утилиты для скриптов РПД.

Здесь собрано то, что раньше дублировалось в ``word_to_pdf``, ``add_title``,
``extract_literature`` и ``convert_doc_to_docx``: определение формата файла,
проверка готового PDF, число процессов, безопасный запуск пула.
"""

from __future__ import annotations

import os
import re
import sys
from dataclasses import dataclass, field
from typing import Iterator, List, Tuple

# Папки с готовыми PDF, которые считаются результатом конвертации.
PDF_DIR_NAMES: Tuple[str, ...] = ("pdf", "pdf (1)", "pdf (2)")

PDF_MAGIC = b"%PDF-"
WORD_EXTENSIONS: Tuple[str, ...] = (".doc", ".docx", ".rtf")
RPD_EXTENSIONS: Tuple[str, ...] = (".doc", ".docx", ".rtf", ".pdf")

_SYSTEM_FILE_NAMES = frozenset({
    "desktop.ini",
    "thumbs.db",
    "ehthumbs.db",
    ".ds_store",
})

# Недописанные файлы, которые нельзя считать готовым результатом.
_SERVICE_SUFFIXES: Tuple[str, ...] = (
    ".bak",
    ".part.pdf",
    ".part.docx",
    ".part.xlsx",
    ".crdownload",
)


def default_workers(env_var: str, cap: int = 8) -> int:
    """Число процессов: ``<env_var>`` или ``min(cap, cpu_count)``."""
    raw = os.environ.get(env_var, "").strip()
    if raw.isdigit() and int(raw) > 0:
        return int(raw)
    return max(1, min(cap, os.cpu_count() or 4))


def can_use_process_pool() -> bool:
    """Можно ли безопасно запускать ``ProcessPoolExecutor`` на Windows.

    На Windows процесс-потомок заново импортирует главный скрипт. Если в нём
    нет ``if __name__ == "__main__":``, это приводит к рекурсивному запуску
    или ``RuntimeError``. В ноутбуках/REPL ``__main__.__file__`` обычно
    отсутствует — там тоже нельзя.
    """
    if os.name != "nt":
        return True

    main = sys.modules.get("__main__")
    path = getattr(main, "__file__", None)
    if not path or not os.path.isfile(path):
        return False

    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as handle:
            source = handle.read()
    except OSError:
        return False

    return bool(
        re.search(r"if\s+__name__\s*==\s*['\"]__main__['\"]", source)
    )


def file_kind(path: str) -> str:
    """Формат файла по сигнатуре: ``zip``, ``ole``, ``rtf`` или ``unknown``."""
    try:
        with open(path, "rb") as handle:
            head = handle.read(8)
    except OSError:
        return "unknown"

    if head[:2] == b"PK":
        return "zip"        # .docx / .docm
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "ole"        # старый бинарный .doc
    if head[:5].lower() == b"{\\rtf":
        return "rtf"
    return "unknown"


def short_error(exc: BaseException, limit: int = 160) -> str:
    """Короткое однострочное описание исключения (не длиннее ``limit``)."""
    prefix = f"{type(exc).__name__}: "
    text = " ".join(str(exc).split())
    budget = max(0, limit - len(prefix))
    if len(text) > budget:
        text = text[: max(0, budget - 3)] + "..." if budget >= 3 else ""
    return prefix + text


def output_is_pdf_ready(path: str) -> bool:
    """PDF существует, начинается с ``%PDF-`` и не обрезан (есть ``%%EOF``)."""
    try:
        size = os.path.getsize(path)
        if size <= 0:
            return False
        with open(path, "rb") as handle:
            if handle.read(5) != PDF_MAGIC:
                return False
            handle.seek(max(0, size - 4096))
            return b"%%EOF" in handle.read()
    except OSError:
        return False


def is_up_to_date(src: str, dst: str) -> bool:
    """Готовый PDF новее исходника. При равном mtime — пересобираем."""
    if not output_is_pdf_ready(dst):
        return False
    try:
        return os.path.getmtime(dst) > os.path.getmtime(src)
    except OSError:
        return False


def list_year_dirs(oop_path: str, years=None) -> Iterator[str]:
    """Существующие каталоги годов. ``years`` — None, строка, число или список."""
    if years is None:
        names = sorted(os.listdir(oop_path))
    elif isinstance(years, (str, int)):
        names = [str(years)]
    else:
        names = [str(year) for year in years]

    for year in names:
        year_path = os.path.join(oop_path, year)
        if os.path.isdir(year_path):
            yield year_path


def is_service_name(name: str) -> bool:
    """Служебный файл/каталог Word или Windows."""
    lower = name.lower()
    return (
        lower in _SYSTEM_FILE_NAMES
        or name.startswith("~")
        or name.startswith(".")
        or name.startswith("_")
        or lower.endswith(_SERVICE_SUFFIXES)
    )


def is_word_temp(name: str) -> bool:
    """Временный файл Word: ``~WRL*.tmp``, ``~$...`` и т.п."""
    return name.startswith("~") and name.lower().endswith((".tmp", ".docx", ".doc"))


@dataclass
class Report:
    """Единый итог пакетной операции."""

    ok: int = 0
    failed: int = 0
    errors: List[Tuple[str, str]] = field(default_factory=list)
    seconds: float = 0.0

    def add_error(self, path: str, error: str) -> None:
        self.failed += 1
        self.errors.append((path, error))

    def print_errors(self, stream=sys.stderr) -> None:
        if not self.errors:
            return
        print("Файлы с ошибками:", file=stream)
        for path, error in self.errors:
            print(f"  - {path}: {error}", file=stream)

    def __iter__(self):
        """Совместимость с кодом, ожидающим ``(ok, failed)``."""
        yield self.ok
        yield self.failed
