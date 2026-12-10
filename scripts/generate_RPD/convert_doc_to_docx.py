"""Конвертирует РПД из старого формата .doc в .docx.

Модуль не запускается сам по себе — вызовите :func:`convert_doc_to_docx`.

Ожидаемая структура каталогов:

    <root>/
        010302_03/          <- код направления
            2023/           <- год приёма
                *.doc
                *.docx
            ...
        _Титулы/            <- служебные папки (начинаются с "_") пропускаются

Конвертация выполняется через Microsoft Word (comtypes). Исходный .doc
удаляется только после успешной проверки результата. Полученный .docx
считается корректным, если он:

    * существует и не пуст;
    * является корректным ZIP-контейнером;
    * содержит word/document.xml.

Если проверка не прошла, .doc остаётся на месте, а неудачный .docx
удаляется, чтобы не оставлять мусор.

Примеры:

    from generate_RPD import convert_doc_to_docx

    stats = convert_doc_to_docx()                    # root = RPD_DIR
    stats = convert_doc_to_docx(root=..., dry_run=True)
    stats = convert_doc_to_docx(delete_source=False)
"""

from __future__ import annotations

import os
import shutil
import stat
import sys
import time
import zipfile
from dataclasses import dataclass, field
from typing import Iterator, List, Optional, Tuple

from config import RPD_DIR
from helpers.common import file_kind

__all__ = [
    "convert_doc_to_docx",
    "is_valid_docx",
    "iter_doc_files",
    "DocConverter",
    "ConversionError",
    "Stats",
]

MIN_DOCX_SIZE = 256  # байт; заведомо пустой файл меньше


# ---------------------------------------------------------------------------
# Проверка формата
# ---------------------------------------------------------------------------

def is_valid_docx(path: str) -> bool:
    """Проверяет, что файл — читаемый OOXML-документ Word.

    Полная проверка через ``testzip()`` читает весь архив и на тысячах
    файлов заметно замедляет работу. Достаточно убедиться, что ключевая
    запись ``word/document.xml`` существует и распаковывается.
    """
    try:
        if not os.path.isfile(path) or os.path.getsize(path) < MIN_DOCX_SIZE:
            return False
        if file_kind(path) != "zip":
            return False
        with zipfile.ZipFile(path) as archive:
            try:
                info = archive.getinfo("word/document.xml")
            except KeyError:
                return False
            if info.file_size <= 0:
                return False
            with archive.open("word/document.xml") as document:
                return bool(document.read(1))
    except (OSError, zipfile.BadZipFile, RuntimeError):
        return False


# ---------------------------------------------------------------------------
# Конвертер Word
# ---------------------------------------------------------------------------

class ConversionError(RuntimeError):
    pass


class DocConverter:
    """Конвертирует .doc в .docx через Microsoft Word."""

    def __init__(self) -> None:
        self._word = None

    def _ensure_word(self):
        if self._word is not None:
            return
        try:
            import comtypes.client  # type: ignore
        except ImportError as exc:
            raise ConversionError(
                "comtypes не установлен (pip install comtypes)"
            ) from exc

        self._word = comtypes.client.CreateObject("Word.Application")
        self._word.Visible = False
        self._word.DisplayAlerts = 0
        try:
            # msoAutomationSecurityForceDisable — не выполнять макросы.
            self._word.AutomationSecurity = 3
        except Exception:
            pass
        try:
            self._word.Options.ConfirmConversions = False
            self._word.ScreenUpdating = False
        except Exception:
            pass

    def _convert_with_word(self, src: str, dst: str) -> None:
        self._ensure_word()

        last_error: Optional[Exception] = None
        for attempt in range(3):
            try:
                self._ensure_word()
                document = self._word.Documents.Open(
                    os.path.abspath(src),
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    ConfirmConversions=False,
                )
                try:
                    # wdFormatXMLDocument = 12 (.docx)
                    document.SaveAs2(os.path.abspath(dst), FileFormat=12)
                finally:
                    document.Close(False)
                return
            except Exception as exc:  # Word иногда отвечает "Call was rejected"
                last_error = exc
                # Word мог упасть целиком — пересоздаём COM-объект, иначе
                # все последующие файлы будут падать на мёртвом экземпляре.
                self.close()
                time.sleep(1.0 + attempt)

        raise ConversionError(f"Word не смог конвертировать файл: {last_error}")

    def convert(self, src: str, dst: str) -> None:
        """Конвертирует src в dst. Бросает ConversionError при неудаче."""
        self._convert_with_word(src, dst)

    def close(self) -> None:
        if self._word is not None:
            try:
                self._word.DisplayAlerts = 0
            except Exception:
                pass
            try:
                self._word.Quit()
            except Exception:
                pass
            self._word = None


# ---------------------------------------------------------------------------
# Обход файлов
# ---------------------------------------------------------------------------

def iter_doc_files(root: str, include_service: bool = False) -> Iterator[str]:
    """Перебирает файлы .doc, пропуская временные и служебные каталоги."""
    if os.path.isfile(root):
        if os.path.splitext(root)[1].lower() != ".doc":
            raise ValueError(f"Ожидается файл .doc, получено: {root}")
        yield root
        return

    if not os.path.isdir(root):
        raise FileNotFoundError(f"Каталог не найден: {root}")

    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(
            name
            for name in dirnames
            if not name.startswith(".")
            and (include_service or not name.startswith("_"))
        )
        for filename in sorted(filenames):
            if filename.startswith("~$"):
                continue
            if os.path.splitext(filename)[1].lower() != ".doc":
                continue
            yield os.path.join(dirpath, filename)


def _remove_source(path: str) -> None:
    try:
        os.chmod(path, stat.S_IWRITE)
    except OSError:
        pass
    os.remove(path)


# ---------------------------------------------------------------------------
# Результат
# ---------------------------------------------------------------------------

@dataclass
class Stats:
    total: int = 0
    converted: int = 0
    renamed: int = 0
    deleted: int = 0
    skipped_existing: int = 0
    failed: int = 0
    errors: List[Tuple[str, str]] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Обработка одного файла
# ---------------------------------------------------------------------------

def _relative(path: str, root: str) -> str:
    if os.path.isdir(root):
        try:
            return os.path.relpath(path, root)
        except ValueError:
            pass
    return path


def _convert_one(
    src: str,
    root: str,
    converter: DocConverter,
    stats: Stats,
    *,
    dry_run: bool,
    delete_source: bool,
    force: bool,
) -> None:
    stats.total += 1

    dst = os.path.splitext(src)[0] + ".docx"
    rel = _relative(src, root)

    if os.path.exists(dst) and not force:
        stats.skipped_existing += 1
        print(f"[ПРОПУСК] {rel}: .docx уже существует")
        return

    if dry_run:
        print(f"[ПЛАН] {rel} -> {os.path.basename(dst)}")
        return

    # Сначала пишем во временный файл рядом с результатом: существующий
    # .docx при force=True удаляется только после успешной проверки нового.
    part = dst + ".part.docx"

    try:
        try:
            if os.path.exists(part):
                os.remove(part)
        except OSError:
            pass

        converted_by_rename = False
        if file_kind(src) == "zip":
            # Расширение .doc, но содержимое уже OOXML (.docx):
            # конвертация не нужна, достаточно переименовать/скопировать.
            if not is_valid_docx(src):
                raise ConversionError(
                    "файл .doc на самом деле не документ Word "
                    "(повреждённый ZIP)"
                )
            if delete_source:
                # Источник уже проверен — атомарно переносим его на место.
                os.replace(src, dst)
            else:
                shutil.copy2(src, part)
                os.replace(part, dst)
            converted_by_rename = True
        else:
            converter.convert(src, part)
            if not is_valid_docx(part):
                raise ConversionError("полученный .docx не прошёл проверку")
            os.replace(part, dst)

        if converted_by_rename:
            stats.renamed += 1
        else:
            # Сохраняем дату изменения исходника у результата.
            try:
                shutil.copystat(src, dst)
            except OSError:
                pass
            stats.converted += 1

        if not delete_source:
            print(f"[OK] {rel} -> .docx (исходник сохранён)")
        elif converted_by_rename:
            stats.deleted += 1
            print(f"[OK] {rel} -> .docx (переименован)")
        else:
            try:
                _remove_source(src)
                stats.deleted += 1
                print(f"[OK] {rel} -> .docx (исходный .doc удалён)")
            except OSError as exc:
                # Конвертация уже успешна: не считаем файл ошибочным.
                print(f"[ВНИМАНИЕ] {rel}: .docx создан, но исходный .doc "
                      f"удалить не удалось: {exc}", file=sys.stderr)

    except Exception as exc:
        stats.failed += 1
        stats.errors.append((rel, str(exc)))
        # Убираем только недоделанный временный файл: существующий .docx
        # и исходный .doc остаются нетронутыми.
        try:
            if os.path.exists(part):
                os.remove(part)
        except OSError:
            pass
        print(f"[ОШИБКА] {rel}: {exc}", file=sys.stderr)


def _print_summary(stats: Stats, delete_source: bool) -> None:
    print()
    print(f"Всего .doc-файлов:       {stats.total}")
    print(f"Сконвертировано Word:    {stats.converted}")
    print(f"Переименовано (уже docx):{stats.renamed:>3}")
    if delete_source:
        print(f"Исходных .doc удалено:   {stats.deleted}")
    print(f"Пропущено (.docx есть):  {stats.skipped_existing}")
    print(f"Ошибок:                  {stats.failed}")

    if stats.errors:
        print("\nФайлы с ошибками:", file=sys.stderr)
        for rel, message in stats.errors:
            print(f"  - {rel}: {message}", file=sys.stderr)


# ---------------------------------------------------------------------------
# Публичный интерфейс
# ---------------------------------------------------------------------------

def convert_doc_to_docx(
    root: Optional[str] = None,
    *,
    dry_run: bool = False,
    delete_source: bool = True,
    force: bool = False,
    include_service: bool = False,
) -> Stats:
    """Конвертирует все .doc в .docx и (по умолчанию) удаляет исходники.

    :param root: каталог или отдельный файл; по умолчанию ``RPD_DIR``
    :param dry_run: только показать план, ничего не изменять
    :param delete_source: False — оставить исходные .doc после конвертации
    :param force: перезаписать уже существующий .docx
    :param include_service: обрабатывать и папки, начинающиеся с ``_``
    :return: :class:`Stats` со счётчиками и списком ошибок
    """
    root = os.path.abspath(root or RPD_DIR)
    stats = Stats()
    converter = DocConverter()

    try:
        for src in iter_doc_files(root, include_service=include_service):
            _convert_one(
                src,
                root,
                converter,
                stats,
                dry_run=dry_run,
                delete_source=delete_source,
                force=force,
            )
    finally:
        # Word должен закрыться даже при Ctrl+C или ошибке.
        converter.close()

    _print_summary(stats, delete_source)
    return stats
