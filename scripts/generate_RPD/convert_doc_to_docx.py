#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Конвертирует рабочие программы из старого формата .doc в .docx
и удаляет исходный .doc только после успешной проверки результата.

Структура каталогов ожидается такой же, как у РПД:

    <root>/
        010302_03/          <- код направления
            2023/           <- год приёма
                *.doc
                *.docx
            ...
        _Титулы/            <- служебные папки (начинаются с "_") пропускаются

Использование:
    pip install pywin32
    python convert_doc_to_docx.py --root "D:\\РПД\\RPD\\РПД"

Полезные режимы:
    --dry-run        только показать, что будет сделано, ничего не менять
    --no-delete      конвертировать, но оставить исходные .doc
    --force          перезаписать уже существующий .docx
    --include-service  не пропускать папки, начинающиеся с "_"

Конвертация выполняется через Microsoft Word (pywin32). Если Word
недоступен, скрипт автоматически пробует LibreOffice (soffice в PATH).
Исходный файл удаляется только если полученный .docx:

    * существует и не пуст;
    * является корректным ZIP-контейнером;
    * содержит word/document.xml.

Если проверка не прошла, .doc остаётся на месте, а неудачный .docx
удаляется, чтобы не оставлять мусор.
"""

from __future__ import annotations

import argparse
import os
import shutil
import stat
import subprocess
import sys
import tempfile
import time
import uuid
import zipfile
from dataclasses import dataclass, field
from typing import Iterator, List, Optional, Tuple

# ---------------------------------------------------------------------------
# Проверка результата
# ---------------------------------------------------------------------------

MIN_DOCX_SIZE = 1024  # байт; пустой/битый docx заведомо меньше


def _file_kind(path: str) -> str:
    """Определяет реальный формат файла по сигнатуре, а не по расширению."""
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


def is_valid_docx(path: str) -> bool:
    """Проверяет, что файл — читаемый OOXML-документ Word."""
    try:
        if not os.path.isfile(path) or os.path.getsize(path) < MIN_DOCX_SIZE:
            return False
        if _file_kind(path) != "zip":
            return False
        with zipfile.ZipFile(path) as archive:
            if "word/document.xml" not in archive.namelist():
                return False
            # Проверяем целостность всех записей архива.
            return archive.testzip() is None
    except (OSError, zipfile.BadZipFile):
        return False


# ---------------------------------------------------------------------------
# Конвертер
# ---------------------------------------------------------------------------

class ConversionError(RuntimeError):
    pass


class DocConverter:
    """Конвертирует .doc в .docx через Word, при неудаче — через LibreOffice."""

    def __init__(self, timeout: int = 180) -> None:
        self._word = None
        self._word_unavailable = False
        self._tmpdir: Optional[str] = None
        self._timeout = timeout

    # -- инфраструктура ------------------------------------------------------

    def _ensure_tmpdir(self) -> str:
        if self._tmpdir is None:
            self._tmpdir = tempfile.mkdtemp(prefix="rpd_convert_")
        return self._tmpdir

    def _ensure_word(self):
        if self._word is not None:
            return
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:
            raise ConversionError(
                "pywin32 не установлен (pip install pywin32)"
            ) from exc

        self._word = win32com.client.DispatchEx("Word.Application")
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

    # -- Word ----------------------------------------------------------------

    def _convert_with_word(self, src: str, dst: str) -> None:
        self._ensure_word()

        last_error: Optional[Exception] = None
        for attempt in range(3):
            try:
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
                time.sleep(1.0 + attempt)

        raise ConversionError(f"Word не смог конвертировать файл: {last_error}")

    # -- LibreOffice ---------------------------------------------------------

    def _convert_with_libreoffice(self, src: str, dst: str) -> None:
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise ConversionError("LibreOffice не найден в PATH")

        outdir = os.path.join(self._ensure_tmpdir(), "lo_" + uuid.uuid4().hex)
        os.makedirs(outdir, exist_ok=True)

        try:
            completed = subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--norestore",
                    "--convert-to",
                    "docx",
                    "--outdir",
                    outdir,
                    os.path.abspath(src),
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=self._timeout,
            )
        except Exception as exc:
            raise ConversionError(f"LibreOffice не запустился: {exc}") from exc

        if completed.returncode != 0:
            message = completed.stderr.decode("utf-8", errors="replace")[:500]
            raise ConversionError(
                f"LibreOffice завершился с ошибкой ({completed.returncode}): {message}"
            )

        produced = os.path.join(
            outdir, os.path.splitext(os.path.basename(src))[0] + ".docx"
        )
        if not os.path.exists(produced):
            candidates = [
                name for name in os.listdir(outdir) if name.lower().endswith(".docx")
            ]
            if not candidates:
                raise ConversionError("LibreOffice не создал .docx")
            produced = os.path.join(outdir, candidates[0])

        shutil.move(produced, dst)

    # -- публичный интерфейс -------------------------------------------------

    def convert(self, src: str, dst: str) -> None:
        """Конвертирует src в dst. Бросает ConversionError при неудаче."""
        word_error: Optional[ConversionError] = None

        if not self._word_unavailable:
            try:
                self._convert_with_word(src, dst)
                return
            except Exception as exc:
                word_error = exc  # type: ignore[assignment]
                # Если Word даже не запустился — дальше его не пробуем.
                if self._word is None:
                    self._word_unavailable = True

        try:
            self._convert_with_libreoffice(src, dst)
        except Exception as libre_error:
            raise ConversionError(
                f"Word: {word_error}; LibreOffice: {libre_error}"
            ) from libre_error

    def close(self) -> None:
        if self._word is not None:
            try:
                self._word.Quit()
            except Exception:
                pass
            self._word = None
        if self._tmpdir is not None:
            shutil.rmtree(self._tmpdir, ignore_errors=True)
            self._tmpdir = None


# ---------------------------------------------------------------------------
# Обход файлов
# ---------------------------------------------------------------------------

def iter_doc_files(root: str, include_service: bool = False) -> Iterator[str]:
    """Перебирает файлы .doc, пропуская временные и служебные каталоги."""
    if os.path.isfile(root):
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


# ---------------------------------------------------------------------------
# Удаление исходника
# ---------------------------------------------------------------------------

def _remove_source(path: str) -> None:
    try:
        os.chmod(path, stat.S_IWRITE)
    except OSError:
        pass
    os.remove(path)


# ---------------------------------------------------------------------------
# main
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


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Конвертирует .doc в .docx и удаляет исходный .doc."
    )
    parser.add_argument(
        "--root",
        default=r"D:\YandexDisk\Аннотации на доработку 2022-23\РПД\РПД по годам приема",
        help="Каталог или отдельный файл (по умолчанию: D:\\РПД\\RPD\\РПД)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="только показать план, ничего не изменять",
    )
    parser.add_argument(
        "--no-delete",
        action="store_true",
        help="не удалять исходные .doc после конвертации",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="перезаписать уже существующий .docx",
    )
    parser.add_argument(
        "--include-service",
        action="store_true",
        help='обрабатывать и папки, начинающиеся с "_" (например, _Титулы)',
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=180,
        help="таймаут одной конвертации LibreOffice, секунд (по умолчанию 180)",
    )
    args = parser.parse_args()

    root = os.path.abspath(args.root)
    stats = Stats()
    converter = DocConverter(timeout=args.timeout)

    try:
        for src in iter_doc_files(root, include_service=args.include_service):
            stats.total += 1

            dst = os.path.splitext(src)[0] + ".docx"
            rel = os.path.relpath(src, root) if os.path.isdir(root) else src

            if os.path.exists(dst) and not args.force:
                stats.skipped_existing += 1
                print(f"[ПРОПУСК] {rel}: .docx уже существует")
                continue

            if args.dry_run:
                print(f"[ПЛАН] {rel} -> {os.path.basename(dst)}")
                continue

            try:
                if os.path.exists(dst):
                    os.remove(dst)  # при --force

                converted_by_rename = False
                if _file_kind(src) == "zip":
                    # Расширение .doc, но содержимое уже OOXML (.docx):
                    # конвертация не нужна, достаточно переименовать/копировать.
                    if not is_valid_docx(src):
                        raise ConversionError(
                            "файл .doc на самом деле не документ Word (повреждённый ZIP)"
                        )
                    if args.no_delete:
                        shutil.copy2(src, dst)
                    else:
                        os.replace(src, dst)
                    converted_by_rename = True
                else:
                    converter.convert(src, dst)

                if not is_valid_docx(dst):
                    raise ConversionError("полученный .docx не прошёл проверку")

                if converted_by_rename:
                    stats.renamed += 1
                else:
                    # Сохраняем дату изменения исходника у результата.
                    try:
                        shutil.copystat(src, dst)
                    except OSError:
                        pass
                    stats.converted += 1

                if args.no_delete:
                    print(f"[OK] {rel} -> .docx (исходник сохранён)")
                elif converted_by_rename:
                    stats.deleted += 1
                    print(f"[OK] {rel} -> .docx (переименован)")
                else:
                    _remove_source(src)
                    stats.deleted += 1
                    print(f"[OK] {rel} -> .docx (исходный .doc удалён)")

            except Exception as exc:
                stats.failed += 1
                stats.errors.append((rel, str(exc)))
                # Не оставляем после себя недоделанный .docx.
                try:
                    if os.path.exists(dst) and not is_valid_docx(dst):
                        os.remove(dst)
                except OSError:
                    pass
                print(f"[ОШИБКА] {rel}: {exc}", file=sys.stderr)

    except KeyboardInterrupt:
        print("\nПрервано пользователем.", file=sys.stderr)
        return 130
    finally:
        converter.close()

    print()
    print(f"Всего .doc-файлов:       {stats.total}")
    print(f"Сконвертировано Word:    {stats.converted}")
    print(f"Переименовано (уже docx):{stats.renamed:>3}")
    if not args.no_delete:
        print(f"Исходных .doc удалено:   {stats.deleted}")
    print(f"Пропущено (.docx есть):  {stats.skipped_existing}")
    print(f"Ошибок:                  {stats.failed}")

    if stats.errors:
        print("\nФайлы с ошибками:", file=sys.stderr)
        for rel, message in stats.errors:
            print(f"  - {rel}: {message}", file=sys.stderr)

    return 1 if stats.failed else 0


raise SystemExit(main())
