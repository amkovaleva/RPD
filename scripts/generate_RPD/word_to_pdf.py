"""Конвертация РПД из Word в PDF через Microsoft Word.

Что важно для скорости на нескольких тысячах файлов:

* один экземпляр Word переиспользуется для целой пачки файлов;
* файлы всех направлений и годов конвертируются одним общим пулом;
* уже готовые PDF пропускаются, если исходник не менялся (``force=True``
  заставляет переконвертировать всё);
* число процессов можно переопределить переменной ``RPD_PDF_WORKERS``;
* если экспорт не удался, последняя попытка — печать в PDF через
  «Microsoft Print to PDF» (отключается ``RPD_PRINT_FALLBACK=0``).
"""

from __future__ import annotations

import math
import os
import shutil
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ProcessPoolExecutor, as_completed

from config import RPD_DIR
from helpers.common import (
    PDF_DIR_NAMES,
    WORD_EXTENSIONS,
    Report,
    can_use_process_pool,
    default_workers,
    is_service_name,
    is_up_to_date,
    list_year_dirs,
    output_is_pdf_ready,
    short_error,
)

__all__ = ["make_pdfs_of_rpd"]

# Константы Word COM
WD_EXPORT_FORMAT_PDF = 17       # wdExportFormatPDF
WD_EXPORT_FROM_TO = 3           # wdExportFromTo
WD_EXPORT_OPTIMIZE_FOR_PRINT = 1
WD_DO_NOT_SAVE_CHANGES = 0
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

# Последняя попытка — печать в PDF через виртуальный принтер.
PRINT_TO_PDF_PRINTER = os.environ.get(
    "RPD_PRINT_PRINTER", "Microsoft Print to PDF"
)
PRINT_TIMEOUT = 120.0           # секунд на появление PDF после печати
WD_PRINT_FROM_TO = 3            # wdPrintFromTo
WD_PRINT_DOCUMENT_CONTENT = 0   # wdPrintDocumentContent
WD_STATISTIC_PAGES = 2          # wdStatisticPages

# Сколько раз пробовать файл, прежде чем сдаться (Word иногда отвечает
# "Call was rejected by callee" при занятости).
MAX_ATTEMPTS = 3

# Процесс хранит собственный экземпляр Word между файлами.
_worker_word = None


# =============================================================================
# Word в процессе-воркере
# =============================================================================

def _create_word():
    """Создаёт новый экземпляр Word с настройками, ускоряющими работу."""
    import comtypes.client

    word = comtypes.client.CreateObject("Word.Application")

    for attr, value in (
        ("Visible", False),
        ("DisplayAlerts", 0),                    # wdAlertsNone
        ("ScreenUpdating", False),
        ("AutomationSecurity", MSO_AUTOMATION_SECURITY_FORCE_DISABLE),
    ):
        try:
            setattr(word, attr, value)
        except Exception:
            pass

    options = (
        ("SaveInterval", 0),
        ("BackgroundSave", False),
        ("ConfirmConversions", False),
        ("DoNotPromptForConvert", True),
        ("UpdateLinksAtOpen", False),
        ("CheckGrammarAsYouType", False),
        ("CheckSpellingAsYouType", False),
        ("WarnBeforeSavingPrintingSendingMarkup", False),
    )
    for name, value in options:
        try:
            setattr(word.Options, name, value)
        except Exception:
            pass

    return word


def _get_worker_word():
    global _worker_word
    if _worker_word is None:
        _worker_word = _create_word()
    return _worker_word


def _quit_worker_word():
    """Закрывает Word, чтобы не оставлять висящие WINWORD.EXE."""
    global _worker_word
    word, _worker_word = _worker_word, None
    if word is None:
        return
    try:
        # Без этого Quit может зависнуть на модальном окне.
        word.DisplayAlerts = 0
    except Exception:
        pass
    try:
        word.Quit()
    except Exception:
        pass


# =============================================================================
# Конвертация одного файла
# =============================================================================

def _open_document(word, file_path, read_only=True):
    return word.Documents.Open(
        os.path.abspath(file_path),
        ReadOnly=read_only,
        AddToRecentFiles=False,
        ConfirmConversions=False,
        # Пустые пароли не дают Word показать диалог запроса пароля.
        PasswordDocument="",
        WritePasswordDocument="",
        PasswordTemplate="",
    )


def _document_pages(doc):
    pages = int(doc.ComputeStatistics(WD_STATISTIC_PAGES))
    if pages <= 0:
        raise RuntimeError("Word не смог определить число страниц")
    return pages


def _export_range(word, file_path, out_file, with_first_page):
    """Обычный экспорт диапазона страниц.

    ``with_first_page=True`` — начиная с первой страницы (Word-файлы РПД
    не содержат титула). ``False`` — пропустить первую страницу.
    """
    doc = _open_document(word, file_path)
    try:
        pages = _document_pages(doc)
        first_page = 1 if with_first_page else 2
        if pages < first_page:
            raise RuntimeError(f"в документе только {pages} страниц(ы)")

        doc.ExportAsFixedFormat(
            OutputFileName=os.path.abspath(out_file),
            ExportFormat=WD_EXPORT_FORMAT_PDF,
            Range=WD_EXPORT_FROM_TO,
            From=first_page,
            To=pages,
            OpenAfterExport=False,
            OptimizeFor=WD_EXPORT_OPTIMIZE_FOR_PRINT,
            CreateBookmarks=0,
            DocStructureTags=False,
            BitmapMissingFonts=False,
            UseISO19005_1=False,
        )
    finally:
        try:
            doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        except Exception:
            pass


def _export_full(word, file_path, out_file, method="export"):
    """Экспортирует документ целиком (страницы не обрезаются).

    ``method``: ``export`` — ExportAsFixedFormat, ``saveas`` — SaveAs2.
    """
    doc = _open_document(word, file_path, read_only=(method != "saveas"))
    try:
        if method == "saveas":
            doc.SaveAs2(os.path.abspath(out_file), FileFormat=WD_EXPORT_FORMAT_PDF)
        else:
            doc.ExportAsFixedFormat(
                OutputFileName=os.path.abspath(out_file),
                ExportFormat=WD_EXPORT_FORMAT_PDF,
                Range=0,                # wdExportAllDocument
                OpenAfterExport=False,
                OptimizeFor=WD_EXPORT_OPTIMIZE_FOR_PRINT,
                CreateBookmarks=0,
                DocStructureTags=False,
                BitmapMissingFonts=False,
                UseISO19005_1=False,
            )
    finally:
        try:
            doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        except Exception:
            pass


def _is_word_crash(exc):
    """Word упал целиком (RPC_S_CALL_FAILED / RPC_S_SERVER_UNAVAILABLE)."""
    hresult = getattr(exc, "hresult", None)
    if hresult is None and exc.args and isinstance(exc.args[0], int):
        hresult = exc.args[0]
    return hresult in (-2147023170, -2147023174)


def _drop_first_page(src_pdf, out_file):
    """Удаляет первую страницу PDF (PyMuPDF)."""
    try:
        import pymupdf as fitz  # PyMuPDF >= 1.24
    except ImportError:
        try:
            import fitz  # PyMuPDF < 1.24
        except ImportError as exc:
            raise RuntimeError("PyMuPDF не установлен (pip install PyMuPDF)") from exc

    doc = fitz.open(src_pdf)
    part = out_file + ".part.pdf"
    try:
        if doc.page_count < 2:
            raise RuntimeError(f"в PDF только {doc.page_count} страниц(ы)")
        doc.delete_page(0)
        doc.save(part, garbage=3, deflate=True)
    except Exception:
        _remove_file(part)
        raise
    finally:
        doc.close()

    os.replace(part, out_file)


def _work_dir_for(out_file):
    """Временный каталог рядом с результатом — чтобы move не шёл между дисками."""
    return tempfile.mkdtemp(
        prefix=".rpd_pdf_",
        dir=os.path.dirname(os.path.abspath(out_file)) or ".",
    )


def _full_export_then_crop(file_path, out_file, with_first_page, method):
    work_dir = _work_dir_for(out_file)
    try:
        tmp_pdf = os.path.join(work_dir, "full.pdf")
        word = _get_worker_word()
        _export_full(word, file_path, tmp_pdf, method=method)
        _quit_worker_word()

        if with_first_page:
            _remove_file(out_file)
            os.replace(tmp_pdf, out_file)
        else:
            _drop_first_page(tmp_pdf, out_file)
    finally:
        _quit_worker_word()
        shutil.rmtree(work_dir, ignore_errors=True)


def _remove_owner_file(path):
    """Удаляет устаревший ``~$``-файл, который Word считает блокировкой."""
    folder, name = os.path.split(path)
    candidates = {os.path.join(folder, "~$" + name)}
    if len(name) > 2:
        candidates.add(os.path.join(folder, "~$" + name[2:]))
    for candidate in candidates:
        try:
            if os.path.isfile(candidate):
                os.remove(candidate)
        except OSError:
            pass


def _remove_file(path):
    try:
        os.remove(path)
    except OSError:
        pass


def _print_fallback_enabled():
    """Разрешена ли печать в PDF (по умолчанию да)."""
    raw = os.environ.get("RPD_PRINT_FALLBACK", "1").strip().lower()
    return raw not in ("0", "false", "no", "off")


def _wait_for_pdf(path, timeout):
    """Ждёт появления корректного PDF после печати."""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if output_is_pdf_ready(path):
            return True
        time.sleep(0.5)
    return output_is_pdf_ready(path)


def _configure_print(word):
    """Гасит диалоги Word, из-за которых ``PrintOut`` может зависнуть."""
    for attr, value in (
        ("Visible", False),
        ("DisplayAlerts", 0),           # wdAlertsNone
        ("ScreenUpdating", False),
    ):
        try:
            setattr(word, attr, value)
        except Exception:
            pass

    for name, value in (
        ("PrintBackground", False),
        ("WarnBeforeSavingPrintingSendingMarkup", False),
    ):
        try:
            setattr(word.Options, name, value)
        except Exception:
            pass


def _print_with_word(word, file_path, out_file, with_first_page):
    """Печатает документ через уже созданный экземпляр Word."""
    _configure_print(word)

    try:
        word.ActivePrinter = PRINT_TO_PDF_PRINTER
    except Exception as exc:
        raise RuntimeError(
            f"принтер «{PRINT_TO_PDF_PRINTER}» недоступен: "
            f"{short_error(exc)}"
        ) from exc

    doc = _open_document(word, file_path)
    try:
        doc.Repaginate()
        pages = _document_pages(doc)
        first_page = 1 if with_first_page else 2
        if pages < first_page:
            raise RuntimeError(f"в документе только {pages} страниц(ы)")

        _remove_file(out_file)
        doc.PrintOut(
            Background=False,
            Range=WD_PRINT_FROM_TO,
            From=str(first_page),
            To=str(pages),
            Item=WD_PRINT_DOCUMENT_CONTENT,
            PrintToFile=True,
            OutputFileName=os.path.abspath(out_file),
        )
    finally:
        try:
            doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        except Exception:
            pass

    if not _wait_for_pdf(out_file, PRINT_TIMEOUT):
        _remove_file(out_file)
        raise RuntimeError(
            f"PDF не появился за {PRINT_TIMEOUT:.0f} с после печати"
        )


def _print_worker(file_path, out_file, with_first_page):
    """Печать в отдельном процессе (запускается через ``python -c``)."""
    try:
        word = _get_worker_word()
        _print_with_word(word, file_path, out_file, with_first_page)
    finally:
        _quit_worker_word()


def _print_to_pdf(file_path, out_file, with_first_page):
    """Печатает документ в PDF через «Microsoft Print to PDF».

    Печать выполняется в отдельном процессе: если драйвер принтера всё же
    покажет диалог, родительский воркер не зависнет навсегда — процесс
    будет остановлен по таймауту.
    """
    script_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    code = (
        "import sys; "
        "from generate_RPD.word_to_pdf import _print_worker; "
        "_print_worker(sys.argv[1], sys.argv[2], sys.argv[3] == '1')"
    )
    command = [
        sys.executable,
        "-c",
        code,
        os.path.abspath(file_path),
        os.path.abspath(out_file),
        "1" if with_first_page else "0",
    ]
    creationflags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW

    process = subprocess.Popen(
        command,
        cwd=script_dir,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        creationflags=creationflags,
    )
    try:
        stdout, stderr = process.communicate(timeout=PRINT_TIMEOUT + 30)
    except subprocess.TimeoutExpired as exc:
        # Зависший Word мог открыть диалог принтера. Убиваем всё дерево
        # процессов, иначе WINWORD.EXE останется висеть в системе.
        _kill_process_tree(process.pid)
        try:
            process.communicate(timeout=10)
        except Exception:
            pass
        # Печать могла успеть завершиться, а завис только Word при выходе.
        if output_is_pdf_ready(out_file):
            return
        _remove_file(out_file)
        raise RuntimeError(
            f"печать не завершилась за {PRINT_TIMEOUT + 30:.0f} с"
        ) from exc

    if process.returncode != 0:
        _remove_file(out_file)
        message = (stderr or stdout or "").strip()
        raise RuntimeError(
            f"печать завершилась с кодом {process.returncode}: "
            f"{short_error(RuntimeError(message), limit=300)}"
        )


def _kill_process_tree(pid):
    """Принудительно завершает процесс и его потомков."""
    if os.name != "nt":
        try:
            os.kill(pid, 9)
        except OSError:
            pass
        return

    try:
        subprocess.run(
            ["taskkill", "/PID", str(pid), "/T", "/F"],
            capture_output=True,
            timeout=20,
            creationflags=0x08000000,  # CREATE_NO_WINDOW
        )
    except (OSError, subprocess.SubprocessError):
        pass


def _convert_one(task):
    """Конвертирует один файл. Выполняется в процессе-воркере.

    :return: (путь_к_исходнику, успех, текст_ошибки, секунды)
    """
    file_path, out_file, with_first_page = task
    _remove_owner_file(file_path)
    started = time.perf_counter()
    errors = []

    def elapsed():
        return time.perf_counter() - started

    def succeeded():
        return output_is_pdf_ready(out_file)

    # --- 1. Обычный экспорт (с повторами при занятости Word) ---------------
    for attempt in range(MAX_ATTEMPTS):
        try:
            word = _get_worker_word()
            _export_range(word, file_path, out_file, with_first_page)
            if succeeded():
                return (file_path, True, None, elapsed())
            raise RuntimeError("PDF не создан или повреждён")
        except Exception as exc:
            errors.append(f"export#{attempt + 1}: {short_error(exc)}")
            _quit_worker_word()
            _remove_file(out_file)
            if _is_word_crash(exc):
                break

        if attempt + 1 < MAX_ATTEMPTS:
            time.sleep(1.0 + attempt)

    print(f"!!! WORD {_display_path(file_path)}: обычный экспорт не удался, "
          f"пробую альтернативный экспорт...", flush=True)

    # --- 2. Альтернативный экспорт: целиком + удаление первой страницы -----
    for method in ("export", "saveas"):
        try:
            _full_export_then_crop(file_path, out_file, with_first_page, method)
            if succeeded():
                print(f"WORD {_display_path(file_path)}: сделан альтернативный "
                      f"экспорт и обрезка первой страницы ({method})", flush=True)
                return (file_path, True, None, elapsed())
            raise RuntimeError("PDF не создан или повреждён")
        except Exception as exc:
            errors.append(f"{method}: {short_error(exc)}")
            _remove_file(out_file)

    # --- 3. Печать в PDF через «Microsoft Print to PDF» --------------------
    if _print_fallback_enabled():
        try:
            _print_to_pdf(file_path, out_file, with_first_page)
            if succeeded():
                print(f"WORD {_display_path(file_path)}: напечатан в PDF "
                      f"({PRINT_TO_PDF_PRINTER})", flush=True)
                return (file_path, True, None, elapsed())
            raise RuntimeError("PDF не создан или повреждён")
        except Exception as exc:
            errors.append(f"print: {short_error(exc)}")
            _remove_file(out_file)
        finally:
            _quit_worker_word()

    return (file_path, False, " | ".join(errors), elapsed())


def _display_path(path):
    try:
        rel = os.path.relpath(path, RPD_DIR)
    except ValueError:
        return path
    return path if rel.startswith("..") else rel


def _convert_chunk(tasks):
    """Обрабатывает пачку файлов одним экземпляром Word."""
    results = []
    try:
        for task in tasks:
            try:
                result = _convert_one(task)
            except Exception as exc:
                result = (task[0], False,
                          f"unexpected: {short_error(exc)}", 0.0)
            results.append(result)

            file_path, ok, err, seconds = result
            if ok:
                print(f"WORD {_display_path(file_path)} -> pdf ({seconds:.1f}s)", flush=True)
            else:
                print(f"==============WORD  {_display_path(file_path)} не удалось {err}!",
                      flush=True)
    finally:
        _quit_worker_word()
    return results


# =============================================================================
# Сбор задач и запуск пула
# =============================================================================

# Служебные файлы, которые Windows и Word оставляют рядом с PDF.
_SYSTEM_FILE_NAMES = {
    "desktop.ini",
    "thumbs.db",
    "ehthumbs.db",
    ".ds_store",
}
_SERVICE_SUFFIXES = (".part.pdf", ".crdownload")


def _cleanup_dir(directory, label):
    """Убирает служебные файлы, оставшиеся после работы Word.

    Удаляются только ``~``-файлы Word (``~$...``, ``~WRL*.tmp``),
    недописанные PDF, временные каталоги конвертации и системные файлы.
    Обычные ``*.tmp`` не трогаются.
    """
    try:
        with os.scandir(directory) as it:
            entries = list(it)
    except OSError:
        return

    removed = 0
    for entry in entries:
        name = entry.name
        lower = name.lower()
        try:
            if entry.is_dir(follow_symlinks=False):
                if name.startswith(".rpd_pdf_"):
                    shutil.rmtree(entry.path, ignore_errors=True)
                    removed += 1
                continue
        except OSError:
            continue

        if (lower in _SYSTEM_FILE_NAMES
                or name.startswith("~")
                or lower.endswith(_SERVICE_SUFFIXES)):
            try:
                os.remove(entry.path)
                removed += 1
            except OSError:
                pass

    if removed:
        print(f"{label}: очищено служебных файлов {removed} в "
              f"{_display_path(directory)}", flush=True)


def _clear_pdf_dirs(year_path):
    """Удаляет папки с готовыми PDF (при ``force=True``)."""
    for name in PDF_DIR_NAMES:
        path = os.path.join(year_path, name)
        if os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)


def _collect_tasks(input_dir, output_dir, with_first_page=True, force=False,
                   prepare=True):
    """Собирает задачи конвертации и копирования PDF.

    Для одного базового имени выбирается один источник: Word-файл имеет
    приоритет над готовым PDF. Если Word-файлов несколько, берётся самый
    свежий (при равном mtime — ``.docx``). Это не даёт старому PDF
    «победить» свежий ``.docx`` из-за порядка обхода каталога.

    :return: ``(tasks, copies)``, где task = (src, dst, with_first_page),
        copy = (src_pdf, dst_pdf).
    """
    tasks = []
    copies = []

    if prepare:
        os.makedirs(output_dir, exist_ok=True)
        _cleanup_dir(output_dir, "PDF")

    sources = {}
    with os.scandir(input_dir) as entries:
        for entry in entries:
            try:
                if entry.is_dir():
                    continue
            except OSError:
                continue

            name = entry.name
            if is_service_name(name):
                continue

            base, ext = os.path.splitext(name)
            ext = ext.lower()
            out_file = os.path.join(output_dir, base + ".pdf")

            if ext in WORD_EXTENSIONS:
                bucket = sources.setdefault(base, {})
                previous = bucket.get("word")
                try:
                    mtime = entry.stat().st_mtime
                except OSError:
                    mtime = 0.0
                if (previous is None
                        or mtime > previous[2]
                        or (mtime == previous[2] and ext == ".docx")):
                    bucket["word"] = (entry.path, out_file, mtime, ext)
            elif ext == ".pdf":
                sources.setdefault(base, {})["pdf"] = (entry.path, out_file)

    for base in sorted(sources):
        chosen = sources[base]
        if "word" in chosen:
            src, out_file = chosen["word"][:2]
            if force or not is_up_to_date(src, out_file):
                tasks.append((src, out_file, with_first_page))
        elif "pdf" in chosen:
            src, out_file = chosen["pdf"]
            if force or not is_up_to_date(src, out_file):
                copies.append((src, out_file))

    return tasks, copies


def _copy_pdfs(copies):
    """Копирует готовые PDF, сохраняя дату изменения исходника."""
    done = 0
    for src, dst in copies:
        try:
            os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
            shutil.copy2(src, dst)
            done += 1
        except OSError as exc:
            print(f"==============PDF  {_display_path(src)} не удалось "
                  f"скопировать: {short_error(exc)}!", flush=True)
    if done:
        print(f"PDF: скопировано {done} файл(ов)", flush=True)


def _split_into_chunks(tasks, workers):
    chunk_count = max(1, min(len(tasks), workers * 4))
    size = math.ceil(len(tasks) / chunk_count)
    return [tasks[i:i + size] for i in range(0, len(tasks), size)]


def _run_batch(tasks, workers):
    """Один проход конвертации. Возвращает (результаты, был_ли_сбой_процесса)."""
    chunks = _split_into_chunks(tasks, workers)
    results = []
    crashed = False

    with ProcessPoolExecutor(max_workers=min(workers, len(chunks))) as executor:
        future_to_chunk = {
            executor.submit(_convert_chunk, chunk): chunk for chunk in chunks
        }
        for future in as_completed(future_to_chunk):
            chunk = future_to_chunk[future]
            try:
                results.extend(future.result())
            except Exception as exc:
                crashed = True
                print(f"!!! процесс конвертации упал: {exc}")
                results.extend(
                    (path, False, f"worker crash: {exc}", 0.0)
                    for path, _, _ in chunk
                )

    return results, crashed


def _run_tasks(tasks, workers=None):
    """Конвертирует задачи пулом процессов. Возвращает :class:`Report`."""
    report = Report()
    if not tasks:
        return report

    started = time.perf_counter()
    workers = max(1, min(workers or default_workers("RPD_PDF_WORKERS"),
                         len(tasks)))
    print(f"WORD: файлов к конвертации {len(tasks)}, процессов {workers}",
          flush=True)

    if not can_use_process_pool():
        print("WORD: пул процессов недоступен (нет защиты __main__), "
              "работаю последовательно", flush=True)
        results = _convert_chunk(tasks)
    else:
        results, crashed = _run_batch(tasks, workers)

        # Второй проход нужен только если упал сам процесс-воркер.
        if crashed:
            retry = [t for t in tasks if not output_is_pdf_ready(t[1])]
            if retry:
                print(f"Повторная конвертация: {len(retry)} файл(ов)")
                second, _ = _run_batch(retry, max(1, workers // 2))
                results.extend(second)

    errors = {}
    for path, ok, err, _ in results:
        if not ok:
            errors[path] = err

    failed = []
    for task in tasks:
        if not output_is_pdf_ready(task[1]):
            failed.append((task[0], errors.get(task[0], "PDF не создан")))

    report.ok = len(tasks) - len(failed)
    report.failed = len(failed)
    report.errors = failed
    report.seconds = time.perf_counter() - started

    print()
    print(f"WORD: сконвертировано {report.ok}, ошибок {report.failed}, "
          f"время {report.seconds / 60:.1f} мин")
    if report.errors:
        print("Файлы с ошибками:")
        for path, err in report.errors:
            print(f"  - {_display_path(path)}: {err}")

    return report


# =============================================================================
# Публичный интерфейс
# =============================================================================

def make_pdfs_of_rpd(specs=None, years=None, workers=None, force=False,
                     with_first_page=True, dry_run=False):
    """Конвертирует РПД всех (или указанных) направлений в PDF.

    Word-файлы РПД не содержат титула, поэтому в PDF попадают все
    страницы; титул добавляет ``make_whole_rpds``.

    :param specs: коды направлений; по умолчанию все из SPEC_CODES
    :param years: годы приёма (строка, число или список); по умолчанию все
    :param workers: число процессов с Word; по умолчанию 1-8
    :param force: True — очистить папки ``pdf`` и переконвертировать всё
    :param with_first_page: False — пропустить первую страницу
    :param dry_run: True — только показать план, ничего не менять
    :return: :class:`Report` с числом успешных и неудачных файлов
    """
    if specs is None:
        from helpers.constants import SPEC_CODES
        specs = SPEC_CODES
    elif isinstance(specs, str):
        specs = [specs]

    all_tasks = []
    all_copies = []
    year_paths = []
    for spec_code in specs:
        oop_path = os.path.join(RPD_DIR, spec_code)
        if not os.path.isdir(oop_path):
            print(f"!!! НЕТ ООП {spec_code} в папке {RPD_DIR}")
            continue

        print(f"Специализация {spec_code}")

        for year_path in list_year_dirs(oop_path, years):
            year_paths.append(year_path)
            output_dir = os.path.join(year_path, "pdf")
            try:
                tasks, copies = _collect_tasks(
                    year_path, output_dir,
                    with_first_page=with_first_page,
                    force=force,
                    prepare=not dry_run,
                )
            except OSError as exc:
                print(f"!!! {_display_path(year_path)}: {short_error(exc)}")
                continue
            all_tasks.extend(tasks)
            all_copies.extend(copies)

    if dry_run:
        print(f"План: {len(all_tasks)} конвертаций, "
              f"{len(all_copies)} копирований PDF; force={force}")
        return Report()

    # Только теперь, когда задачи собраны, можно удалять старые PDF.
    if force:
        for year_path in year_paths:
            _clear_pdf_dirs(year_path)
            # Word и копирование должны куда-то писать результат.
            os.makedirs(os.path.join(year_path, "pdf"), exist_ok=True)

    try:
        _copy_pdfs(all_copies)
        return _run_tasks(all_tasks, workers)
    finally:
        for year_path in year_paths:
            _cleanup_dir(os.path.join(year_path, "pdf"), "PDF")
            _cleanup_dir(year_path, "WORD")
