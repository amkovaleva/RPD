"""Конвертация РПД из Word в PDF через Microsoft Word.

Что важно для скорости на нескольких тысячах файлов:

* один экземпляр Word переиспользуется для целой пачки файлов, а не
  создаётся заново на каждый файл (запуск Word — это 1-3 секунды на файл);
* файлы всех направлений и годов конвертируются одним общим пулом
  процессов (раньше на каждый год создавался отдельный пул из 1 воркера);
* уже готовые PDF пропускаются, если исходник не менялся (``force=True``
  заставляет переконвертировать всё);
* число процессов можно переопределить переменной окружения
  ``RPD_PDF_WORKERS``;
* если экспорт не удался, последняя попытка — печать в PDF через
  «Microsoft Print to PDF» (отключается ``RPD_PRINT_FALLBACK=0``).
"""

import math
import os
import shutil
import tempfile
import time
from concurrent.futures import ProcessPoolExecutor, as_completed

from config import RPD_DIR

__all__ = [
    "make_pdfs_of_rpd",
]

WORD_EXTENSIONS = (".doc", ".docx", ".rtf")

# Константы Word COM
WD_EXPORT_FORMAT_PDF = 17       # wdExportFormatPDF
WD_EXPORT_FROM_TO = 3           # wdExportFromTo
WD_EXPORT_OPTIMIZE_FOR_PRINT = 1
WD_DO_NOT_SAVE_CHANGES = 0
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

# Последняя попытка — печать в PDF через виртуальный принтер.
PRINT_TO_PDF_PRINTER = "Microsoft Print to PDF"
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


def _export_range(word, file_path, out_file, with_first_page):
    """Обычный экспорт диапазона страниц.

    ``with_first_page=True`` — начиная с первой страницы (Word-файлы РПД
    не содержат титула). ``False`` — пропустить первую страницу.
    """
    doc = _open_document(word, file_path)
    try:
        doc.ExportAsFixedFormat(
            OutputFileName=os.path.abspath(out_file),
            ExportFormat=WD_EXPORT_FORMAT_PDF,
            Range=WD_EXPORT_FROM_TO,
            From=(1 if with_first_page else 2),
            To=10 ** 5,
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
    Второй путь иногда срабатывает там, где первый роняет Word.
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


def _short_error(exc):
    text = " ".join(str(exc).split())
    if len(text) > 160:
        text = text[:157] + "..."
    return f"{type(exc).__name__}: {text}"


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
        if _output_is_ready(path):
            return True
        time.sleep(0.5)
    return _output_is_ready(path)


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


def _print_to_pdf(file_path, out_file, with_first_page):
    """Печатает документ в PDF через «Microsoft Print to PDF».

    Последняя попытка, когда ExportAsFixedFormat и SaveAs2 не сработали.
    Порт ``... on PORTPROMPT:`` намеренно не используется: именно он
    вызывает диалог сохранения, который блокирует COM-вызов. Если
    принтер недоступен, честно возвращаем ошибку, а не подвешиваем воркер.
    """
    word = _get_worker_word()
    _configure_print(word)

    try:
        word.ActivePrinter = PRINT_TO_PDF_PRINTER
    except Exception as exc:
        raise RuntimeError(
            f"принтер «{PRINT_TO_PDF_PRINTER}» недоступен: "
            f"{_short_error(exc)}"
        ) from exc

    doc = _open_document(word, file_path)
    try:
        doc.Repaginate()
        pages = int(doc.ComputeStatistics(WD_STATISTIC_PAGES))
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


def _convert_one(task):
    """Конвертирует один файл. Выполняется в процессе-воркере.

    Сначала обычный экспорт диапазона, затем альтернативный экспорт:
    весь документ целиком с обрезкой первой страницы, затем печать
    в PDF через виртуальный принтер.

    :return: (путь_к_исходнику, успех, текст_ошибки, секунды)
    """
    file_path, out_file, with_first_page = task
    _remove_owner_file(file_path)
    started = time.perf_counter()
    errors = []

    def elapsed():
        return time.perf_counter() - started

    # --- 1. Обычный экспорт (с повторами при занятости Word) ---------------
    for attempt in range(MAX_ATTEMPTS):
        try:
            word = _get_worker_word()
            _export_range(word, file_path, out_file, with_first_page)
            return (file_path, True, None, elapsed())
        except Exception as exc:
            errors.append(f"export#{attempt + 1}: {_short_error(exc)}")
            _quit_worker_word()
            _remove_file(out_file)
            # Word именно упал (а не был занят) — повторять бессмысленно,
            # сразу переходим к альтернативному экспорту.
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
            print(f"WORD {_display_path(file_path)}: сделан альтернативный "
                  f"экспорт и обрезка первой страницы ({method})", flush=True)
            return (file_path, True, None, elapsed())
        except Exception as exc:
            errors.append(f"{method}: {_short_error(exc)}")
            _remove_file(out_file)

    # --- 3. Печать в PDF через «Microsoft Print to PDF» --------------------
    if _print_fallback_enabled():
        try:
            _print_to_pdf(file_path, out_file, with_first_page)
            print(f"WORD {_display_path(file_path)}: напечатан в PDF "
                  f"({PRINT_TO_PDF_PRINTER})", flush=True)
            return (file_path, True, None, elapsed())
        except Exception as exc:
            errors.append(f"print: {_short_error(exc)}")
            _remove_file(out_file)
        finally:
            # После печати Word лучше пересоздать: активный принтер и
            # состояние документа могли измениться.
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
                # Не даём одному файлу уронить всю пачку.
                result = (task[0], False,
                          f"unexpected: {_short_error(exc)}", 0.0)
            results.append(result)

            file_path, ok, err, seconds = result
            if ok:
                print(f"WORD {_display_path(file_path)} -> pdf ({seconds:.1f}s)", flush=True)
            else:
                print(f"==============WORD  {_display_path(file_path)} не удалось {err}!", flush=True)
    finally:
        # Явно закрываем Word в конце пачки, чтобы не копились процессы.
        _quit_worker_word()
    return results


# =============================================================================
# Сбор задач и запуск пула
# =============================================================================

def _output_is_ready(path):
    """PDF существует, начинается с %PDF- и не обрезан (есть %%EOF)."""
    try:
        size = os.path.getsize(path)
        if size <= 0:
            return False
        with open(path, "rb") as f:
            if f.read(5) != b"%PDF-":
                return False
            f.seek(max(0, size - 4096))
            return b"%%EOF" in f.read()
    except OSError:
        return False


def _is_up_to_date(src, dst):
    if not _output_is_ready(dst):
        return False
    try:
        return os.path.getmtime(dst) >= os.path.getmtime(src)
    except OSError:
        return False


# Служебные файлы, которые Windows и Word оставляют рядом с PDF.
_SYSTEM_FILE_NAMES = {
    "desktop.ini",
    "thumbs.db",
    "ehthumbs.db",
    ".ds_store",
}
_SERVICE_SUFFIXES = (".part.pdf", ".tmp", ".crdownload")


def _cleanup_dir(directory, label):
    """Убирает служебные файлы, оставшиеся после работы Word.

    Удаляются только временные каталоги конвертации, файлы-блокировки Word
    (``~$...``), недописанные и временные файлы (``*.part.pdf``, ``*.tmp``,
    ``~WRL*.tmp``) и системные файлы Windows (``desktop.ini``,
    ``Thumbs.db``). Сами документы и PDF не трогаются.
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
                or name.startswith("~$")
                or lower.endswith(_SERVICE_SUFFIXES)):
            try:
                os.remove(entry.path)
                removed += 1
            except OSError:
                pass

    if removed:
        print(f"{label}: очищено служебных файлов {removed} в "
              f"{_display_path(directory)}", flush=True)


# Папки с готовыми PDF, которые имеет смысл очищать при force=True.
# Обратите внимание на запятую: без неё это строка, а не кортеж.
_PDF_DIR_NAMES = ("pdf",)


def _clear_pdf_dirs(year_path):
    """Удаляет папки с готовыми PDF (при ``force=True``)."""
    for name in _PDF_DIR_NAMES:
        path = os.path.join(year_path, name)
        if os.path.isdir(path):
            shutil.rmtree(path, ignore_errors=True)


def _collect_tasks(input_dir, output_dir, with_first_page=True, force=False):
    """Собирает список (source, target, with_first_page) для конвертации.

    По умолчанию конвертируются все страницы: Word-файлы РПД не содержат
    титула, его добавляет ``make_whole_rpds``. ``with_first_page=False``
    пропускает первую страницу. Готовые PDF копируются сразу, свежие
    результаты пропускаются.
    """
    tasks = []
    os.makedirs(output_dir, exist_ok=True)

    # Убираем служебные файлы, оставшиеся от прерванных запусков.
    _cleanup_dir(output_dir, "PDF")

    with os.scandir(input_dir) as entries:
        for entry in entries:
            try:
                if entry.is_dir():
                    continue
            except OSError:
                continue

            name = entry.name
            if name.startswith(".") or name.startswith("~$"):
                continue
            if name.endswith(".bak"):
                continue

            base, ext = os.path.splitext(name)
            ext = ext.lower()
            out_file = os.path.join(output_dir, base + ".pdf")

            if ext == ".pdf":
                if force or not _is_up_to_date(entry.path, out_file):
                    try:
                        shutil.copyfile(entry.path, out_file)
                    except OSError as exc:
                        print(f"==============WORD  {name} не удалось скопировать: {exc}!")
                    else:
                        print(f"WORD {name} PDF был скопирован!")
                continue

            if ext not in WORD_EXTENSIONS:
                print(f"==============WORD  {name} не имеет нужное расширение!")
                continue

            if not force and _is_up_to_date(entry.path, out_file):
                continue

            tasks.append((entry.path, out_file, with_first_page))

    return tasks


def _default_workers():
    raw = os.environ.get("RPD_PDF_WORKERS", "").strip()
    if raw.isdigit() and int(raw) > 0:
        return int(raw)
    # Word не масштабируется линейно, 8 экземпляров — практический предел.
    return max(1, min(8, os.cpu_count() or 4))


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
                # Процесс-воркер упал (например, Word убил процесс).
                crashed = True
                print(f"!!! процесс конвертации упал: {exc}")
                results.extend(
                    (path, False, f"worker crash: {exc}", 0.0)
                    for path, _, _ in chunk
                )

    return results, crashed


def _run_tasks(tasks, workers=None):
    """Конвертирует задачи пулом процессов. Возвращает (успех, ошибки)."""
    if not tasks:
        return 0, 0

    workers = min(workers or _default_workers(), len(tasks))
    started = time.perf_counter()
    print(f"WORD: файлов к конвертации {len(tasks)}, процессов {workers}", flush=True)

    errors = {}
    results, crashed = _run_batch(tasks, workers)
    for path, ok, err, _ in results:
        if not ok:
            errors[path] = err

    # Второй проход нужен только если упал сам процесс-воркер и часть
    # результатов потерялась. Обычные ошибки уже исчерпали все способы.
    if crashed:
        retry = [t for t in tasks if not _output_is_ready(t[1])]
        if retry:
            print(f"Повторная конвертация: {len(retry)} файл(ов)")
            second, _ = _run_batch(retry, max(1, workers // 2))
            for path, ok, err, _ in second:
                if not ok:
                    errors[path] = err

    failed = [
        (task[0], errors.get(task[0], "PDF не создан"))
        for task in tasks
        if not _output_is_ready(task[1])
    ]
    converted = len(tasks) - len(failed)
    elapsed = time.perf_counter() - started

    print()
    print(f"WORD: сконвертировано {converted}, ошибок {len(failed)}, "
          f"время {elapsed / 60:.1f} мин")
    if failed:
        print("Файлы с ошибками:")
        for path, err in failed:
            print(f"  - {_display_path(path)}: {err}")

    return converted, len(failed)


# =============================================================================
# Публичный интерфейс
# =============================================================================

def _iter_year_dirs(oop_path, years):
    names = os.listdir(oop_path) if years is None else years
    for year in names:
        year_path = os.path.join(oop_path, year)
        if os.path.isdir(year_path):
            yield year_path


def make_pdfs_of_rpd(specs=None, years=None, workers=None, force=False):
    """Конвертирует РПД всех (или указанных) направлений в PDF.

    Word-файлы РПД не содержат титула, поэтому в PDF попадают все
    страницы; титул добавляет ``make_whole_rpds``.

    :param specs: коды направлений; по умолчанию все из SPEC_CODES
    :param years: годы приёма; по умолчанию все папки в направлении
    :param workers: число процессов с Word; по умолчанию 1-8
    :param force: True — очистить папки ``pdf`` и переконвертировать всё
    """
    if specs is None:
        from helpers.constants import SPEC_CODES
        specs = SPEC_CODES

    all_tasks = []
    output_dirs = []
    source_dirs = []
    for spec_code in specs:
        oop_path = os.path.join(RPD_DIR, spec_code)
        if not os.path.isdir(oop_path):
            print(f"!!! НЕТ ООП {spec_code} в папке {RPD_DIR}")
            continue

        print(f"Специализация {spec_code}")

        for year_path in _iter_year_dirs(oop_path, years):
            output_dir = os.path.join(year_path, "pdf")
            if force:
                _clear_pdf_dirs(year_path)
            output_dirs.append(output_dir)
            source_dirs.append(year_path)
            all_tasks.extend(
                _collect_tasks(year_path, output_dir, force=force)
            )

    try:
        return _run_tasks(all_tasks, workers)
    finally:
        # После конвертации убираем служебные и системные файлы:
        # в папках pdf и рядом с исходными .doc/.docx (файлы ~$...,
        # ~WRL*.tmp и т.п., которые Word мог оставить после себя).
        for output_dir in output_dirs:
            _cleanup_dir(output_dir, "PDF")
        for source_dir in source_dirs:
            _cleanup_dir(source_dir, "WORD")

