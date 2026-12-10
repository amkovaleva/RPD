"""Склейка титульных листов и РПД в готовые PDF.

Результат: ``<MERGED_RPD_DIR>/<направление>/<год>/<имя>.pdf``
(для практик — в подпапке ``pr``).

Что ускоряет работу на тысячах файлов:

* PyMuPDF вместо PyPDF2 (склейка на C, а не на чистом Python);
* параллельная склейка в нескольких процессах;
* повторный запуск пропускает готовые PDF, если исходники не менялись;
* запись через ``.part.pdf`` + ``os.replace`` — не остаётся обрезанных файлов.
"""

from __future__ import annotations

import os
import shutil
import time
from concurrent.futures import ProcessPoolExecutor, as_completed

try:
    import pymupdf as fitz  # PyMuPDF >= 1.24
except ImportError:  # pragma: no cover
    import fitz  # PyMuPDF < 1.24

from config import MERGED_RPD_DIR, RPD_DIR, TITLES_DIR
from helpers.common import (
    Report,
    can_use_process_pool,
    default_workers,
    is_up_to_date,
    output_is_pdf_ready,
    short_error,
)

__all__ = ["make_whole_rpds"]

# Через сколько обработанных файлов печатать строку прогресса.
PROGRESS_STEP = 100
# Сколько раз пробовать склеить один файл при временной ошибке.
MAX_ATTEMPTS = 2


# =============================================================================
# Склейка
# =============================================================================

def _merge_pdfs(sources, out_file):
    """Склеивает PDF в ``out_file`` атомарно, через временный файл."""
    folder = os.path.dirname(os.path.abspath(out_file))
    os.makedirs(folder, exist_ok=True)
    part_file = out_file + ".part.pdf"

    try:
        merged = fitz.open()
        try:
            for src in sources:
                with fitz.open(src) as document:
                    merged.insert_pdf(document)
            try:
                os.remove(part_file)
            except OSError:
                pass
            merged.save(part_file, garbage=3, deflate=True)
        finally:
            merged.close()
        os.replace(part_file, out_file)
    except Exception:
        try:
            os.remove(part_file)
        except OSError:
            pass
        raise


def _merge_task(task):
    """Склеивает один файл. Выполняется в процессе-воркере."""
    title_path, body_path, out_file = task
    started = time.perf_counter()

    last_error = None
    for attempt in range(MAX_ATTEMPTS):
        try:
            _merge_pdfs((title_path, body_path), out_file)
            if not output_is_pdf_ready(out_file):
                raise RuntimeError("PDF не создан или повреждён")
            return (out_file, True, None, time.perf_counter() - started)
        except Exception as exc:
            last_error = exc
            try:
                os.remove(out_file)
            except OSError:
                pass
            if attempt + 1 < MAX_ATTEMPTS:
                time.sleep(0.5)

    return (out_file, False, short_error(last_error),
            time.perf_counter() - started)


# =============================================================================
# Сбор задач
# =============================================================================

def _iter_subdirs(path):
    """Имена вложенных папок, без служебных (``_``, ``.``, ``~``)."""
    names = []
    try:
        with os.scandir(path) as entries:
            for entry in entries:
                try:
                    if (entry.is_dir()
                            and not entry.name.startswith(("_", ".", "~"))):
                        names.append(entry.name)
                except OSError:
                    continue
    except OSError:
        return []
    return sorted(names)


def _iter_titles(path):
    """Имена PDF-титулов в папке (только PDF, без временных)."""
    names = []
    try:
        with os.scandir(path) as entries:
            for entry in entries:
                try:
                    name = entry.name
                    lower = name.lower()
                    if (entry.is_file()
                            and lower.endswith(".pdf")
                            and not lower.endswith(".part.pdf")
                            and not name.startswith(("~", "."))):
                        names.append(name)
                except OSError:
                    continue
    except OSError:
        return []
    return sorted(names)


def _collect_tasks(force):
    """Обходит титулы и собирает задачи, пропуски и ожидаемые файлы."""
    tasks = []
    skipped = 0
    expected = set()

    for spec in _iter_subdirs(TITLES_DIR):
        spec_titles = os.path.join(TITLES_DIR, spec)
        spec_rpd = os.path.join(RPD_DIR, spec)
        if not os.path.isdir(spec_rpd):
            print(f"--- НЕТ ПАПКИ С РПД направления {spec}")
            continue

        print(spec)

        for year in _iter_subdirs(spec_titles):
            rel_path = os.path.join(spec, year)
            titles_dir = os.path.join(TITLES_DIR, rel_path)
            rpd_dir = os.path.join(RPD_DIR, rel_path)
            if not os.path.isdir(rpd_dir):
                print(f"   --- НЕТ ПАПКИ С РПД {year} года приема")
                continue

            print(f"   {year}")

            for title in _iter_titles(titles_dir):
                title_path = os.path.join(titles_dir, title)

                is_practical = title.startswith("-")
                rpd_name = title[1:] if is_practical else title
                body_path = os.path.join(rpd_dir, "pdf", rpd_name)
                if not os.path.isfile(body_path):
                    print(f"   ---  НЕТ РПД для {title_path}")
                    continue

                out_dir = os.path.join(MERGED_RPD_DIR, rel_path)
                if is_practical:
                    out_dir = os.path.join(out_dir, "pr")
                out_file = os.path.join(out_dir, rpd_name)
                expected.add(os.path.normcase(os.path.abspath(out_file)))

                if not force and is_up_to_date(title_path, out_file) \
                        and is_up_to_date(body_path, out_file):
                    skipped += 1
                    continue

                tasks.append((title_path, body_path, out_file))

    return tasks, skipped, expected


def _remove_stale(expected):
    """Удаляет PDF в ``MERGED_RPD_DIR``, для которых больше нет титула."""
    if not os.path.isdir(MERGED_RPD_DIR):
        return 0

    removed = 0
    for dirpath, _dirnames, filenames in os.walk(MERGED_RPD_DIR):
        for name in filenames:
            if not name.lower().endswith(".pdf"):
                continue
            path = os.path.join(dirpath, name)
            if os.path.normcase(os.path.abspath(path)) in expected:
                continue
            try:
                os.remove(path)
                removed += 1
            except OSError:
                pass
    if removed:
        print(f"Удалено устаревших склеек: {removed}")
    return removed


# =============================================================================
# Запуск пула
# =============================================================================

def _clean_output():
    """Удаляет всё содержимое ``MERGED_RPD_DIR``, оставляя саму папку."""
    if not os.path.isdir(MERGED_RPD_DIR):
        return
    for name in os.listdir(MERGED_RPD_DIR):
        path = os.path.join(MERGED_RPD_DIR, name)
        try:
            if os.path.isdir(path):
                shutil.rmtree(path, ignore_errors=True)
            else:
                os.remove(path)
        except OSError:
            pass


def _run_tasks(tasks, workers):
    """Склеивает задачи. Возвращает :class:`Report`."""
    report = Report()
    total = len(tasks)
    started = time.perf_counter()

    if not total:
        return report

    if not can_use_process_pool():
        print("Склейка: пул процессов недоступен, работаю последовательно")
        results = []
        for done, task in enumerate(tasks, 1):
            results.append(_merge_task(task))
            if done % PROGRESS_STEP == 0 or done == total:
                print(f"   ... склеено {done}/{total}", flush=True)
    else:
        workers = max(1, min(workers, total))
        results = []
        done = 0
        with ProcessPoolExecutor(max_workers=workers) as executor:
            futures = [executor.submit(_merge_task, task) for task in tasks]
            for future in as_completed(futures):
                try:
                    results.append(future.result())
                except Exception as exc:
                    results.append((None, False,
                                    f"worker crash: {short_error(exc)}", 0.0))
                done += 1
                if done % PROGRESS_STEP == 0 or done == total:
                    print(f"   ... склеено {done}/{total}", flush=True)

    failed = [result for result in results if not result[1]]
    report.ok = len(results) - len(failed)
    report.failed = len(failed)
    report.errors = [(out_file, error) for out_file, _ok, error, _s in failed]
    report.seconds = time.perf_counter() - started

    print(f"Готово: склеено {report.ok}, ошибок {report.failed}, "
          f"за {report.seconds:.1f} с")
    for out_file, error in report.errors:
        print(f"   --- ОШИБКА {out_file or '?'}: {error}")

    return report


# =============================================================================
# Публичный интерфейс
# =============================================================================

def make_whole_rpds(force=False, workers=None, clean=False, dry_run=False):
    """Склеивает титульные листы и РПД в готовые PDF.

    :param force: True — пересобрать даже свежие PDF
    :param workers: число процессов; по умолчанию min(8, os.cpu_count())
    :param clean: True — сначала удалить всё содержимое MERGED_RPD_DIR
    :param dry_run: True — только показать план, ничего не менять
    :return: :class:`Report`
    """
    print("Склейка титулов и РПД")

    if not os.path.isdir(TITLES_DIR):
        print(f"!!! НЕТ ПАПКИ С ТИТУЛАМИ {TITLES_DIR}")
        return Report()

    # clean=True удаляет все результаты, поэтому пересобрать нужно всё,
    # а не только те файлы, которые уже устарели.
    tasks, skipped, expected = _collect_tasks(force or clean)

    if skipped:
        print(f"Пропущено готовых PDF: {skipped}")

    if dry_run:
        print(f"План: собрать {len(tasks)} PDF; clean={clean}")
        return Report()

    # Сначала собираем задачи, только потом что-то удаляем.
    if clean:
        _clean_output()
    elif expected:
        # Пустой список ожидаемых файлов обычно означает, что титулы ещё
        # не сформированы; в этом случае не удаляем готовые склейки.
        _remove_stale(expected)

    if not tasks:
        print("Нечего склеивать.")
        return Report()

    print(f"Файлов к склейке: {len(tasks)}")
    return _run_tasks(tasks, workers or default_workers("RPD_MERGE_WORKERS"))
