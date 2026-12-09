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

__all__ = ["make_whole_rpds"]

# Через сколько обработанных файлов печатать строку прогресса.
PROGRESS_STEP = 100


# =============================================================================
# Проверка готового PDF
# =============================================================================

def _output_is_ready(path):
    """PDF существует, начинается с %PDF- и не обрезан (есть %%EOF)."""
    try:
        size = os.path.getsize(path)
        if size <= 0:
            return False
        with open(path, "rb") as handle:
            if handle.read(5) != b"%PDF-":
                return False
            handle.seek(max(0, size - 4096))
            return b"%%EOF" in handle.read()
    except OSError:
        return False


def _is_up_to_date(out_file, sources):
    """Готовый PDF новее всех исходников — пересобирать не нужно."""
    if not _output_is_ready(out_file):
        return False
    try:
        out_mtime = os.path.getmtime(out_file)
        return all(out_mtime >= os.path.getmtime(src) for src in sources)
    except OSError:
        return False


# =============================================================================
# Склейка
# =============================================================================

def _short_error(exc):
    text = " ".join(str(exc).split())
    if len(text) > 200:
        text = text[:197] + "..."
    return f"{type(exc).__name__}: {text}"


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
    try:
        _merge_pdfs((title_path, body_path), out_file)
    except Exception as exc:
        return (out_file, False, _short_error(exc),
                time.perf_counter() - started)
    return (out_file, True, None, time.perf_counter() - started)


# =============================================================================
# Сбор задач
# =============================================================================

def _iter_subdirs(path):
    """Имена вложенных папок, без служебных (``_``, ``.``, ``~$``)."""
    names = []
    try:
        with os.scandir(path) as entries:
            for entry in entries:
                try:
                    if (entry.is_dir()
                            and not entry.name.startswith(("_", ".", "~$"))):
                        names.append(entry.name)
                except OSError:
                    continue
    except OSError:
        return []
    return sorted(names)


def _iter_titles(path):
    """Имена PDF-титулов в папке (файлы, без временных)."""
    names = []
    try:
        with os.scandir(path) as entries:
            for entry in entries:
                try:
                    if (entry.is_file()
                            and not entry.name.startswith(("~$", "."))):
                        names.append(entry.name)
                except OSError:
                    continue
    except OSError:
        return []
    return sorted(names)


def _collect_tasks(force):
    """Обходит титулы и собирает список (титул, тело, результат)."""
    tasks = []
    skipped = 0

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
                if not title.lower().endswith(".pdf"):
                    print(f"   ---НЕ PDF {title_path}")
                    continue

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

                if not force and _is_up_to_date(out_file,
                                                (title_path, body_path)):
                    skipped += 1
                    continue

                tasks.append((title_path, body_path, out_file))

    return tasks, skipped


# =============================================================================
# Запуск пула
# =============================================================================

def _default_workers():
    raw = os.environ.get("RPD_MERGE_WORKERS", "").strip()
    if raw.isdigit() and int(raw) > 0:
        return int(raw)
    return max(1, min(8, os.cpu_count() or 4))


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
    """Склеивает задачи в пуле процессов. Возвращает (результаты, секунды)."""
    total = len(tasks)
    started = time.perf_counter()
    results = []
    done = 0

    with ProcessPoolExecutor(max_workers=min(workers, total)) as executor:
        futures = [executor.submit(_merge_task, task) for task in tasks]
        for future in as_completed(futures):
            try:
                result = future.result()
            except Exception as exc:
                result = (None, False, f"worker crash: {_short_error(exc)}", 0.0)
            results.append(result)
            done += 1
            if done % PROGRESS_STEP == 0 or done == total:
                print(f"   ... склеено {done}/{total}", flush=True)

    return results, time.perf_counter() - started


# =============================================================================
# Публичный интерфейс
# =============================================================================

def make_whole_rpds(force=False, workers=None, clean=False):
    """Склеивает титульные листы и РПД в готовые PDF.

    :param force: True — пересобрать даже свежие PDF
    :param workers: число процессов; по умолчанию min(8, os.cpu_count())
    :param clean: True — сначала удалить всё содержимое MERGED_RPD_DIR
    """
    print("Склейка титулов и РПД")

    if clean:
        _clean_output()

    tasks, skipped = _collect_tasks(force)

    if skipped:
        print(f"Пропущено готовых PDF: {skipped}")

    if not tasks:
        print("Нечего склеивать.")
        return

    print(f"Файлов к склейке: {len(tasks)}")
    results, seconds = _run_tasks(tasks, workers or _default_workers())

    failed = [result for result in results if not result[1]]
    merged = len(results) - len(failed)

    print(f"Готово: склеено {merged}, ошибок {len(failed)}, "
          f"за {seconds:.1f} с")

    for out_file, _ok, error, _seconds in failed:
        print(f"   --- ОШИБКА {out_file or '?'}: {error}")
