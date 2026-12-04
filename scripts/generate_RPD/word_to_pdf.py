import os
import shutil
import comtypes.client
from concurrent.futures import ProcessPoolExecutor, as_completed

from config import *

__all__ = [
    "convert_files_in_dir",
    "convert_file",
    "convert_annotation_files_in_dir",
    "word_rpd_to_pdf_for_spec",
]


def _convert_one(args):
    """Выполняется в отдельном процессе — свой экземпляр Word."""
    file_path, out_file, with_first_page = args
    word = comtypes.client.CreateObject("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0          # wdAlertsNone
    word.ScreenUpdating = False
    word.Options.SaveInterval = 0
    step = 0
    try:
        doc = word.Documents.Open(
            file_path,
            ReadOnly=True,
            AddToRecentFiles=False,
            ConfirmConversions=False,
        )
        step = 1
        doc.ExportAsFixedFormat(
            OutputFileName=out_file,
            ExportFormat=17,        # wdExportFormatPDF
            Range=3,                # wdExportFromTo
            From=(1 if with_first_page else 2),
            To=10 ** 5,
            OpenAfterExport=False,
            OptimizeFor=1,          # wdExportOptimizeForPrint
            CreateBookmarks=0,
            DocStructureTags=False,
            BitmapMissingFonts=False,
            UseISO19005_1=False,
        )
        step = 2
        doc.Close(SaveChanges=0)    # wdDoNotSaveChanges
        return (file_path, True, None)
    except Exception as e:
        try:
            word.Documents.Close(SaveChanges=0)
        except Exception:
            pass
        return (file_path, False, f"step={step}: {e}")
    finally:
        try:
            word.Quit()
        except Exception:
            pass


def _collect_tasks(input_dir, output_dir, with_first_page):
    tasks = []
    for entry in os.scandir(input_dir):
        if entry.is_dir() or entry.name.startswith("."):
            continue
        base, ext = os.path.splitext(entry.name)
        ext = ext.lower()
        out_file = os.path.join(output_dir, f"{base}.pdf")

        if ext == ".pdf":
            shutil.copyfile(entry.path, out_file)
            print(f"WORD {entry.name} PDF был скопирован!")
            continue
        if ext not in (".doc", ".docx", ".rtf"):
            print(f"==============WORD  {entry.name} не имеет нужное расширение!")
            continue

        tasks.append((entry.path, out_file, with_first_page))
    return tasks


def convert_files_in_dir(dir_name, word=None, with_first_page=True, output_dir="", workers=None):
    if not output_dir:
        output_dir = os.path.join(dir_name, "pdf")

    if os.path.exists(output_dir):
        shutil.rmtree(output_dir)
    os.makedirs(output_dir)

    tasks = _collect_tasks(dir_name, output_dir, with_first_page)
    if not tasks:
        return

    workers = workers or min(4, os.cpu_count() or 1)
    with ProcessPoolExecutor(max_workers=workers) as ex:
        futures = [ex.submit(_convert_one, t) for t in tasks]
        for f in as_completed(futures):
            path, ok, err = f.result()
            if ok:
                print(f"WORD {os.path.basename(os.path.dirname(path))}/{os.path.basename(path)} converted!")
            else:
                print(f"==============WORD  {os.path.basename(path)} не удалось {err}!")


def convert_file(input_dir_path, file, word, output_dir, with_first_page):
    """Оставлен для обратной совместимости — один файл, один Word."""
    file_path = os.path.join(input_dir_path, file)
    if os.path.isdir(file_path) or os.path.basename(file_path).startswith("."):
        return

    base, ext = os.path.splitext(file)
    ext = ext.lower()
    out_file = os.path.join(output_dir, f"{base}.pdf")

    if ext == ".pdf":
        shutil.copyfile(file_path, out_file)
        print(f"WORD {file} PDF был скопирован!")
        return
    if ext not in (".doc", ".docx", ".rtf"):
        print(f"==============WORD  {file} не имеет нужное расширение!")
        return

    _, ok, err = _convert_one((file_path, out_file, with_first_page))
    if ok:
        print(f"WORD {file} converted!")
    else:
        print(f"==============WORD  {file} не удалось {err}!")


def convert_annotation_files_in_dir(annotation_dir):
    for level_dir_name in os.listdir(annotation_dir):
        if level_dir_name[0] == "_":
            continue
        level_dir_path = os.path.join(annotation_dir, level_dir_name)
        if os.path.isfile(level_dir_path):
            continue

        for spec_dir_name in os.listdir(level_dir_path):
            if spec_dir_name[0] == "_":   # исправлено: раньше проверялся level_dir_name
                continue
            spec_dir_path = os.path.join(level_dir_path, spec_dir_name)
            convert_files_in_dir(
                spec_dir_path,
                with_first_page=True,
                output_dir=os.path.join(annotation_dir, "_pdf"),
            )


def word_rpd_to_pdf_for_spec(spec_code, years=None, workers=None):
    oop_path = os.path.join(RPD_DIR, spec_code)

    if not os.path.isdir(oop_path):
        print(f"!!! НЕТ ООП {spec_code} в папке {RPD_DIR}")
        return

    print(f"Специализация {spec_code}")

    years_to_run = [
        y for y in (os.listdir(oop_path) if years is None else years)
        if os.path.isdir(os.path.join(oop_path, y))
    ]

    workers = workers or min(4, os.cpu_count() or 1)
    with ProcessPoolExecutor(max_workers=workers) as ex:
        futures = {
            ex.submit(
                convert_files_in_dir,
                os.path.join(oop_path, y),   # dir_name
                None,                        # word — не используется
                True,                        # with_first_page
                "",                          # output_dir → pdf внутри года
                1,                           # workers внутри одного года = 1
            ): y
            for y in years_to_run
        }
        for f in as_completed(futures):
            y = futures[f]
            try:
                f.result()
                print(f"--- {y} год приема: done")
            except Exception as e:
                print(f"--- {y} год приема: FAIL {e}")
