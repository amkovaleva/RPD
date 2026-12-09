import glob
import os
import shutil
import zipfile
from os.path import basename

from config import OOP_DIR, TOTAL_RPD_DIR


def _write_archive(archive_path, files):
    """Создаёт zip только при наличии файлов. Возвращает True, если создан."""
    if not files:
        # Убираем устаревший архив, если PDF больше нет.
        try:
            os.remove(archive_path)
        except OSError:
            pass
        return False

    with zipfile.ZipFile(
        archive_path,
        mode="w",
        compression=zipfile.ZIP_DEFLATED,
        allowZip64=True,
    ) as archive:
        for file_path in files:
            archive.write(file_path, basename(file_path))
    return True


def create_rpd_archives():
    for specialization in os.listdir(TOTAL_RPD_DIR):
        if specialization[0] == "_":
            continue
        specialization_dir = os.path.join(TOTAL_RPD_DIR, specialization)
        if not os.path.isdir(specialization_dir):
            continue

        spec_code = specialization.split()[0].replace(".", "")

        for year in os.listdir(specialization_dir):
            if year[0] == "_":
                continue
            year_dir = os.path.join(specialization_dir, year)
            if not os.path.isdir(year_dir):
                continue

            disc_files = sorted(glob.glob(os.path.join(year_dir, "*.pdf")))
            pr_files = sorted(glob.glob(os.path.join(year_dir, "pr", "*.pdf")))

            _write_archive(
                os.path.join(
                    TOTAL_RPD_DIR,
                    f"РП дисциплин_{spec_code}_{year}.zip",
                ),
                disc_files,
            )
            _write_archive(
                os.path.join(
                    TOTAL_RPD_DIR,
                    f"РП практик_{spec_code}_{year}.zip",
                ),
                pr_files,
            )


def copy_files(from_dir, to_dir):
    if not os.path.isdir(from_dir):
        return
    for file_name in os.listdir(from_dir):
        source = os.path.join(from_dir, file_name)
        destination = os.path.join(to_dir, file_name)
        if os.path.isfile(source):
            shutil.copy(source, destination)


def copy_rpd_to_oop(merged_dir):
    for specialization_dir in os.listdir(merged_dir):
        if specialization_dir[0] == "_":
            continue
        specialization_dir_path = os.path.join(merged_dir, specialization_dir)
        if not os.path.isdir(specialization_dir_path):
            continue

        print(f"Специализация {specialization_dir}")
        for year in os.listdir(specialization_dir_path):
            input_dir_path = os.path.join(specialization_dir_path, year)
            if not os.path.isdir(input_dir_path):
                continue

            print(f"--- {year} год приема")
            oop_spec_dir = os.path.join(
                OOP_DIR, specialization_dir.replace(".", ""), year
            )

            to_rpd = os.path.join(oop_spec_dir, "Рабочие программы дисциплин")
            if os.path.isdir(to_rpd):
                shutil.rmtree(to_rpd)
            os.makedirs(to_rpd)
            copy_files(input_dir_path, to_rpd)

            to_pr = os.path.join(oop_spec_dir, "Рабочие программы практик")
            if os.path.isdir(to_pr):
                shutil.rmtree(to_pr)
            os.makedirs(to_pr)
            copy_files(os.path.join(input_dir_path, "pr"), to_pr)
