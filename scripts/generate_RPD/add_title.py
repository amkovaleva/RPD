import os
from PyPDF2 import PdfMerger
import shutil

from config import *


def clean_total_files(dir_to_del = MERGED_RPD_DIR):
    shutil.rmtree(dir_to_del)
    os.makedirs(dir_to_del)


def make_whole_one_rpd(rel_path, title):
    title_path = os.path.join(TITLES_DIR, rel_path, title)

    if os.path.isdir(title_path):
        return

    split_tup = os.path.splitext(os.path.basename(title_path))
    if split_tup[1] != ".pdf":
        print(f"   ---НЕ PDF {title_path}")
        return

    is_practical = title[0] == "-"
    rpd_name = title

    if is_practical:
        rpd_name = title[1:]

    body_path = os.path.join(RPD_DIR, rel_path, "pdf", rpd_name)

    if not os.path.exists(body_path):
        print(f"   ---  НЕТ РПД для {title_path}")
        return

    merged_path = os.path.join(MERGED_RPD_DIR, rel_path)

    try:
        pdf_merger = PdfMerger()
        pdf_merger.append(title_path)
        pdf_merger.append(body_path)

        if is_practical:
            merged_path = os.path.join(merged_path, "pr")
            if not os.path.exists(merged_path):
                os.makedirs(merged_path)

        pdf_merger.write(os.path.join(merged_path, rpd_name))
        pdf_merger.close()
    except FileNotFoundError as e:
        print(f"   --- Не обработан титул: \t{e.filename}")

def check_dir_paths(not_file_dir, exists_dir, not_exists_msg, dir_to_create) -> bool:
    """

    :param not_file_dir: Директория, которую нужно проверить на то, что это папка, а не файл
    :param exists_dir: Директория, которую нужно проверить на существование
    :param not_exists_msg: если exists_dir не существует, то печатается это сообщение
    :param dir_to_create: эта директория создается, если езе не существует
    :return: True - если not_file_dir - папка и exists_dir существует
    """
    if os.path.isfile(not_file_dir):
        return False
    if not os.path.exists(exists_dir):
        print(not_exists_msg)
        return False

    if not os.path.exists(dir_to_create):
        os.makedirs(dir_to_create)

    return  True

def make_whole_rpds():
    clean_total_files()

    for specialization_dir in os.listdir(TITLES_DIR):
        if specialization_dir[0] == '_':
            continue
        rel_path = specialization_dir

        if not check_dir_paths(os.path.join(TITLES_DIR, rel_path), os.path.join(RPD_DIR, rel_path),
                               f"---НЕТ ПАПКИ С РПД направления {specialization_dir}",
                               os.path.join(MERGED_RPD_DIR, rel_path)):
            continue


        print(specialization_dir)
        for year in os.listdir(os.path.join(TITLES_DIR, rel_path)):
            rel_path = f"{specialization_dir}\\{year}"

            if not check_dir_paths(os.path.join(TITLES_DIR, rel_path), os.path.join(RPD_DIR, rel_path),
                                   f"   --- НЕТ ПАПКИ С РПД {year} года приема",
                                   os.path.join(MERGED_RPD_DIR, rel_path)):
                continue

            print(f"   {year}")

            for title in os.listdir(os.path.join(TITLES_DIR, rel_path)):
                make_whole_one_rpd(rel_path, title)
