import glob
import os
import shutil
import zipfile
from os.path import basename

from config import *


def create_rpd_archives():
    for specialization in os.listdir(TOTAL_RPD_DIR):
        if specialization[0] == '_':
            continue
        specialization_dir = os.path.join(TOTAL_RPD_DIR, specialization)
        if os.path.isfile(specialization_dir):
            continue

        spec_code = specialization.split()[0].replace(".", "")

        for year in os.listdir(specialization_dir):
            if year[0] == '_':
                continue
            year_dir = os.path.join(specialization_dir, year)
            if os.path.isfile(year_dir):
                continue

            arc_name = f"РП дисциплин_{spec_code}_{year}"
            arc_path = os.path.join(TOTAL_RPD_DIR, arc_name)
            pr_arc_name = f"РП практик_{spec_code}_{year}"
            pr_arc_path = os.path.join(TOTAL_RPD_DIR, pr_arc_name)

            with zipfile.ZipFile(f'{arc_path}.zip', 'w', zipfile.ZIP_DEFLATED, True) as f:
                for file in glob.glob(f'{year_dir}\\*.pdf'):
                    f.write(file, basename(file))

            with zipfile.ZipFile(f'{pr_arc_path}.zip', 'w', zipfile.ZIP_DEFLATED, True) as f:
                for file in glob.glob(f'{os.path.join(year_dir, "pr")}\\*.pdf'):
                    f.write(file, basename(file))


def copy_files(from_dir, to_dir):
    for file_name in os.listdir(from_dir):
        source = os.path.join(from_dir, file_name)
        destination = os.path.join(to_dir, file_name)
        if os.path.isfile(source):
            shutil.copy(source, destination)


def copy_rpd_to_oop(merged_dir):

    for specialization_dir in os.listdir(merged_dir):
        if specialization_dir[0] == '_':
            continue
        specialization_dir_path = os.path.join(merged_dir, specialization_dir)
        if os.path.isfile(specialization_dir_path):
            continue

        print(f'Специализация {specialization_dir}')
        for year in os.listdir(specialization_dir_path):
            input_dir_path = os.path.join(specialization_dir_path, year)

            if os.path.isfile(input_dir_path):
                continue

            print(f'--- {year} год приема')
            to_rpd = os.path.join(OOP_DIR, specialization_dir.replace(".", ""), year, "Рабочие программы дисциплин")
            if os.path.isdir(to_rpd):
                shutil.rmtree(to_rpd)
            os.makedirs(to_rpd)
            copy_files(input_dir_path, to_rpd)
            to_pr = os.path.join(OOP_DIR, specialization_dir.replace(".", ""), year, "Рабочие программы практик")
            if os.path.isdir(to_pr):
                shutil.rmtree(to_pr)
            os.makedirs(to_pr)
            copy_files(os.path.join(input_dir_path, "pr"), to_pr)

