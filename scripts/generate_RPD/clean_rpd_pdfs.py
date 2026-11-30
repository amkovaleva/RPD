import os
import shutil

from config import *
from helpers.constants import *


def clean_pdfs_of_rpd():
    for oop_code in SPEC_CODES:
        specialization_dir_path = os.path.join(RPD_DIR, oop_code)

        for year_dir in os.listdir(specialization_dir_path):
            input_dir_path = os.path.join(specialization_dir_path, year_dir)

            if os.path.isfile(input_dir_path):
                continue
            for name in ["pdf", "pdf (1)", "pdf (2)"]:
                pdf_path = os.path.join(input_dir_path, name)
                if os.path.exists(pdf_path) and os.path.isdir(pdf_path):
                    shutil.rmtree(pdf_path)


