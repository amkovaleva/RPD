import os
import shutil

from config import RPD_DIR
from helpers.constants import SPEC_CODES

_PDF_DIR_NAMES = ("pdf", "pdf (1)", "pdf (2)")


def clean_pdfs_of_rpd():
    for oop_code in SPEC_CODES:
        specialization_dir_path = os.path.join(RPD_DIR, oop_code)
        if not os.path.isdir(specialization_dir_path):
            continue

        for year_dir in os.listdir(specialization_dir_path):
            input_dir_path = os.path.join(specialization_dir_path, year_dir)
            if not os.path.isdir(input_dir_path):
                continue

            for name in _PDF_DIR_NAMES:
                pdf_path = os.path.join(input_dir_path, name)
                if os.path.isdir(pdf_path):
                    shutil.rmtree(pdf_path)
