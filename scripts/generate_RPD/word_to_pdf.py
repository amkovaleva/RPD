import os
import comtypes.client
import shutil

from config import *

__all__ = [
    "convert_files_in_dir",
    "convert_file",
    "convert_annotation_files_in_dir",
    "word_rpd_to_pdf_for_spec",
]


def convert_files_in_dir(dir_name, word, with_first_page=True, output_dir=""):

    if not len(output_dir):
        output_dir = os.path.join(dir_name, 'pdf')

    if os.path.exists(output_dir):
        shutil.rmtree(output_dir)
    os.makedirs(output_dir)

    for file in os.listdir(dir_name):
        convert_file(dir_name, file, word, output_dir, with_first_page)


def convert_file(input_dir_path, file, word, output_dir, with_first_page):
    file_path = os.path.join(input_dir_path, file)

    if os.path.isdir(file_path):
        return

    if os.path.basename(file_path).startswith("."):
        print(f'FILE {file} скрытый')
        return

    split_tup = os.path.splitext(os.path.basename(file_path))

    if split_tup[1] == ".pdf":
        shutil.copyfile(file_path, os.path.join(output_dir, file))
        print(f'WORD {file} PDF был скопирован!')
        return

    if split_tup[1] != ".doc" and split_tup[1] != ".docx" and split_tup[1] != ".rtf":
        print(f'==============WORD  {file} не имеет нужное расширение!')
        return

    split_tup = os.path.splitext(os.path.basename(file_path))
    out_file = os.path.join(output_dir, f"{split_tup[0]}.pdf")
    step = 0
    try:
        doc = word.Documents.Open(file_path)
        step = 1
        doc.ExportAsFixedFormat(OutputFileName=out_file, ExportFormat=17, Range=3, From=(1 if with_first_page else 2),
                                To=10 ** 5)
        step = 2
        doc.Close()
        print(f'WORD {file} converted!')

    except Exception:
        print( f"==============WORD  {file} не удалось {'открыть' if step == 0 else ('сохранить' if step == 1 else 'закрыть')}!")

def convert_annotation_files_in_dir(annotation_dir):
    word = comtypes.client.CreateObject('Word.Application')

    for level_dir_name in os.listdir(annotation_dir):
        if level_dir_name[0] == '_':
            continue
        level_dir_path = os.path.join(annotation_dir, level_dir_name)
        if os.path.isfile(level_dir_path):
            continue

        for spec_dir_name in os.listdir(level_dir_path):
            if level_dir_name[0] == '_':
                continue
            spec_dir_path = os.path.join(level_dir_path, spec_dir_name)
            convert_files_in_dir(spec_dir_path, word, True, os.path.join(annotation_dir, "_pdf"))

    word.Quit()


def word_rpd_to_pdf_for_spec(spec_code, years=None):
    oop_path = os.path.join(RPD_DIR, spec_code)

    if not os.path.isdir(oop_path):
        print(f"!!! НЕТ ООП {spec_code} в папке {RPD_DIR}")
        return

    print(f'Специализация {spec_code}')

    word = comtypes.client.CreateObject('Word.Application')
    years_to_run = os.listdir(oop_path) if years is None else years

    for year in years_to_run:
        input_dir_path = os.path.join(oop_path, year)

        if years is None and os.path.isfile(input_dir_path):
            continue

        if not os.path.isdir(input_dir_path):
            print(f"!!! НЕТ {year} года приема в ООП {spec_code}")
            continue

        print(f'--- {year} год приема')

        convert_files_in_dir(input_dir_path, word)

    word.Quit()
