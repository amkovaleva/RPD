from .add_title import make_whole_rpds
from .check_rpd_by_up import check_rpds_with_up
from .clean_rpd_pdfs import clean_pdfs_of_rpd
from .convert_doc_to_docx import convert_doc_to_docx
from .create_zip import create_rpd_archives, copy_rpd_to_oop
from .info_from_up_to_rpd_titles import loadTitleData, make_one_file_for_titles
from .word_to_pdf import make_pdfs_of_rpd
from .rpd_stamp import copy_dir, split_to_folders

__all__ = [
    "make_whole_rpds",
    "check_rpds_with_up",
    "clean_pdfs_of_rpd",
    "create_rpd_archives",
    "copy_rpd_to_oop",
    "copy_dir",
    "split_to_folders",
    "loadTitleData",
    "make_one_file_for_titles",
    "make_pdfs_of_rpd",
    "convert_doc_to_docx",
]
