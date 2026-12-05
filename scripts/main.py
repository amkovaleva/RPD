from generate_RPD import (
    check_rpds_with_up,
    clean_pdfs_of_rpd,
    copy_dir,
    create_rpd_archives,
    make_pdfs_of_rpd,
    make_whole_rpds,
    split_to_folders,
)
from helpers import copy_rpd_to_oop_dir, make_oop_dirs_in


def main():
    # Шаги пайплайна: раскомментируйте нужный.
    # make_oop_dirs_in(r"D:\YandexDisk\РПД\РПД\_Титулы\2026")
    # check_rpds_with_up()
    # clean_pdfs_of_rpd()
    # make_pdfs_of_rpd(force=True)
    # make_whole_rpds()
    copy_dir()
    # split_to_folders()
    # create_rpd_archives()
    # copy_rpd_to_oop_dir()

    # TODO: добавлять ещё 1 лист с ГИА
    # TODO: научиться делать архив с подпапками


if __name__ == "__main__":
    main()
