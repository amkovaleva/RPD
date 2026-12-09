import os
import shutil

from config import (
    MERGED_RPD_DIR,
    NEED_STAMP_RPD_DIR,
    STAMPED_RPD_DIR,
    TOTAL_RPD_DIR,
)


def copy_dir(from_dir=MERGED_RPD_DIR, to_dir=NEED_STAMP_RPD_DIR, prefix=""):
    """Копирует файлы из from_dir в to_dir, создавая недостающие каталоги."""
    if not os.path.isdir(from_dir):
        print(f"!!! НЕТ ПАПКИ {from_dir}")
        return

    os.makedirs(to_dir, exist_ok=True)

    for main_dir in os.listdir(from_dir):

        if not main_dir or main_dir.startswith("_"):
            continue
        print("main_dir: " + main_dir)
        main_path = os.path.join(from_dir, main_dir)
        print("main_path: " + main_path)
        if os.path.isfile(main_path):
            print("copy")
            shutil.copy(main_path, os.path.join(to_dir, prefix + "_" + main_dir))
        else:
            print("go to: " + main_path)
            copy_dir(main_path, to_dir, prefix + "_" + main_dir)


def split_to_folders(from_dir=STAMPED_RPD_DIR, to_dir=TOTAL_RPD_DIR):
    for file_name in os.listdir(from_dir):
        file_path = os.path.join(from_dir, file_name)
        if os.path.isfile(file_path):
            [_, oop_code, profile, year, *rest] = file_name.split("_")
            new_dir = os.path.join(to_dir, f"{oop_code}_{profile}", year)
            if len(rest) == 2:
                pr_dir = rest.pop(0)
                new_dir = os.path.join(new_dir, pr_dir)

            os.makedirs(new_dir, exist_ok=True)

            shutil.copy(file_path, os.path.join(new_dir, rest[0]))
