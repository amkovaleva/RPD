import os
import unicodedata

import xlrd

from config import DOP_INFO_DIR, RPD_DIR
from helpers import FileType, build_result_filename
from helpers.common import RPD_EXTENSIONS, is_service_name


def _norm_name(value) -> str:
    """Нормализует имя для сравнения (NFC + регистр)."""
    text = unicodedata.normalize("NFC", str(value or "")).strip()
    return text.casefold()


def _cell(sheet, row, col, default=""):
    """Безопасное чтение ячейки учебного плана."""
    try:
        return sheet.cell_value(row, col)
    except (IndexError, ValueError):
        return default


def _rpd_folders(year_path):
    """Каталоги, где может лежать РПД: сам год и подпапка практик ``pr``."""
    return (year_path, os.path.join(year_path, "pr"))


def _find_rpd(year_path, discipline_name) -> bool:
    """Ищет РПД по имени с учётом регистра и формы буквы «й»."""
    target = _norm_name(discipline_name)
    if not target:
        return False

    for folder in _rpd_folders(year_path):
        if not os.path.isdir(folder):
            continue
        try:
            names = os.listdir(folder)
        except OSError:
            continue

        for name in names:
            base, ext = os.path.splitext(name)
            if ext.lower() not in RPD_EXTENSIONS:
                continue
            if _norm_name(base) != target:
                continue
            if os.path.isfile(os.path.join(folder, name)):
                return True

    return False


def _check_disc(year_path, discipline_name):
    """Проверяет наличие РПД, ничего не переименовывая."""
    if _find_rpd(year_path, discipline_name):
        return True

    print(f"-----   РПД {discipline_name} отсутствует")
    return False


def _check_years(spec_doc, specialization_dir_path, spec):
    try:
        years_in_folders = [
            name
            for name in os.listdir(specialization_dir_path)
            if len(name) == 4 and name.isdigit()
            and os.path.isdir(os.path.join(specialization_dir_path, name))
        ]
    except OSError as exc:
        print(f"Не удалось прочитать {specialization_dir_path}: {exc}")
        return

    sheet_years = {
        spec_doc.sheet_by_index(i).name
        for i in range(1, spec_doc.nsheets)
        if len(spec_doc.sheet_by_index(i).name) == 4
        and spec_doc.sheet_by_index(i).name.isdigit()
    }

    for year in years_in_folders:
        if year not in sheet_years:
            print(f"{year} год отсутствует в учебном плане")

    for year in sorted(sheet_years):
        year_dir = os.path.join(RPD_DIR, spec, year)
        if not os.path.exists(year_dir):
            print(f"{year} год отсутствует в РПД")


def _check_year(spec_doc, year_path, year):
    print(f"--- {year} год")
    try:
        sheet = None
        for i in range(1, spec_doc.nsheets):
            cur_sheet = spec_doc.sheet_by_index(i)
            if cur_sheet.name == year:
                sheet = cur_sheet
                break

        if sheet is None:
            print(f"Лист {year} не найден")
            return

        disciplines = []
        for cur_row in range(sheet.nrows):
            if not _cell(sheet, cur_row, 0):
                break

            kind = str(_cell(sheet, cur_row, 3) or "")
            if "(Д)" in kind or "(Г)" in kind:
                continue

            discipline = str(_cell(sheet, cur_row, 4) or "").strip()
            if not discipline:
                continue

            disciplines.append(_norm_name(discipline))
            _check_disc(year_path, discipline)

        # Проверяем и сам год, и подпапку практик.
        for folder in _rpd_folders(year_path):
            if not os.path.isdir(folder):
                continue
            try:
                names = os.listdir(folder)
            except OSError as exc:
                print(f"Не удалось прочитать {folder}: {exc}")
                continue
            for file_name in names:
                if is_service_name(file_name):
                    continue

                file_path = os.path.join(folder, file_name)
                if not os.path.isfile(file_path):
                    continue

                cur_disc, ext = os.path.splitext(file_name)
                if ext.lower() not in RPD_EXTENSIONS:
                    continue

                if _norm_name(cur_disc) not in disciplines:
                    print(f"-----   РПД {cur_disc.strip()} лишняя")

    except Exception as exc:
        print(f"error while check {year} year. {exc}")


def _check_spec(spec):
    specialization_dir_path = os.path.join(RPD_DIR, spec)
    if not os.path.isdir(specialization_dir_path):
        print(f"НЕТ папки направления {spec}. {specialization_dir_path}")
        return False

    spec_info_path = os.path.join(
        DOP_INFO_DIR, build_result_filename(FileType.UP, spec=spec)
    )

    if not os.path.exists(spec_info_path):
        print(f"НЕТ информации по направлению {spec}. {spec_info_path}")
        return False

    print(f"Направление {spec}")

    try:
        spec_doc = xlrd.open_workbook(spec_info_path)
    except Exception as exc:
        print(f"Не удалось открыть {spec_info_path}: {exc}")
        return False

    try:
        _check_years(spec_doc, specialization_dir_path, spec)
    except Exception as exc:
        print(f"Ошибка проверки годов {spec}: {exc}")
        return False

    try:
        years = os.listdir(specialization_dir_path)
    except OSError as exc:
        print(f"Не удалось прочитать {specialization_dir_path}: {exc}")
        return False

    for year in years:
        if len(year) != 4 or not year.isdigit():
            continue
        year_path = os.path.join(specialization_dir_path, year)
        if not os.path.isdir(year_path):
            continue

        _check_year(spec_doc, year_path, year)

    return True


def check_rpds_with_up() -> int:
    """Проверяет РПД по учебным планам. Возвращает число проверенных
    направлений. Ошибка одного направления не останавливает остальные."""
    checked = 0
    try:
        entries = os.listdir(RPD_DIR)
    except OSError as exc:
        print(f"Не удалось прочитать {RPD_DIR}: {exc}")
        return 0

    for spec in entries:
        spec_path = os.path.join(RPD_DIR, spec)
        if is_service_name(spec) or not os.path.isdir(spec_path):
            continue
        if _check_spec(spec):
            checked += 1

    return checked
