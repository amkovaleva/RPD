import os
import sys
import zipfile
import argparse
import hashlib
from xml.etree import ElementTree as ET

W_NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def extract_docx_text(path: str) -> str:
    """Извлекает текст из .docx, нормализует пробелы."""
    with zipfile.ZipFile(path) as z:
        with z.open('word/document.xml') as f:
            tree = ET.parse(f)
    root = tree.getroot()

    paragraphs = []
    for p in root.iter(f'{W_NS}p'):
        texts = [t.text or '' for t in p.iter(f'{W_NS}t')]
        paragraphs.append(''.join(texts))

    return '\n'.join(paragraphs).strip()


def docx_text_hash(path: str):
    """Хэш нормализованного текста .docx. None, если файл не читается."""
    try:
        text = extract_docx_text(path)
        return hashlib.sha256(text.encode('utf-8')).hexdigest()
    except Exception:
        return None


def relpath_from(root: str, path: str) -> str:
    """Относительный путь от корня (для сопоставления структур)."""
    return os.path.relpath(path, root)


def collect_docx_map(root: str) -> dict:
    """
    Рекурсивно собирает все .docx в директории root.
    Возвращает { относительный_путь_от_root : абсолютный_путь }.
    Служебные ~$ файлы пропускаются.
    """
    result = {}
    for current_root, dirs, files in os.walk(root):
        for f in files:
            if f.lower().endswith('.docx') and not f.startswith('~$'):
                abs_path = os.path.join(current_root, f)
                rel = relpath_from(root, abs_path).replace('\\', '/')
                result[rel] = abs_path
    return result


def is_year_dir(name: str, year_len: int = 4) -> bool:
    prefix = name[:year_len]
    return len(prefix) == year_len and prefix.isdigit()


def compare_dirs(dir_a: str, dir_b: str, year_len: int = 4, verbose: bool = False):
    """
    Сравнивает две директории с одинаковой структурой.
    Сравнение идёт по относительным путям .docx-файлов и по их тексту.
    """
    map_a = collect_docx_map(dir_a)
    map_b = collect_docx_map(dir_b)

    if verbose:
        print(f"Файлов .docx в A ({dir_a}): {len(map_a)}")
        print(f"Файлов .docx в B ({dir_b}): {len(map_b)}")

    only_a = sorted(set(map_a) - set(map_b))
    only_b = sorted(set(map_b) - set(map_a))
    common = sorted(set(map_a) & set(map_b))

    # Фильтруем по годам приёма (первые year_len символов имени папки-года в пути)
    def year_of(rel_path: str):
        parts = rel_path.split('/')
        for part in parts:
            if is_year_dir(part, year_len):
                return part[:year_len]
        return None

    # --- Файлы только в A ---
    if only_a:
        print(f"\n=== Файлы только в A ({len(only_a)}) ===")
        for rel in only_a:
            print(f"  [ТОЛЬКО В A] {rel}")

    # --- Файлы только в B ---
    if only_b:
        print(f"\n=== Файлы только в B ({len(only_b)}) ===")
        for rel in only_b:
            print(f"  [ТОЛЬКО В B] {rel}")

    # --- Общие файлы: сравнение контента ---
    diffs = []
    unreadable = []
    for rel in common:
        h_a = docx_text_hash(map_a[rel])
        h_b = docx_text_hash(map_b[rel])
        if h_a is None or h_b is None:
            unreadable.append(rel)
            continue
        if h_a != h_b:
            diffs.append(rel)

    if diffs:
        print(f"\n=== Файлы с отличающимся содержимым ({len(diffs)}) ===")
        # Группируем по году для наглядности
        by_year = {}
        for rel in diffs:
            y = year_of(rel) or '(без года)'
            by_year.setdefault(y, []).append(rel)
        for y in sorted(by_year):
            print(f"\n  --- Год {y} ---")
            for rel in by_year[y]:
                print(f"    [ОТЛИЧАЕТСЯ] {rel}")
                print(f"        A: {map_a[rel]}")
                print(f"        B: {map_b[rel]}")

    if unreadable:
        print(f"\n=== Файлы, которые не удалось прочитать ({len(unreadable)}) ===")
        for rel in unreadable:
            print(f"  [НЕ ЧИТАЕТСЯ] {rel}")

    # --- Итог ---
    print("\n=== ИТОГ ===")
    print(f"  Только в A:            {len(only_a)}")
    print(f"  Только в B:            {len(only_b)}")
    print(f"  Отличается содержимое: {len(diffs)}")
    print(f"  Не читается:           {len(unreadable)}")
    print(f"  Совпадает:             {len(common) - len(diffs) - len(unreadable)}")


def main():
    parser = argparse.ArgumentParser(
        description="Сравнивает .docx-файлы в двух директориях с одинаковой структурой."
    )
    parser.add_argument("dir_a", help="Первая директория (эталон).")
    parser.add_argument("dir_b", help="Вторая директория (для сравнения).")
    parser.add_argument("--year-len", type=int, default=4,
                        help="Сколько первых символов имени папки считать годом (по умолчанию 4).")
    parser.add_argument("-v", "--verbose", action="store_true", help="Подробный вывод.")
    args = parser.parse_args()

    if not os.path.isdir(args.dir_a):
        print(f"Ошибка: '{args.dir_a}' — не папка или не существует.", file=sys.stderr)
        sys.exit(1)
    if not os.path.isdir(args.dir_b):
        print(f"Ошибка: '{args.dir_b}' — не папка или не существует.", file=sys.stderr)
        sys.exit(1)

    compare_dirs(args.dir_a, args.dir_b, year_len=args.year_len, verbose=args.verbose)


dir_from = r"C:\Users\Kovaleva_new\YandexDisk\Аннотации на доработку 2022-23\РПД\РПД по годам приема"
dir_to = r"C:\Users\Kovaleva_new\GitHub\RPD\РПД"
compare_dirs(dir_from, dir_to)
