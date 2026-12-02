import os
import sys
import argparse


def remove_word_temp_files(root_dir: str, dry_run: bool = False, verbose: bool = False) -> int:
    """
    Рекурсивно удаляет служебные файлы Word (начинающиеся с '~$') в указанной папке.

    :param root_dir: Корневая папка для обхода.
    :param dry_run: Если True, только показывает, что было бы удалено, но не удаляет.
    :param verbose: Если True, выводит каждую обработанную папку/файл.
    :return: Количество удалённых (или найденных при dry_run) файлов.
    """
    if not os.path.isdir(root_dir):
        print(f"Ошибка: '{root_dir}' не является папкой или не существует.", file=sys.stderr)
        return -1

    removed_count = 0

    for current_root, dirs, files in os.walk(root_dir):
        # Пропускаем скрытые папки (например, .git) — по желанию можно убрать
        dirs[:] = [d for d in dirs if not d.startswith('.')]

        for filename in files:
            if filename.startswith('~$'):
                full_path = os.path.join(current_root, filename)
                try:
                    if dry_run:
                        print(f"[dry-run] Будет удалён: {full_path}")
                    else:
                        os.remove(full_path)
                        if verbose:
                            print(f"Удалён: {full_path}")
                    removed_count += 1
                except PermissionError:
                    print(f"Нет прав на удаление: {full_path}", file=sys.stderr)
                except OSError as e:
                    print(f"Ошибка при удалении {full_path}: {e}", file=sys.stderr)

    return removed_count


def main():
    parser = argparse.ArgumentParser(
        description="Рекурсивно удаляет служебные файлы Word (~$*) в указанной папке."
    )
    parser.add_argument(
        "path",
        nargs="?",
        default=".",
        help="Папка для обработки (по умолчанию: текущая)."
    )
    parser.add_argument(
        "-n", "--dry-run",
        action="store_true",
        help="Показать, какие файлы будут удалены, но не удалять их."
    )
    parser.add_argument(
        "-v", "--verbose",
        action="store_true",
        help="Выводить каждый удалённый файл."
    )
    args = parser.parse_args()

    count = remove_word_temp_files(args.path, dry_run=args.dry_run, verbose=args.verbose)

    if count >= 0:
        action = "найдено" if args.dry_run else "удалено"
        print(f"\nИтого {action}: {count} файл(ов).")

root = r"C:\Users\Kovaleva_new\GitHub\RPD\РПД"
# print(os.path.exists(root))   # True?
# print(os.path.isdir(root))    # True?
# print(os.listdir(root)[:10])  # чт

count = remove_word_temp_files(root)

if count >= 0:
    action = "удалено"
    print(f"\nИтого {action}: {count} файл(ов).")
