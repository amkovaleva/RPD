"""Точка входа для ручного запуска шагов конвейера РПД.

Примеры::

    python main.py copy
    python main.py pdfs --force
    python main.py clean --dry-run

Без аргументов выполняется шаг ``copy`` (как раньше).
"""

from __future__ import annotations

import argparse
import os
import sys
from typing import Callable, Dict, List, Optional

from config import (
    ConfigError,
    RPD_OUTPUT_DIR,
    TITLES_DIR,
    validate_config,
)
from helpers.log import setup_logging


def _step_dirs(args) -> None:
    from helpers import make_oop_dirs_in

    make_oop_dirs_in(TITLES_DIR)


def _step_check(args) -> None:
    from generate_RPD import check_rpds_with_up

    check_rpds_with_up()


def _step_clean(args) -> None:
    from generate_RPD import clean_pdfs_of_rpd

    clean_pdfs_of_rpd(dry_run=args.dry_run)


def _step_pdfs(args) -> None:
    from generate_RPD import make_pdfs_of_rpd

    make_pdfs_of_rpd(force=args.force, dry_run=args.dry_run)


def _step_docx(args) -> None:
    from generate_RPD import convert_doc_to_docx

    convert_doc_to_docx(force=args.force, dry_run=args.dry_run)


def _step_literature(args) -> None:
    from generate_RPD import extract_literature

    extract_literature()


def _step_merge(args) -> None:
    from generate_RPD import make_whole_rpds

    make_whole_rpds(force=args.force, dry_run=args.dry_run)


def _step_copy(args) -> None:
    from generate_RPD import copy_dir

    copy_dir()


def _step_split(args) -> None:
    from generate_RPD import split_to_folders

    split_to_folders()


def _step_archives(args) -> None:
    from generate_RPD import create_rpd_archives

    create_rpd_archives(dry_run=args.dry_run)


def _step_oop(args) -> None:
    from helpers import copy_rpd_to_oop_dir

    copy_rpd_to_oop_dir()


STEPS: Dict[str, Callable] = {
    "dirs": _step_dirs,
    "check": _step_check,
    "clean": _step_clean,
    "pdfs": _step_pdfs,
    "docx": _step_docx,
    "literature": _step_literature,
    "merge": _step_merge,
    "copy": _step_copy,
    "split": _step_split,
    "archives": _step_archives,
    "oop": _step_oop,
}


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Шаги конвейера РПД. Без аргументов выполняется copy."
    )
    parser.add_argument(
        "steps",
        nargs="*",
        choices=sorted(STEPS),
        help="шаги через пробел (по умолчанию: copy)",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="пересобрать готовые файлы (для pdfs/docx/merge)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="только показать план, ничего не менять",
    )
    parser.add_argument(
        "--strict-config",
        action="store_true",
        help="остановиться, если обязательные каталоги не найдены",
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(argv)

    log = setup_logging()
    strict = args.strict_config or os.environ.get("RPD_STRICT_CONFIG") == "1"
    try:
        warnings = validate_config(
            required=("RPD_OUTPUT_DIR",),
            strict=strict,
        )
    except ConfigError as exc:
        log.error("%s", exc)
        return 2

    for warning in warnings:
        log.warning("%s", warning)

    log.info("Выходной каталог: %s", RPD_OUTPUT_DIR)

    failed = 0
    steps = args.steps or ["copy"]
    for name in steps:
        log.info("Шаг: %s", name)
        try:
            STEPS[name](args)
        except KeyboardInterrupt:
            log.warning("Прервано пользователем")
            return 130
        except Exception:
            failed += 1
            log.exception("Шаг %s завершился с ошибкой", name)

    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
