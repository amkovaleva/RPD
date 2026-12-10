"""Единая настройка логирования."""

from __future__ import annotations

import logging
import os
import sys


def setup_logging(level: str | None = None) -> logging.Logger:
    """Настраивает корневой логгер и возвращает логгер ``rpd``."""
    level = (level or os.environ.get("RPD_LOG_LEVEL", "INFO")).upper()
    numeric = getattr(logging, level, logging.INFO)

    if not logging.getLogger().handlers:
        logging.basicConfig(
            level=numeric,
            format="%(asctime)s %(levelname)s %(name)s: %(message)s",
            datefmt="%H:%M:%S",
            stream=sys.stdout,
        )

    return logging.getLogger("rpd")
