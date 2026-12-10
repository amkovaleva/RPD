"""
Централизованная конфигурация проекта DecanatScripts.

Загружает значения из .env (если существует) и предоставляет
доступ ко всем переменным окружения через свойства.
"""

import os
from pathlib import Path
from typing import Iterable, List, Tuple

from dotenv import load_dotenv

# Загружаем .env из корня проекта
_PROJECT_ROOT = Path(__file__).parent
ENV_FILE = _PROJECT_ROOT / ".env"
load_dotenv(ENV_FILE)
"""Файл с настройками; если его нет, используются значения по умолчанию."""

_CONFIG_DEFAULTS: set = set()


class ConfigError(RuntimeError):
    """Некорректная или неполная конфигурация."""


def _get_env(key: str, default: str = "") -> str:
    """Получить строковое значение из переменных окружения / .env."""
    return os.environ.get(key, default)


def _get_path_env(key: str, default: str) -> str:
    """Путь из окружения; при отсутствии запоминаем, что взят default."""
    value = _get_env(key, "")
    if value:
        return os.path.expandvars(os.path.expanduser(value))
    _CONFIG_DEFAULTS.add(key)
    return os.path.expandvars(os.path.expanduser(default))


def _get_int(key: str, default: int) -> int:
    """Получить целочисленное значение."""
    val = _get_env(key)
    if val:
        try:
            return int(val)
        except ValueError:
            pass
    return default


# =============================================================================
# Базовые диски и директории
# =============================================================================

YANDEX_DISK_DIR: str = _get_path_env("YANDEX_DISK_DIR", r"D:\YandexDisk")
"""Путь к Яндекс.Диску — исходные данные (можно переопределить в .env)."""

RPD_OUTPUT_DIR: str = _get_path_env(
    "RPD_OUTPUT_DIR",
    str(_PROJECT_ROOT.parent),
)
"""Путь к выходной директории РПД — вне Яндекс.Диска."""


# =============================================================================
# Диски NIR / Практика
# =============================================================================

Z_DRIVE_NIR_CORE: str = _get_path_env(
    "Z_DRIVE_NIR_CORE",
    r"Z:\NIR\NIRS 2024-2025",
)
"""Корень НИР (можно переопределить в .env)."""

Z_DRIVE_PRACTICE_CORE: str = _get_path_env(
    "Z_DRIVE_PRACTICE_CORE",
    r"Z:\NIR\ПРАКТИКА\2024_2025_ПРАКТИКА\2 семестр",
)
"""Корень практик (можно переопределить в .env)."""


# =============================================================================
# Учебный год
# =============================================================================

CURRENT_YEAR: int = _get_int("CURRENT_YEAR", 2026)
CURRENT_YEAR_STR: str = f"{CURRENT_YEAR}-{(CURRENT_YEAR + 1) % 100:02d}"
"""Текущий учебный год, например '2026-27'."""

CURRENT_SEMESTER: int = _get_int("CURRENT_SEMESTER", 2)
if CURRENT_SEMESTER not in (1, 2):
    CURRENT_SEMESTER = 2
"""Текущий семестр (1 или 2) — влияет на набор практик/НИР."""


# =============================================================================
# Путь к AI API (опционально)
# =============================================================================

AI_BASE_URL: str = _get_env("AI_BASE_URL", "")
AI_API_KEY: str = _get_env("AI_API_KEY", "")


# =============================================================================
# Путь к файлу с контрогентом (опционально)
# =============================================================================

KONTINGENT_FILE_PATH: str = _get_env("KONTINGENT_FILE_PATH", "")


# =============================================================================
# Динамические пути — Яндекс.Диск (исходные данные)
# =============================================================================

UP_DIR: str = os.path.join(
    YANDEX_DISK_DIR,
    rf"Документы зам. деканов\ООП\Планы и РУПы\_УП\{CURRENT_YEAR_STR}",
)
"""Учебные планы на текущий учебный год."""

RUP_DIR: str = os.path.join(
    YANDEX_DISK_DIR,
    rf"Документы зам. деканов\ООП\Планы и РУПы\_РУПЫ\{CURRENT_YEAR_STR}",
)
"""РУПы на текущий учебный год."""

DOP_INFO_DIR: str = os.path.join(UP_DIR, "ADD_INFO")
"""Дополнительная информация по учебным планам."""

MMM_DIR: str = os.path.join(
    YANDEX_DISK_DIR,
    r"РПД\Методические материалы",
)
"""Методические материалы."""

OOP_DIR: str = os.path.join(
    YANDEX_DISK_DIR,
    rf"РПД\Описания ООП\{CURRENT_YEAR_STR} уч. год",
)
"""Описания ООП."""

TITLE_INFO_PATH: str = os.path.join(
    YANDEX_DISK_DIR,
    r"Документы зам. деканов\ООП\Утверждение ООП\Реквизиты для титулов.xls",
)
"""Файл с реквизитами для титульных листов."""

CARDS_PATH: str = os.path.join(
    YANDEX_DISK_DIR,
    rf"Документы зам. деканов\Нагрузка\{CURRENT_YEAR_STR}",
)
"""Карточки нагрузки."""


# =============================================================================
# Динамические пути — выходная директория РПД (вне Яндекс.Диска)
# =============================================================================

RPD_DIR: str = os.path.join(RPD_OUTPUT_DIR, r"РПД")
"""Основная директория РПД."""

TITLES_DIR: str = os.path.join(
    RPD_OUTPUT_DIR,
    rf"РПД\_Титулы\{CURRENT_YEAR}",
)
"""Титульные листы."""

MERGED_RPD_DIR: str = os.path.join(
    RPD_OUTPUT_DIR,
    r"РПД\_Итог без подписей",
)
"""Итоговые РПД до подписи."""

NEED_STAMP_RPD_DIR: str = os.path.join(
    RPD_OUTPUT_DIR,
    r"РПД\_Итог для подписи",
)
"""РПД, готовые к подписи."""

STAMPED_RPD_DIR: str = os.path.join(
    RPD_OUTPUT_DIR,
    r"РПД\_Итог подписано",
)
"""Подписанные РПД."""

TOTAL_RPD_DIR: str = os.path.join(
    RPD_OUTPUT_DIR,
    r"РПД\_Итог",
)
"""Полная итоговая директория РПД."""


# =============================================================================
# Путь к подписанным РПД (внешний диск/раздел)
# =============================================================================

SIGNED_PATH: str = _get_path_env(
    "SIGNED_PATH",
    r"E:\РПД на подпись 2026-10-14\РПД подписано",
)
"""Каталог подписанных РПД (можно переопределить в .env)."""

SIGNED_RESULT_PATH: str = _get_path_env(
    "SIGNED_RESULT_PATH",
    r"E:\РПД на подпись 2026-10-14\РПД итог",
)
"""Каталог итоговых подписанных РПД (можно переопределить в .env)."""


# =============================================================================
# Проверка конфигурации
# =============================================================================

def defaulted_keys() -> List[str]:
    """Ключи, для которых не задано значение в окружении/.env."""
    return sorted(_CONFIG_DEFAULTS)


def validate_config(
    required: Iterable[str] = ("RPD_OUTPUT_DIR",),
    *,
    strict: bool = False,
) -> List[str]:
    """Проверяет конфигурацию и возвращает список предупреждений.

    Если ``strict=True``, при отсутствии обязательного каталога бросает
    :class:`ConfigError` вместо тихого продолжения работы.

    :param required: имена переменных, каталоги которых должны существовать
    :param strict: превратить ошибки в исключение
    """
    warnings: List[str] = []
    defaults = defaulted_keys()
    if defaults:
        warnings.append(
            "Не заданы в .env: " + ", ".join(defaults)
            + " — используются значения по умолчанию."
        )

    missing: List[Tuple[str, str]] = []
    for name in required:
        value = globals().get(name, "")
        if not value or not os.path.isdir(str(value)):
            missing.append((name, str(value)))

    for name, value in missing:
        warnings.append(f"Каталог {name} не найден: {value or '<пусто>'}")

    if strict and missing:
        details = "; ".join(f"{name}={value or '<пусто>'}" for name, value in missing)
        raise ConfigError(f"Некорректная конфигурация: {details}")

    return warnings


# =============================================================================
# Экспорт публичных переменных
# =============================================================================

__all__ = [
    "ENV_FILE",
    "ConfigError",
    "defaulted_keys",
    "validate_config",
    # Базовые диски
    "YANDEX_DISK_DIR",
    "RPD_OUTPUT_DIR",
    # NIR / Практика
    "Z_DRIVE_NIR_CORE",
    "Z_DRIVE_PRACTICE_CORE",
    # Учебный год
    "CURRENT_YEAR",
    "CURRENT_YEAR_STR",
    "CURRENT_SEMESTER",
    # AI API
    "AI_BASE_URL",
    "AI_API_KEY",
    # Контингент
    "KONTINGENT_FILE_PATH",
    # Исходные данные (Яндекс.Диск)
    "UP_DIR",
    "RUP_DIR",
    "DOP_INFO_DIR",
    "MMM_DIR",
    "OOP_DIR",
    "TITLE_INFO_PATH",
    "CARDS_PATH",
    # Выходные данные РПД
    "RPD_DIR",
    "TITLES_DIR",
    "MERGED_RPD_DIR",
    "NEED_STAMP_RPD_DIR",
    "STAMPED_RPD_DIR",
    "TOTAL_RPD_DIR",
    # Подписанные РПД
    "SIGNED_PATH",
    "SIGNED_RESULT_PATH",
]
