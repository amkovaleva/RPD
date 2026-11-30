"""
Централизованная конфигурация проекта DecanatScripts.

Загружает значения из .env (если существует) и предоставляет
доступ ко всем переменным окружения через свойства.
"""

import os
from pathlib import Path
from dotenv import load_dotenv

# Загружаем .env из корня проекта
_PROJECT_ROOT = Path(__file__).parent
load_dotenv(_PROJECT_ROOT / ".env")


def _get_env(key: str, default: str = "") -> str:
    """Получить строковое значение из переменных окружения / .env."""
    return os.environ.get(key, default)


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
# Диски и базовые пути
# =============================================================================

YANDEX_DISK_DIR: str = _get_env(
    "YANDEX_DISK_DIR",
    r"D:\YandexDisk"
)

Z_DRIVE_NIR_CORE: str = _get_env(
    "Z_DRIVE_NIR_CORE",
    r"Z:\NIR\NIRS 2024-2025"
)

Z_DRIVE_PRACTICE_CORE: str = _get_env(
    "Z_DRIVE_PRACTICE_CORE",
    r"Z:\NIR\ПРАКТИКА\2024_2025_ПРАКТИКА\2 семестр"
)

# =============================================================================
# Учебный год
# =============================================================================

CURRENT_YEAR: int = _get_int("CURRENT_YEAR", 2026)
CURRENT_YEAR_STR: str = f"{CURRENT_YEAR}-{str(CURRENT_YEAR + 1)[-2:]}"  # e.g. "2026-27"

# =============================================================================
# Путь к AI API
# =============================================================================

AI_BASE_URL: str = _get_env("AI_BASE_URL", "https://closeai.com.ru/v1")
AI_API_KEY: str = _get_env("AI_API_KEY", "")

# =============================================================================
# Динамические пути (формируются на основе базовых директорий)
# =============================================================================

UP_DIR: str = os.path.join(YANDEX_DISK_DIR, rf"Документы зам. деканов\ООП\Планы и РУПы\_УП\{CURRENT_YEAR_STR}")
RUP_DIR: str = os.path.join(YANDEX_DISK_DIR, rf"Документы зам. деканов\ООП\Планы и РУПы\_РУПЫ\{CURRENT_YEAR_STR}")
DOP_INFO_DIR: str = os.path.join(UP_DIR, "ADD_INFO")

RPD_DIR: str = os.path.join(YANDEX_DISK_DIR, r"РПД\РПД")
TITLES_DIR: str = os.path.join(YANDEX_DISK_DIR, rf"РПД\РПД\_Титулы\{CURRENT_YEAR}")

MERGED_RPD_DIR: str = os.path.join(YANDEX_DISK_DIR, r"РПД\РПД\_Итог без подписей")
NEED_STAMP_RPD_DIR: str = os.path.join(YANDEX_DISK_DIR, r"РПД\РПД\_Итог для подписи")
STAMPED_RPD_DIR: str = os.path.join(YANDEX_DISK_DIR, r"РПД\РПД\_Итог подписано")
TOTAL_RPD_DIR: str = os.path.join(YANDEX_DISK_DIR, r"РПД\РПД\_Итог")

MMM_DIR: str = os.path.join(YANDEX_DISK_DIR, r"РПД\Методические материалы")
OOP_DIR: str = os.path.join(YANDEX_DISK_DIR, rf"РПД\Описания ООП\{CURRENT_YEAR_STR} уч. год")

TITLE_INFO_PATH: str = os.path.join(
    YANDEX_DISK_DIR,
    r"Документы зам. деканов\ООП\Утверждение ООП\Реквизиты для титулов.xls"
)

CARDS_PATH: str = os.path.join(
    YANDEX_DISK_DIR,
    rf"Документы зам. деканов\Нагрузка\{CURRENT_YEAR_STR}"
)

# Путь к RPD на подпись (E:\ — внешний диск/раздел)
SIGNED_PATH: str = _get_env(
    "SIGNED_PATH",
    r"E:\РПД на подпись 2026-10-14\РПД подписано"
)
SIGNED_RESULT_PATH: str = _get_env(
    "SIGNED_RESULT_PATH",
    r"E:\РПД на подпись 2026-10-14\РПД итог"
)

# =============================================================================
# Путь к файлу с контрольными по количеству студентов
# =============================================================================

KONTINGENT_FILE_PATH: str = _get_env("KONTINGENT_FILE_PATH", "")

__all__ = [
    "YANDEX_DISK_DIR",
    "Z_DRIVE_NIR_CORE",
    "Z_DRIVE_PRACTICE_CORE",
    "CURRENT_YEAR",
    "CURRENT_YEAR_STR",
    "AI_BASE_URL",
    "AI_API_KEY",
    "UP_DIR",
    "RUP_DIR",
    "DOP_INFO_DIR",
    "RPD_DIR",
    "TITLES_DIR",
    "MERGED_RPD_DIR",
    "NEED_STAMP_RPD_DIR",
    "STAMPED_RPD_DIR",
    "TOTAL_RPD_DIR",
    "MMM_DIR",
    "OOP_DIR",
    "TITLE_INFO_PATH",
    "CARDS_PATH",
    "SIGNED_PATH",
    "SIGNED_RESULT_PATH",
    "KONTINGENT_FILE_PATH",
]
