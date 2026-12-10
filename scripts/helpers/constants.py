"""Справочники направлений, сроков обучения и реквизитов."""

from __future__ import annotations

from config import CURRENT_YEAR


def get_spec_level(code: str) -> int:
    """Срок обучения по коду направления (4/2/6 лет).

    ``0`` — код неизвестного формата. Раньше функция падала на коротком
    коде (``IndexError``).
    """
    if not code or len(code) < 4 or not code[3].isdigit():
        return 0
    level = code[3]
    if level == "3":
        return 4
    if level == "4":
        return 2
    if level == "5":
        return 6
    return 0


# =============================================================================
# Единый словарь SPEC_INFO: все данные по направлению в одном месте
# =============================================================================
SPEC_INFO = {
    "100301_01": {
        "short": "ИБ",
        "name": "Информационная безопасность",
        "profile": "Безопасность компьютерных систем (в сфере информационных технологий)",
        "groups": ["ИБ-11БО", "ИБ-21БО", "ИБ-31БО", "ИБ-41БО"],
        "from_year": None,
        "to_year": None,
    },
    "100501_00": {
        "short": "КБ",
        "name": "Компьютерная безопасность",
        "profile": "Математические методы защиты информации",
        "groups": ["КБ-11СО", "КБ-21СО", "КБ-31СО", "КБ-41СО", "КБ-51СО", "КБ-61СО"],
        "from_year": None,
        "to_year": None,
    },
    "100401_02": {
        "short": "ИБ",
        "name": "Информационная безопасность",
        "profile": "Управление информационной безопасностью",
        "groups": ["ИБМ-11МО", "ИБМ-21МО"],
        "from_year": None,
        "to_year": 2025,
    },
    "010302_03": {
        "short": "ПМИ",
        "name": "Прикладная математика и информатика",
        "profile": "Прикладное программирование и информационные технологии",
        "groups": [
            "ПМИ-13БО", "ПМИ_ТОП-11БО", "ПМИ_ТОП-12БО",
            "ПМИ-21БО", "ПМИ-22БО", "ПМИ-23БО",
            "ПМИ-31БО", "ПМИ-32БО", "ПМИ-33БО",
            "ПМИ-41БО", "ПМИ-42БО", "ПМИ-43БО",
        ],
        "from_year": None,
        "to_year": None,
    },
    "010302_06": {
        "short": "ПМИ",
        "name": "Прикладная математика и информатика",
        "profile": "ПМИ+: науки о данных",
        "groups": ["ПМИ-16БО", "ПМИ-26БО", "ПМИ-36БО", "ПМИ-46БО"],
        "from_year": 2026,
        "to_year": None,
    },
    "010402_01": {
        "short": "ПМИ",
        "name": "Прикладная математика и информатика",
        "profile": "Математическое моделирование и численные методы",
        "groups": ["ПМИ-11МО", "ПМИ-21МО"],
        "from_year": None,
        "to_year": None,
    },
    "020301_01": {
        "short": "МКН",
        "name": "Математика и компьютерные науки",
        "profile": "Программирование, алгоритмы и анализ данных",
        "groups": ["МКН-11БО", "МКН-21БО", "МКН-31БО", "МКН-41БО"],
        "from_year": None,
        "to_year": 2025,
    },
    "020301_02": {
        "short": "МКН",
        "name": "Математика и компьютерные науки",
        "profile": "Машинное обучение и основы программной инженерии",
        "groups": ["МКН-12БО", "МКН-22БО", "МКН-32БО", "МКН-42БО"],
        "from_year": 2026,
        "to_year": None,
    },
    "020401_01": {
        "short": "МКН",
        "name": "Математика и компьютерные науки",
        "profile": "Компьютерная математика",
        "groups": ["МКН-11МО", "МКН-21МО"],
        "from_year": None,
        "to_year": None,
    },
}

SPEC_CODES = list(SPEC_INFO.keys())


def get_spec_names_by_year(year: int | None = None) -> dict:
    """Расширить SPEC_INFO по годам приёма.

    :param year: текущий год приёма; по умолчанию ``CURRENT_YEAR``
    :return: {код_год: [name, profile]}
    """
    year = CURRENT_YEAR if year is None else year
    res = {}
    for code, info in SPEC_INFO.items():
        level = get_spec_level(code)
        if not level:
            continue
        for i in range(level):
            cur_year = year - i
            from_year = info["from_year"]
            to_year = info["to_year"]
            if from_year is not None and cur_year < from_year:
                continue
            if to_year is not None and cur_year > to_year:
                continue
            res[f"{code}_{cur_year}"] = [info["name"], info["profile"]]
    return res


def refresh_spec_data(year: int | None = None) -> dict:
    """Пересчитать ``SPEC_DATA`` (например, после смены ``CURRENT_YEAR``)."""
    global SPEC_DATA
    SPEC_DATA = get_spec_names_by_year(year)
    return SPEC_DATA


SPEC_DATA = get_spec_names_by_year()


APPROUWE_INFO: dict[int, str] = {
    2026: "19 мая 2026 г.",
    2025: "20 мая 2025 г.",
    2024: "21 мая 2024 г.",
    2023: "23 мая 2023 г.",
    2022: "24 мая 2022 г.",
    2021: "18 мая 2021 г.",
    2020: "18 мая 2020 г.",
}


__all__ = [
    "SPEC_INFO",
    "SPEC_CODES",
    "SPEC_DATA",
    "APPROUWE_INFO",
    "get_spec_level",
    "get_spec_names_by_year",
    "refresh_spec_data",
]
