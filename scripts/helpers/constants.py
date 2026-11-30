from config import CURRENT_YEAR


def get_spec_level(code: str) -> int:
    """Уровень ООП по коду: 3=бакалавриат, 4=магистратура, 5=аспирантура."""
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
        "groups_count": [1, 1, 1, 1],
        "student_count": [25, 32, 30, 17],
        "from_year": None,
        "to_year": None,
    },
    "100501_00": {
        "short": "КБ",
        "name": "Компьютерная безопасность",
        "profile": "Математические методы защиты информации",
        "groups": ["КБ-11СО", "КБ-21СО", "КБ-31СО", "КБ-41СО", "КБ-51СО", "КБ-61СО"],
        "groups_count": [1, 1, 1, 1, 1, 1],
        "student_count": [27, 29, 25, 19, 31, 20],
        "from_year": None,
        "to_year": None,
    },
    "100401_02": {
        "short": "ИБ",
        "name": "Информационная безопасность",
        "profile": "Управление информационной безопасностью",
        "groups": ["ИБМ-11МО", "ИБМ-21МО"],
        "groups_count": [1, 1],
        "student_count": [5, 6],
        "from_year": None,
        "to_year": 2025,
    },
    "010302_03": {
        "short": "ПМИ",
        "name": "Прикладная математика и информатика",
        "profile": "Прикладное программирование и информационные технологии",
        "groups": ["ПМИ-13БО, ПМИ_ТОП-11БО, ПМИ_ТОП-12БО",
                   "ПМИ-21БО, ПМИ-22БО, ПМИ-23БО",
                   "ПМИ-31БО, ПМИ-32БО, ПМИ-33БО",
                   "ПМИ-41БО, ПМИ-42БО, ПМИ-43БО"],
        "groups_count": [3, 3, 3, 3],
        "student_count": [55, 28 + 29 + 17, 23 + 27 + 19, 20 + 18 + 13],
        "from_year": None,
        "to_year": None,
    },
    "010302_06": {
        "short": "ПМИ",
        "name": "Прикладная математика и информатика",
        "profile": "ПМИ+: науки о данных",
        "groups": ["ПМИ-16БО", "ПМИ-26БО", "ПМИ-36БО", "ПМИ-46БО"],
        "groups_count": [1, 1, 1, 1],
        "student_count": [20, 20, 20, 20],
        "from_year": 2026,
        "to_year": None,
    },
    "010402_01": {
        "short": "ПМИ",
        "name": "Прикладная математика и информатика",
        "profile": "Математическое моделирование и численные методы",
        "groups": ["ПМИ-11МО", "ПМИ-21МО"],
        "groups_count": [1, 1],
        "student_count": [15, 20],
        "from_year": None,
        "to_year": None,
    },
    "020301_01": {
        "short": "МКН",
        "name": "Математика и компьютерные науки",
        "profile": "Программирование, алгоритмы и анализ данных",
        "groups": ["МКН-11БО", "МКН-21БО", "МКН-31БО", "МКН-41БО"],
        "groups_count": [0, 1, 1, 1],
        "student_count": [0, 24, 24, 12],
        "from_year": None,
        "to_year": 2025,
    },
    "020301_02": {
        "short": "МКН",
        "name": "Математика и компьютерные науки",
        "profile": "Машинное обучение и основы программной инженерии",
        "groups": ["МКН-12БО", "МКН-22БО", "МКН-22БО", "МКН-22БО"],
        "groups_count": [1, 1, 1, 1],
        "student_count": [25, 25, 25, 25],
        "from_year": 2026,
        "to_year": None,
    },
    "020401_01": {
        "short": "МКН",
        "name": "Математика и компьютерные науки",
        "profile": "Компьютерная математика",
        "groups": ["МКН-11МО", "МКН-21МО"],
        "groups_count": [1, 1],
        "student_count": [6, 6],
        "from_year": None,
        "to_year": None,
    },
}

SPEC_CODES = list(SPEC_INFO.keys())

# 4-летние программы (бакалавриат) — второй семестр с сокращённой сеткой
SPEC_CODES_WITH_SHORT_2_SEM = [
    code for code in SPEC_CODES if get_spec_level(code) == 4
]


def get_spec_names_by_year(year: int = CURRENT_YEAR) -> dict:
    """Расширить SPEC_INFO по годам приёма.

    :return: {code_год: [name, profile]}
    """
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
    "SPEC_CODES_WITH_SHORT_2_SEM",
    "SPEC_DATA",
    "APPROUWE_INFO",
    "get_spec_level",
    "get_spec_names_by_year",
]
