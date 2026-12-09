"""Извлекает раздел литературы из РПД в формате .docx и сохраняет в Excel.

Модуль не запускается сам по себе — вызовите :func:`extract_literature`.

Ожидаемая структура каталогов:

    <root>/
        010302_03/          <- код направления
            2023/           <- год приёма
                *.docx
            ...

Для каждого файла ищется заголовок:

    "Перечень основной и дополнительной учебной литературы, ресурсов
     информационно-телекоммуникационной сети «Интернет»"

Текст собирается до одного из заголовков:

    "Образовательные технологии, в том числе электронное обучение и
     дистанционные образовательные технологии, используемые при
     осуществлении образовательного процесса"

    "Материально-техническая база, необходимая для осуществления
     образовательного процесса"

Файлы .doc не обрабатываются: в конце печатается их список.
"""

from __future__ import annotations

import os
import re
import sys
from concurrent.futures import ProcessPoolExecutor, as_completed
from typing import Iterator, List, Optional, Sequence, Tuple

from config import RPD_DIR

try:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn
except ImportError:  # pragma: no cover
    print("Не установлен python-docx. Выполните: pip install python-docx",
          file=sys.stderr)
    raise

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
except ImportError:  # pragma: no cover
    print("Не установлен openpyxl. Выполните: pip install openpyxl",
          file=sys.stderr)
    raise

__all__ = ["extract_literature", "extract_literature_from_docx"]


# ---------------------------------------------------------------------------
# Константы поиска
# ---------------------------------------------------------------------------

# Ключи намеренно без «Интернет», чтобы не зависеть от кавычек.
# Более короткие варианты нужны на случай иного окончания заголовка
# или разрыва строки.
LITERATURE_KEYS: Tuple[str, ...] = (
    "перечень основной и дополнительной учебной литературы, "
    "ресурсов информационно-телекоммуникационной сети",
    "перечень основной и дополнительной учебной литературы",
    "перечень основной и дополнительной литературы",
)

END_KEYS: Tuple[str, ...] = (
    "образовательные технологии, в том числе электронное обучение",
    "материально-техническая база, необходимая для осуществления "
    "образовательного процесса",
    "материально-техническая база",
    "материально-техническое обеспечение",
)

EXCEL_CELL_LIMIT = 32_767

# Управляющие символы, которые openpyxl отказывается записывать в ячейку.
_ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# Через сколько обработанных файлов печатать строку прогресса.
PROGRESS_STEP = 100


# ---------------------------------------------------------------------------
# Вспомогательные структуры и функции
# ---------------------------------------------------------------------------

class Block:
    """Абзац документа (в том числе внутри таблицы)."""

    __slots__ = ("text", "style")

    def __init__(self, text: str, style: str = "") -> None:
        self.text = text
        self.style = style


def norm(value: str) -> str:
    """Нормализует текст для устойчивого поиска заголовков."""
    s = (value or "").replace("\u00a0", " ").replace("\u200b", "")
    s = (
        s.replace("«", '"')
        .replace("»", '"')
        .replace("“", '"')
        .replace("”", '"')
        .replace("–", "-")
        .replace("—", "-")
        .replace("−", "-")
    )
    s = s.lower()
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def _iter_element(element, parent) -> Iterator[Block]:
    """
    Обходит элементы документа в порядке следования, включая таблицы
    и блоки структурированного документа (w:sdt).
    """
    for child in element.iterchildren():
        tag = child.tag

        if tag == qn("w:p"):
            paragraph = Paragraph(child, parent)
            try:
                style = paragraph.style.name if paragraph.style is not None else ""
            except Exception:
                style = ""
            yield Block(paragraph.text or "", style)

        elif tag == qn("w:tbl"):
            table = Table(child, parent)
            try:
                rows = list(table.rows)
            except Exception:
                rows = []
            for row in rows:
                # У горизонтально объединённых ячеек row.cells возвращает
                # одну и ту же ячейку несколько раз — пропускаем повторы.
                seen = set()
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    yield from _iter_element(cell._tc, cell)

        elif tag == qn("w:sdt"):
            content = child.find(qn("w:sdtContent"))
            if content is not None:
                yield from _iter_element(content, parent)


def iter_blocks(doc) -> Iterator[Block]:
    """Все абзацы документа в порядке появления (с учётом таблиц)."""
    yield from _iter_element(doc.element.body, doc)


def looks_like_toc(block: Block) -> bool:
    """Похож ли абзац на строку оглавления."""
    style = (block.style or "").lower()
    if "toc" in style or "оглавлен" in style or "содержание" in style:
        return True

    # Строка оглавления часто заканчивается номером страницы,
    # отделённым табуляцией, точками или несколькими пробелами.
    if re.search(r"(?:\.{2,}|\t|\s{2,})\s*\d{1,4}\s*$", block.text or ""):
        return True
    return False


def _find_heading_spans(
    blocks: Sequence[Block], norm_texts: Sequence[str]
) -> List[Tuple[int, int]]:
    """
    Ищет вхождения заголовка литературы.

    Возвращает список пар (начало_заголовка, индекс_после_заголовка).
    Заголовок может быть разбит на два соседних абзаца.
    """
    spans: List[Tuple[int, int]] = []
    n = len(blocks)
    i = 0
    while i < n:
        if any(key in norm_texts[i] for key in LITERATURE_KEYS):
            spans.append((i, i + 1))
            i += 1
            continue

        if i + 1 < n and norm_texts[i] and norm_texts[i + 1]:
            joined = norm(blocks[i].text + " " + blocks[i + 1].text)
            if any(key in joined for key in LITERATURE_KEYS):
                spans.append((i, i + 2))
                i += 2
                continue

        i += 1
    return spans


def _is_end_at(
    blocks: Sequence[Block], norm_texts: Sequence[str], index: int
) -> bool:
    """Начинается ли в позиции index следующий раздел."""
    if any(key in norm_texts[index] for key in END_KEYS):
        return True

    # Заголовок следующего раздела тоже может быть разбит на два абзаца.
    if index + 1 < len(blocks) and norm_texts[index] and norm_texts[index + 1]:
        joined = norm(blocks[index].text + " " + blocks[index + 1].text)
        if any(key in joined for key in END_KEYS):
            return True

    return False


def _collect_literature_text(
    blocks: Sequence[Block],
    norm_texts: Sequence[str],
    heading_end: int,
) -> str:
    """Собирает текст от heading_end до начала следующего раздела."""
    n = len(blocks)
    content: List[str] = []
    j = heading_end

    while j < n:
        text_norm = norm_texts[j]

        if _is_end_at(blocks, norm_texts, j):
            break

        # Повторный заголовок литературы (например, в оглавлении).
        if any(key in text_norm for key in LITERATURE_KEYS):
            break

        content.append(blocks[j].text)
        j += 1

    lines: List[str] = []
    for line in content:
        cleaned = (line or "").replace("\u00a0", " ").strip()
        if cleaned:
            lines.append(cleaned)

    return "\n".join(lines)


def extract_literature_from_docx(docx_path: str) -> Optional[str]:
    """Возвращает текст раздела литературы или None."""
    doc = Document(docx_path)
    blocks = list(iter_blocks(doc))
    if not blocks:
        return None

    norm_texts = [norm(block.text) for block in blocks]
    spans = _find_heading_spans(blocks, norm_texts)
    if not spans:
        return None

    candidates: List[Tuple[str, bool, int]] = []
    for start, heading_end in spans:
        text = _collect_literature_text(blocks, norm_texts, heading_end)
        if text:
            candidates.append((text, looks_like_toc(blocks[start]), start))

    if not candidates:
        return None

    # Сначала пробуем не строки оглавления. Если таких нет — берём всё.
    non_toc = [candidate for candidate in candidates if not candidate[1]]
    pool = non_toc or candidates

    # Настоящий раздел обычно самый длинный: вхождение в оглавлении
    # обрывается на следующей строке оглавления.
    best_text, _is_toc, _start = max(pool, key=lambda item: len(item[0]))
    return best_text


# ---------------------------------------------------------------------------
# Обход каталогов
# ---------------------------------------------------------------------------

def _file_kind(path: str) -> str:
    """Определяет реальный формат файла по сигнатуре."""
    try:
        with open(path, "rb") as handle:
            head = handle.read(8)
    except OSError:
        return "unknown"

    if head[:2] == b"PK":
        return "zip"  # .docx / .docm
    if head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "ole"  # старый .doc
    if head[:5].lower() == b"{\\rtf":
        return "rtf"
    return "unknown"


def _iter_docx_files(root: str) -> Tuple[List[Tuple[str, str, str]], List[str]]:
    """Собирает .docx-задачи и отдельно список .doc-файлов.

    Возвращает (задачи, doc-файлы), где задача — это
    ``(направление, год, полный_путь)``.
    """
    if not os.path.isdir(root):
        raise FileNotFoundError(f"Каталог не найден: {root}")

    tasks: List[Tuple[str, str, str]] = []
    doc_files: List[str] = []

    for direction in sorted(os.listdir(root)):
        if direction.startswith("_"):
            continue

        direction_path = os.path.join(root, direction)
        if not os.path.isdir(direction_path):
            continue

        for year in sorted(os.listdir(direction_path)):
            if not re.fullmatch(r"\d{4}", year):
                continue

            year_path = os.path.join(direction_path, year)
            if not os.path.isdir(year_path):
                continue

            for dirpath, dirnames, filenames in os.walk(year_path):
                dirnames.sort()
                for filename in sorted(filenames):
                    if filename.startswith("~$"):
                        continue

                    ext = os.path.splitext(filename)[1].lower()
                    full_path = os.path.join(dirpath, filename)

                    if ext == ".doc":
                        doc_files.append(full_path)
                    elif ext == ".docx":
                        # Иногда .docx — это на самом деле старый .doc.
                        if _file_kind(full_path) == "ole":
                            doc_files.append(full_path)
                        else:
                            tasks.append((direction, year, full_path))

    return tasks, doc_files


# ---------------------------------------------------------------------------
# Параллельная обработка
# ---------------------------------------------------------------------------

def _extract_task(task: Tuple[str, str, str]):
    """Обрабатывает один .docx. Выполняется в процессе-воркере."""
    direction, year, path = task
    discipline = os.path.splitext(os.path.basename(path))[0]

    try:
        literature = extract_literature_from_docx(path)
    except Exception as exc:
        return direction, year, discipline, f"ОШИБКА: {exc}", "error"

    if literature:
        return direction, year, discipline, literature, "ok"
    return direction, year, discipline, "НЕ НАЙДЕНО", "not_found"


def _default_workers() -> int:
    raw = os.environ.get("RPD_LITERATURE_WORKERS", "").strip()
    if raw.isdigit() and int(raw) > 0:
        return int(raw)
    return max(1, min(8, os.cpu_count() or 4))


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

SHEET_TITLE = "Литература"
TABLE_HEADERS = ("Направление", "Год приема", "Дисциплина", "Литература")
COLUMN_WIDTHS = {"A": 18, "B": 12, "C": 45, "D": 110}
FREEZE_PANES = "A2"

# Стили openpyxl неизменяемы — их можно безопасно переиспользовать.
HEADER_FONT = Font(bold=True)
HEADER_ALIGNMENT = Alignment(vertical="center", wrap_text=True)
BODY_ALIGNMENT = Alignment(vertical="top", wrap_text=True)


def clip_for_excel(text: str) -> str:
    text = _ILLEGAL_XLSX_CHARS.sub(" ", text)
    if len(text) <= EXCEL_CELL_LIMIT:
        return text
    return text[: EXCEL_CELL_LIMIT - 20] + "\n...[текст обрезан]"


def write_excel(rows: Sequence[Tuple[str, str, str, str]], output: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET_TITLE

    sheet.append(TABLE_HEADERS)

    for cell in sheet[1]:
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGNMENT

    for direction, year, discipline, literature in rows:
        sheet.append(
            [
                direction,
                year,
                discipline,
                clip_for_excel(literature),
            ]
        )

    for column, width in COLUMN_WIDTHS.items():
        sheet.column_dimensions[column].width = width

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = BODY_ALIGNMENT

    sheet.freeze_panes = FREEZE_PANES
    sheet.auto_filter.ref = sheet.dimensions

    workbook.save(output)


# ---------------------------------------------------------------------------
# Публичный интерфейс
# ---------------------------------------------------------------------------

def _print_doc_files(doc_files: Sequence[str], root: str) -> None:
    print()
    print(f"Файлы .doc (не обработаны, нужна конвертация в .docx): "
          f"{len(doc_files)}")
    for path in doc_files:
        try:
            rel = os.path.relpath(path, root)
        except ValueError:
            rel = path
        print(f"  - {rel}")


def extract_literature(root: Optional[str] = None,
                       output: Optional[str] = None,
                       workers: Optional[int] = None
                       ) -> List[Tuple[str, str, str, str]]:
    """Извлекает раздел литературы из всех .docx РПД и пишет Excel.

    :param root: корень с папками направлений; по умолчанию ``RPD_DIR``
    :param output: путь к xlsx; по умолчанию ``rpd_literature.xlsx``
    :param workers: число процессов; по умолчанию ``min(8, os.cpu_count())``
    :return: строки (направление, год, дисциплина, литература)
    """
    root = os.path.abspath(root or RPD_DIR)
    output = os.path.abspath(output or "rpd_literature.xlsx")
    workers = workers or _default_workers()

    print(f"Извлечение литературы из .docx: {root}")
    tasks, doc_files = _iter_docx_files(root)

    if not tasks:
        print("Файлов .docx не найдено.")
        write_excel([], output)
        _print_doc_files(doc_files, root)
        print(f"Результат сохранён: {output}")
        return []

    total = len(tasks)
    print(f"Файлов .docx: {total}")

    rows: List[Tuple[str, str, str, str]] = []
    found = 0
    errors = 0

    with ProcessPoolExecutor(max_workers=min(workers, total)) as executor:
        future_to_task = {
            executor.submit(_extract_task, task): task for task in tasks
        }
        for done, future in enumerate(as_completed(future_to_task), 1):
            task = future_to_task[future]
            try:
                result = future.result()
            except Exception as exc:
                # Процесс-воркер упал — фиксируем и продолжаем.
                direction, year, path = task
                discipline = os.path.splitext(os.path.basename(path))[0]
                result = (direction, year, discipline,
                          f"ОШИБКА: {exc}", "error")

            direction, year, discipline, literature, status = result

            if status == "ok":
                found += 1
            elif status == "error":
                errors += 1
                print(f"[ОШИБКА] {direction}/{year}/{discipline}: "
                      f"{literature}")

            rows.append((direction, year, discipline, literature))

            if done % PROGRESS_STEP == 0 or done == total:
                print(f"   ... обработано {done}/{total}", flush=True)

    rows.sort(key=lambda row: (row[2], row[0], row[1]))
    write_excel(rows, output)

    print()
    print(f"Обработано .docx:         {total}")
    print(f"Раздел литературы найден: {found}")
    print(f"Ошибок:                   {errors}")
    print(f"Результат сохранён:       {output}")
    _print_doc_files(doc_files, root)
    return rows
