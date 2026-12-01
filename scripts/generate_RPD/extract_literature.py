#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Извлекает раздел литературы из рабочих программ дисциплин (РПД) и
сохраняет результат в Excel.

Ожидаемая структура каталогов:

    <root>/
        010302_03/          <- код направления
            2023/           <- год приёма
                *.docx
                *.doc
            ...
        010302_06/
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

Использование:
    pip install python-docx openpyxl pywin32
    python extract_rpd_literature.py --root "D:\\РПД\\RPD\\РПД" --output "literature.xlsx"

Файлы .doc (старый бинарный формат Word) конвертируются в .docx через
Microsoft Word (pywin32) или, если Word недоступен, через LibreOffice
(soffice/libreoffice в PATH). Файлы .docx/.docm читаются напрямую
через python-docx.
"""

from __future__ import annotations

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import uuid
from dataclasses import dataclass
from typing import Iterator, List, Optional, Sequence, Tuple

try:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn
except ImportError:  # pragma: no cover
    print("Не установлен python-docx. Выполните: pip install python-docx", file=sys.stderr)
    raise

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
except ImportError:  # pragma: no cover
    print("Не установлен openpyxl. Выполните: pip install openpyxl", file=sys.stderr)
    raise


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


def is_literature_heading(text_norm: str) -> bool:
    return any(key in text_norm for key in LITERATURE_KEYS)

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


# ---------------------------------------------------------------------------
# Вспомогательные структуры и функции
# ---------------------------------------------------------------------------

@dataclass
class Block:
    """Абзац документа (в том числе внутри таблицы)."""
    text: str
    style: str = ""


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
        if is_literature_heading(norm_texts[i]):
            spans.append((i, i + 1))
            i += 1
            continue

        if i + 1 < n and norm_texts[i] and norm_texts[i + 1]:
            joined = norm(blocks[i].text + " " + blocks[i + 1].text)
            if is_literature_heading(joined):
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
        if is_literature_heading(text_norm):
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
# Конвертация .doc -> .docx через Microsoft Word
# ---------------------------------------------------------------------------

class DocToDocxConverter:
    """Конвертирует старые .doc в .docx через Word или LibreOffice."""

    def __init__(self) -> None:
        self._word = None
        self._word_unavailable = False
        self._tmpdir: Optional[str] = None

    def _ensure_tmpdir(self) -> str:
        if self._tmpdir is None:
            self._tmpdir = tempfile.mkdtemp(prefix="rpd_doc_")
        return self._tmpdir

    def _ensure_word(self):
        if self._word is not None:
            return
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:  # pragma: no cover
            raise RuntimeError(
                "pywin32 не установлен (pip install pywin32)"
            ) from exc

        self._word = win32com.client.DispatchEx("Word.Application")
        self._word.Visible = False
        self._word.DisplayAlerts = 0
        try:
            # msoAutomationSecurityForceDisable — не выполнять макросы.
            self._word.AutomationSecurity = 3
        except Exception:
            pass
        try:
            self._word.Options.ConfirmConversions = False
        except Exception:
            pass

    def _convert_with_word(self, src: str) -> str:
        self._ensure_word()
        dst = os.path.join(self._ensure_tmpdir(), uuid.uuid4().hex + ".docx")

        document = self._word.Documents.Open(
            os.path.abspath(src),
            ReadOnly=True,
            AddToRecentFiles=False,
        )
        try:
            # wdFormatXMLDocument = 12 (.docx)
            document.SaveAs2(os.path.abspath(dst), FileFormat=12)
        finally:
            document.Close(False)

        return dst

    def _convert_with_libreoffice(self, src: str) -> str:
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise RuntimeError("LibreOffice не найден в PATH")

        outdir = os.path.join(self._ensure_tmpdir(), "lo_" + uuid.uuid4().hex)
        os.makedirs(outdir, exist_ok=True)

        result = subprocess.run(
            [
                soffice,
                "--headless",
                "--norestore",
                "--convert-to",
                "docx",
                "--outdir",
                outdir,
                os.path.abspath(src),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=180,
        )
        if result.returncode != 0:
            raise RuntimeError(
                "LibreOffice завершился с ошибкой: "
                + result.stderr.decode("utf-8", errors="replace")[:500]
            )

        expected = os.path.join(
            outdir, os.path.splitext(os.path.basename(src))[0] + ".docx"
        )
        if os.path.exists(expected):
            return expected

        for name in os.listdir(outdir):
            if name.lower().endswith(".docx"):
                return os.path.join(outdir, name)

        raise RuntimeError("LibreOffice не создал .docx")

    def convert(self, src: str) -> str:
        word_error: Optional[Exception] = None
        if not self._word_unavailable:
            try:
                return self._convert_with_word(src)
            except Exception as exc:
                word_error = exc
                # Если не удалось даже запустить Word — больше не пытаемся.
                if self._word is None:
                    self._word_unavailable = True

        try:
            return self._convert_with_libreoffice(src)
        except Exception as libre_error:
            raise RuntimeError(
                "Не удалось конвертировать .doc: "
                f"Word — {word_error}; LibreOffice — {libre_error}"
            ) from libre_error

    def close(self) -> None:
        if self._word is not None:
            try:
                self._word.Quit()
            except Exception:
                pass
            self._word = None
        if self._tmpdir is not None:
            shutil.rmtree(self._tmpdir, ignore_errors=True)
            self._tmpdir = None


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


def iter_rpd_files(root: str) -> Iterator[Tuple[str, str, str]]:
    """
    Перебирает файлы РПД.

    Возвращает (код_направления, год_приёма, полный_путь).
    """
    if not os.path.isdir(root):
        raise FileNotFoundError(f"Каталог не найден: {root}")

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
                    if ext not in (".doc", ".docx", ".docm"):
                        continue
                    yield direction, year, os.path.join(dirpath, filename)


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

def clip_for_excel(text: str) -> str:
    text = _ILLEGAL_XLSX_CHARS.sub(" ", text)
    if len(text) <= EXCEL_CELL_LIMIT:
        return text
    return text[: EXCEL_CELL_LIMIT - 20] + "\n...[текст обрезан]"


def write_excel(rows: Sequence[Tuple[str, str, str, str]], output: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Литература"

    headers = ["Направление", "Год приема", "Дисциплина", "Литература"]
    sheet.append(headers)

    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    for direction, year, discipline, literature in rows:
        sheet.append(
            [
                direction,
                year,
                discipline,
                clip_for_excel(literature),
            ]
        )

    widths = {"A": 18, "B": 12, "C": 45, "D": 110}
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    workbook.save(output)


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(
        description="Извлекает раздел литературы из РПД и сохраняет в Excel."
    )
    parser.add_argument(
        "--root",
        default=r"D:\РПД\RPD\РПД",
        help="Корневой каталог с папками направлений (по умолчанию: D:\\РПД\\RPD\\РПД)",
    )
    parser.add_argument(
        "--output",
        default="rpd_literature.xlsx",
        help="Путь к итоговому Excel-файлу (по умолчанию: rpd_literature.xlsx)",
    )
    args = parser.parse_args()

    root = os.path.abspath(args.root)
    output = os.path.abspath(args.output)

    rows: List[Tuple[str, str, str, str]] = []
    converter = DocToDocxConverter()
    processed = 0
    found = 0

    try:
        for direction, year, path in iter_rpd_files(root):
            processed += 1
            discipline = os.path.splitext(os.path.basename(path))[0]

            try:
                kind = _file_kind(path)

                if kind == "ole":
                    # Старый бинарный .doc — конвертируем в .docx.
                    docx_path = converter.convert(path)
                    literature = extract_literature_from_docx(docx_path)
                elif kind in ("zip", "unknown"):
                    literature = extract_literature_from_docx(path)
                elif kind == "rtf":
                    raise RuntimeError("Файл в формате RTF, а не Word")
                else:
                    literature = extract_literature_from_docx(path)

            except Exception as exc:
                literature = f"ОШИБКА: {exc}"
                print(
                    f"[ОШИБКА] {os.path.relpath(path, root)}: {exc}",
                    file=sys.stderr,
                )
                traceback.print_exc(file=sys.stderr)

            if literature and not literature.startswith("ОШИБКА:"):
                found += 1
                print(f"[OK] {direction}/{year}/{discipline}: {len(literature)} символов")
            else:
                if literature is None:
                    literature = "НЕ НАЙДЕНО"
                print(f"[--] {direction}/{year}/{discipline}: раздел не найден")

            rows.append((direction, year, discipline, literature))
    finally:
        converter.close()

    write_excel(rows, output)

    print()
    print(f"Обработано файлов: {processed}")
    print(f"Раздел литературы найден: {found}")
    print(f"Результат сохранён: {output}")
    return 0



raise SystemExit(main())
