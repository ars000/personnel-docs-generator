"""Чтение таблиц с работниками из CSV, .xlsx и .xls.

Формат определяется по содержимому файла, а не по расширению: выгрузки из
программ часто сохраняют .xlsx под именем .xls (и наоборот).

Каждый лист возвращается как список строк, каждая строка - список текстовых
значений ячеек. Данные работников остаются только в памяти.
"""

from __future__ import annotations

import csv
import io
from datetime import date, datetime
from pathlib import Path

Table = list[list[str]]

_ZIP_MAGIC = b"PK\x03\x04"                       # .xlsx
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # .xls (BIFF)
_MAX_EMPTY_ROWS_IN_A_ROW = 300                   # защита от «бесконечных» пустых листов


class TableFormatError(Exception):
    """Файл невозможно прочитать (кодировка, формат, пустой)."""


# ---------------------------------------------------------------- значения ячеек


def cell_to_text(value) -> str:
    """Превращает значение ячейки Excel в текст: числа без «.0», даты как дд.мм.гггг."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "да" if value else "нет"
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        return repr(value)
    return str(value).replace("\xa0", " ").strip()


def _trim_row(row: list[str]) -> list[str]:
    while row and not row[-1]:
        row.pop()
    return row


# ---------------------------------------------------------------- форматы


def _decode(raw: bytes) -> str:
    for encoding in ("utf-8-sig", "cp1251"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise TableFormatError("Не удалось определить кодировку файла (ожидается UTF-8 или Windows-1251).")


def _detect_delimiter(text: str) -> str:
    first_line = next((line for line in text.splitlines() if line.strip()), "")
    counts = {d: first_line.count(d) for d in (";", ",", "\t")}
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else ";"


def csv_text_to_table(text: str) -> Table:
    if not text.strip():
        raise TableFormatError("Файл пустой.")
    reader = csv.reader(io.StringIO(text), delimiter=_detect_delimiter(text))
    return [[cell.strip() for cell in row] for row in reader]


def _read_xlsx(path: Path) -> list[Table]:
    try:
        from openpyxl import load_workbook
        from openpyxl.utils.exceptions import InvalidFileException
    except ImportError as exc:  # pragma: no cover
        raise TableFormatError("Не установлена библиотека openpyxl для чтения .xlsx.") from exc
    # файл открываем сами: openpyxl иначе проверяет расширение, а .xlsx бывает с именем .xls
    handle = path.open("rb")
    try:
        workbook = load_workbook(handle, read_only=True, data_only=True)
    except (InvalidFileException, KeyError, ValueError, OSError) as exc:
        handle.close()
        raise TableFormatError(f"Файл Excel поврежден или имеет неподдерживаемый формат: {exc}") from exc
    except Exception as exc:  # noqa: BLE001 - zipfile.BadZipFile и подобные
        handle.close()
        raise TableFormatError(f"Файл Excel поврежден или имеет неподдерживаемый формат: {exc}") from exc
    tables: list[Table] = []
    try:
        for sheet in workbook.worksheets:
            if getattr(sheet, "sheet_state", "visible") != "visible":
                continue
            rows: Table = []
            empty_streak = 0
            for values in sheet.iter_rows(values_only=True):
                row = _trim_row([cell_to_text(v) for v in values])
                rows.append(row)
                empty_streak = 0 if any(row) else empty_streak + 1
                if empty_streak >= _MAX_EMPTY_ROWS_IN_A_ROW:
                    break
            while rows and not any(rows[-1]):
                rows.pop()
            if rows:
                tables.append(rows)
    finally:
        workbook.close()
        handle.close()
    return tables


def _read_xls(path: Path) -> list[Table]:
    try:
        import xlrd
    except ImportError as exc:  # pragma: no cover
        raise TableFormatError("Не установлена библиотека xlrd для чтения .xls.") from exc
    try:
        book = xlrd.open_workbook(str(path), on_demand=True)
    except xlrd.XLRDError as exc:
        raise TableFormatError(
            f"Не удалось прочитать .xls: {exc}\nОткройте файл в Excel и сохраните как «Книга Excel (.xlsx)».") from exc
    tables: list[Table] = []
    try:
        for index in range(book.nsheets):
            sheet = book.sheet_by_index(index)
            if sheet.visibility != 0:
                continue
            rows: Table = []
            for r in range(sheet.nrows):
                row: list[str] = []
                for c in range(sheet.ncols):
                    cell = sheet.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            row.append(cell_to_text(xlrd.xldate.xldate_as_datetime(cell.value, book.datemode)))
                        except (ValueError, xlrd.xldate.XLDateError):
                            row.append(str(cell.value))
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                        row.append("")
                    elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                        row.append(cell_to_text(bool(cell.value)))
                    else:
                        row.append(cell_to_text(cell.value))
                rows.append(_trim_row(row))
            while rows and not any(rows[-1]):
                rows.pop()
            if rows:
                tables.append(rows)
    finally:
        book.release_resources()
    return tables


def read_tables(path: str | Path) -> list[Table]:
    """Читает все видимые листы файла. Для CSV возвращается один «лист»."""
    path = Path(path)
    try:
        with path.open("rb") as handle:
            head = handle.read(4096)
            raw_all = None
            if not (head.startswith(_ZIP_MAGIC) or head.startswith(_OLE_MAGIC)):
                raw_all = head + handle.read()
    except PermissionError as exc:
        raise TableFormatError(
            "Файл занят другой программой. Закройте его (например, в Excel) и повторите.") from exc
    except OSError as exc:
        raise TableFormatError(f"Не удалось открыть файл: {exc}") from exc

    if head.startswith(_ZIP_MAGIC):
        tables = _read_xlsx(path)
    elif head.startswith(_OLE_MAGIC):
        tables = _read_xls(path)
    else:
        stripped = head.lstrip(b"\xef\xbb\xbf \t\r\n").lower()
        if stripped.startswith((b"<html", b"<!doctype", b"<?xml", b"<table", b"<meta")):
            raise TableFormatError(
                "Файл только называется Excel, а внутри HTML/XML (так сохраняют некоторые программы).\n"
                "Откройте его в Excel и сохраните как «Книга Excel (.xlsx)».")
        if stripped.startswith(b"%pdf"):
            raise TableFormatError(
                "PDF не поддерживается. Выгрузите таблицу в Excel (.xlsx) из исходной программы.")
        tables = [csv_text_to_table(_decode(raw_all or b""))]
    if not tables:
        raise TableFormatError("В файле нет данных.")
    return tables
