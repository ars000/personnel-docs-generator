"""Загрузка списка работников из CSV, .xlsx и .xls.

Читаются только нужные колонки (ФИО и паспортные данные). Остальные колонки выгрузки
(ИНН, СНИЛС, дата рождения и т. д.) игнорируются и в память не попадают.
Данные нигде не сохраняются.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from .table_reader import Table, TableFormatError, csv_text_to_table, read_tables

# Файл невозможно прочитать (формат, кодировка, нет нужных колонок). Имя оставлено для совместимости.
CsvFormatError = TableFormatError

# Допустимые названия колонок (после нормализации: нижний регистр, без пробелов и знаков).
COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "full_name": ("сотрудник", "фио", "фамилияимяотчество", "работник", "фиосотрудника",
                  "фиоработника", "fullname"),
    "surname": ("фамилия", "surname", "lastname"),
    "name": ("имя", "name", "firstname"),
    "patronymic": ("отчество", "patronymic", "middlename"),
    "series": ("серия", "серияпаспорта", "паспортсерия", "series", "passportseries"),
    "number": ("номер", "номерпаспорта", "паспортномер", "number", "passportnumber"),
    "issue_date": ("датавыдачи", "датавыдачипаспорта", "issuedate", "dateofissue"),
    "issued_by": ("квыдан", "кемвыдан", "кемвыдано", "выдан", "выдано", "органвыдачи",
                  "местовыдачи", "issuedby"),
    "address": ("адрес", "адресрегистрации", "адреспопрописке", "регистрация",
                "адресместапроживания", "адресместажительства",
                "адресрегистрациипоместужительства", "address"),
    "personal_documents": ("личныеданныедокументы",),
    "phone": ("телефон", "номертелефона", "phone"),
    "email": ("email", "эл.почта", "электроннаяпочта", "почта", "адресэлектроннойпочты"),
    "department_code": (
        "кодподразделения", "кодподразделенияпаспорта", "подразделение",
        "кодподр", "departmentcode", "unitcode", "passportdivisioncode",
    ),
    "citizenship": ("гражданство", "странагражданства", "citizenship"),
    "job_title": ("должность", "профессия", "jobtitle", "position"),
    "labor_patent_line": ("трудовойпатент", "патент", "laborpatent"),
    "snils": ("снилс", "snils"),
    "worker_inn": ("иннработника", "иннсотрудника", "инн", "workerinn"),
    "passport_issue_line": ("паспортстрока", "паспортполностью", "passportline"),
}

# Обязательные данные. ФИО можно задать либо тремя колонками, либо одной («Сотрудник»).
REQUIRED = ("surname", "name", "number", "issue_date", "issued_by", "address")
_REQUIRED_NON_NAME = ("number", "issue_date", "issued_by", "address")

FIELD_TITLES = {
    "full_name": "Сотрудник (ФИО)",
    "surname": "Фамилия",
    "name": "Имя",
    "patronymic": "Отчество",
    "series": "Серия",
    "number": "Номер",
    "issue_date": "Дата выдачи",
    "issued_by": "Кем выдан",
    "address": "Адрес регистрации",
    "phone": "Телефон",
    "email": "Email",
    "department_code": "Код подразделения",
    "job_title": "Должность (трудовой договор)",
    "citizenship": "Гражданство",
    "labor_patent_line": "Трудовой патент (строка)",
    "snils": "СНИЛС",
    "worker_inn": "ИНН работника",
}

# Колонки для шаблона CSV (порядок важен)
TEMPLATE_COLUMNS = [
    "surname", "name", "patronymic", "series", "number", "issue_date",
    "issued_by", "department_code", "address", "phone", "email",
]

DATE_FORMATS = ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %m %Y")
_SCIENTIFIC_RE = re.compile(r"^\d+(?:[.,]\d+)?[eE]\+?\d+$")
_HEADER_SCAN_ROWS = 15
_SUMMARY_WORDS = {"итого", "всего", "количество", "итог", "total"}
_RU_MONTHS: dict[str, int] = {
    "января": 1, "февраля": 2, "марта": 3, "апреля": 4,
    "мая": 5, "июня": 6, "июля": 7, "августа": 8,
    "сентября": 9, "октября": 10, "ноября": 11, "декабря": 12,
}
_PATENT_DOC_MARKER = "иные документы"

_ALIAS_TO_KEY = {alias: key for key, aliases in COLUMN_ALIASES.items() for alias in aliases}


@dataclass
class Worker:
    row_no: int
    surname: str = ""
    name: str = ""
    patronymic: str = ""
    series: str = ""
    number: str = ""
    issue_date: str = ""
    issued_by: str = ""
    address: str = ""
    phone: str = ""
    email: str = ""
    department_code: str = ""
    citizenship: str = ""
    job_title: str = ""
    labor_patent_line: str = ""
    snils: str = ""
    worker_inn: str = ""
    passport_issue_line: str = ""
    errors: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors

    @property
    def full_name(self) -> str:
        """ФИО заглавными, как в образцах."""
        return " ".join(p for p in (self.surname, self.name, self.patronymic) if p).upper()

    @property
    def sign_name(self) -> str:
        """«Давлатов А.М.»"""
        def cap(word: str) -> str:
            return "-".join(part.capitalize() for part in word.split("-"))

        initials = "".join(f"{p[0].upper()}." for p in (self.name, self.patronymic) if p)
        return f"{cap(self.surname)} {initials}".strip()

    @property
    def fio_imported(self) -> str:
        """ФИО как в импортируемом файле (без изменения регистра)."""
        return " ".join(p for p in (self.surname, self.name, self.patronymic) if p)

    @property
    def passport(self) -> str:
        return " ".join(p for p in (self.series, self.number) if p)


def _normalize_header(value: str) -> str:
    value = value.replace("\ufeff", "").strip().lower().replace("ё", "е")
    return re.sub(r"[\s_\-.:]+", "", value)


def normalize_date(value: str) -> str | None:
    value = re.sub(r"\s+\d{1,2}:\d{2}(?::\d{2})?$", "", value.strip())  # отбросить время
    value = value.rstrip(".").replace("г", "").strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(value, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return None


def _clean(value: str | None) -> str:
    return re.sub(r"\s+", " ", (value or "").replace("\xa0", " ")).strip()


def _clean_multiline(value: str | None) -> str:
    """Как _clean, но переводы строк сохраняются (колонка «Личные данные. Документы»)."""
    text = (value or "").replace("\xa0", " ")
    text = re.sub(r"\r\n?", "\n", text)
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.split("\n")]
    return "\n".join(ln for ln in lines if ln)


def _date_from_russian_phrase(text: str) -> str | None:
    """«25 ноября 2026 года» -> «25.11.2026»."""
    cleaned = re.sub(r"\s+", " ", (text or "").strip().lower())
    cleaned = cleaned.replace("года", "").replace("г.", "").strip(" .")
    match = re.search(r"(\d{1,2})\s+([а-яё]+)\s+(\d{4})", cleaned)
    if not match:
        return normalize_date(text)
    day, month_word, year = int(match.group(1)), match.group(2), match.group(3)
    month = _RU_MONTHS.get(month_word)
    if not month:
        return normalize_date(text)
    return f"{day:02d}.{month:02d}.{year}"


def _document_blocks(text: str) -> list[str]:
    return [block.strip() for block in re.split(r"\n+", text) if block.strip()]


def _format_labor_patent_from_block(block: str) -> str:
    """Строка патента для трудового договора из блока «Иные документы… органами МВД»."""
    series_m = re.search(r"серия:\s*([^,]+)", block, re.IGNORECASE)
    number_m = re.search(r"№\s*(\d+)", block)
    issued_m = re.search(r"выдан:\s*([^,]+)", block, re.IGNORECASE)
    until_m = re.search(r"действует\s+до:\s*([^,\n]+)", block, re.IGNORECASE)
    issuer = ""
    if until_m:
        issuer = block[until_m.end():].lstrip(" ,").split("\n", 1)[0].strip()
    series = (series_m.group(1) if series_m else "").strip()
    number = (number_m.group(1) if number_m else "").strip()
    issue_date = _date_from_russian_phrase(issued_m.group(1)) if issued_m else ""
    if not (series and number and issuer and issue_date):
        return ""
    return f"{series} № {number} выданный {issuer} {issue_date} года."


def _format_foreign_passport_issue_line(block: str) -> str:
    """Текст для PASSPORT_ISSUE_LINE из блока «Иностранный паспорт» в колонке документов."""
    issued_m = re.search(r"выдан:\s*([^,]+)", block, re.IGNORECASE)
    until_m = re.search(r"действует\s+до:\s*([^,]+)", block, re.IGNORECASE)
    issuer = ""
    if until_m:
        issuer = block[until_m.end():].lstrip(" ,").split("\n", 1)[0].strip()
    parts: list[str] = []
    if issued_m:
        parts.append(issued_m.group(1).strip())
    if issuer:
        parts.append(f"выдан {issuer}")
    if until_m:
        parts.append(f"действует до {until_m.group(1).strip()}")
    return ", ".join(parts)


def parse_personal_documents(text: str) -> tuple[str, str]:
    """Патент (МВД) и строка выдачи иностранного паспорта из «Личные данные. Документы»."""
    text = (text or "").strip()
    if not text:
        return "", ""
    patent_line = ""
    passport_line = ""
    for block in _document_blocks(text):
        low = block.lower()
        if low.startswith(_PATENT_DOC_MARKER) and not patent_line:
            patent_line = _format_labor_patent_from_block(block)
        if low.startswith("иностранный паспорт") and not passport_line:
            passport_line = _format_foreign_passport_issue_line(block)
    return patent_line, passport_line


def split_full_name(value: str) -> tuple[str, str, str]:
    """«Фамилия Имя Отчество...» -> (фамилия, имя, отчество). Лишние слова уходят в отчество."""
    parts = value.split()
    surname = parts[0] if parts else ""
    name = parts[1] if len(parts) > 1 else ""
    patronymic = " ".join(parts[2:])
    return surname, name, patronymic


def _validate(worker: Worker) -> None:
    for key in REQUIRED:
        if not getattr(worker, key):
            worker.errors.append(f"не заполнено: {FIELD_TITLES[key]}")
    for key in ("series", "number"):
        if _SCIENTIFIC_RE.match(getattr(worker, key)):
            worker.errors.append(
                f"{FIELD_TITLES[key]} испорчено Excel ({getattr(worker, key)}): "
                "задайте для колонки текстовый формат")
    if worker.issue_date:
        normalized = normalize_date(worker.issue_date)
        if normalized is None:
            worker.errors.append(f"неверная дата выдачи: {worker.issue_date}")
        else:
            worker.issue_date = normalized


# ---------------------------------------------------------------- поиск шапки


def _columns_from_rows(rows: Table) -> dict[int, str]:
    """Сопоставляет колонки с полями по заголовкам из одной или двух подряд идущих строк."""
    columns: dict[int, str] = {}
    for row in rows:
        for index, cell in enumerate(row):
            key = _ALIAS_TO_KEY.get(_normalize_header(cell))
            if key and index not in columns and key not in columns.values():
                columns[index] = key
    return columns


def _missing(columns: dict[int, str]) -> list[str]:
    present = set(columns.values())
    missing = [FIELD_TITLES[key] for key in _REQUIRED_NON_NAME if key not in present]
    if "full_name" not in present and not {"surname", "name"} <= present:
        missing.insert(0, "Сотрудник (ФИО) или Фамилия и Имя")
    return missing


def find_header(rows: Table) -> tuple[int, dict[int, str]]:
    """Возвращает (индекс первой строки данных, {колонка: поле}).

    Шапка может занимать одну или две строки (например, группа «Удостоверение личности»
    над подколонками Серия, Номер, Дата выдачи...).
    """
    best: tuple[tuple[int, int], int, dict[int, str]] | None = None
    partial: tuple[int, dict[int, str]] = (-1, {})
    for start in range(min(len(rows), _HEADER_SCAN_ROWS)):
        for span in (1, 2):
            if start + span > len(rows):
                continue
            columns = _columns_from_rows(rows[start:start + span])
            if len(columns) > partial[0]:
                partial = (len(columns), columns)
            if _missing(columns):
                continue
            score = (len(columns), -span)
            if best is None or score > best[0]:
                best = (score, start + span, columns)
    if best is None:
        missing = _missing(partial[1])
        raise CsvFormatError(
            "В шапке таблицы не найдены колонки: " + ", ".join(missing) +
            ".\nПроверьте заголовки (можно скачать пример CSV).")
    return best[1], best[2]


# ---------------------------------------------------------------- разбор строк


def parse_rows(rows: Table) -> list[Worker]:
    """Разбирает таблицу (список строк). Ошибки в строках сохраняются в Worker.errors."""
    first_data, columns = find_header(rows)
    has_split_name = {"surname", "name"} <= set(columns.values())

    workers: list[Worker] = []
    for index in range(first_data, len(rows)):
        row = rows[index]
        if not any(cell.strip() for cell in row):
            continue
        worker = Worker(row_no=index + 1)
        full_name = ""
        personal_documents = ""
        for col, key in columns.items():
            value = _clean(row[col]) if col < len(row) else ""
            if key == "full_name":
                full_name = value
            elif key == "personal_documents":
                personal_documents = _clean_multiline(row[col] if col < len(row) else "")
                continue
            else:
                setattr(worker, key, value)
        if full_name and not (has_split_name and worker.surname and worker.name):
            worker.surname, worker.name, patronymic = split_full_name(full_name)
            if patronymic or not worker.patronymic:
                worker.patronymic = patronymic
        if not any((worker.surname, worker.name, worker.number, worker.address)):
            continue  # строка без данных
        if worker.surname.lower().rstrip(":") in _SUMMARY_WORDS:
            continue  # итоговая строка под таблицей
        if personal_documents:
            patent_line, passport_line = parse_personal_documents(personal_documents)
            if patent_line and not worker.labor_patent_line:
                worker.labor_patent_line = patent_line
            if passport_line and not worker.passport_issue_line:
                worker.passport_issue_line = passport_line
        _validate(worker)
        workers.append(worker)

    if not workers:
        raise CsvFormatError("В файле нет ни одного работника (только заголовок).")
    return workers


def parse_workers(text: str) -> list[Worker]:
    """Разбирает текст CSV (для тестов и примеров)."""
    return parse_rows(csv_text_to_table(text))


def load_workers(path: str | Path) -> list[Worker]:
    """Загружает работников из CSV, .xlsx или .xls (формат определяется по содержимому)."""
    tables = read_tables(path)
    first_error: CsvFormatError | None = None
    for table in tables:  # берем первый лист, где нашлась таблица работников
        try:
            return parse_rows(table)
        except CsvFormatError as exc:
            first_error = first_error or exc
    assert first_error is not None
    raise first_error


def example_csv_text() -> str:
    """Пример CSV с вымышленными данными (разделитель ';' - как сохраняет Excel)."""
    header = ";".join(FIELD_TITLES[key] for key in TEMPLATE_COLUMNS)
    rows = [
        ["Иванов", "Иван", "Иванович", "45 12", "123456", "15.03.2019",
         "ГУ МВД России по г. Москве", "123-456", "123456, г. Москва, ул. Примерная, д. 1, кв. 2", "", ""],
        ["Рахимов", "Фарход", "Саидович", "", "400123456", "14.05.2024",
         "Посольство РТ в РФ", "900-001", "123456, Московская обл., г. Пример, ул. Тестовая, д. 5", "", ""],
    ]
    return "\r\n".join([header] + [";".join(row) for row in rows]) + "\r\n"
