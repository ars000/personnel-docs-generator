"""Создание документов: подстановка данных работника и работодателя в шаблоны."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Callable, Iterable

from .config import templates_dir
from .csv_loader import Worker
from .doc_kinds import DOC_KIND_BY_ID, DocKind
from .docx_engine import render_template
from .employers import (
    Employer,
    employer_consent_header_name,
    processing_consent_header_lines,
    strip_parenthetical_short,
)
from .labor_context import build_labor_context

# Макс. длина строки в блоке (как в оригинальном .docx) — больше даёт перенос; хвост «_» укорачивается.
PROCESSING_ADDR_LINE_WIDTH = 78
PROCESSING_ADDR_MAX_LINES = 4

DIST_LINE_CAP = {
    "from": 77,       # после «от: » (строка ~81)
    "passport": 86,
    "issuer": 84,
    "reg_label_line": 84,
    "addr": 84,
    "phone_row": 91,
}
DIST_REG_LABEL = "зарегистрированного(ой) по адресу: "

DIST_WIDTH = {
    "series": 8,
    "number": 12,
    "date": 8,
    "year_tail": 6,
    "phone": 24,
    "email": 31,
    "address": 90,
    "me_fio_slot": 67,
}


# Обратная совместимость тестов
CONSENT_KINDS = (DOC_KIND_BY_ID["processing"], DOC_KIND_BY_ID["distribution"])

_BAD_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_STREET_SPLIT = re.compile(
    r"(?:"
    r"\bул\.?\b|"
    r"\b[Пп]р-кт\b|"
    r"\bпр\.?\b|"
    r"\bпросп\.?\b"
    r")",
    re.I,
)


def generation_error_message(exc: BaseException) -> str:
    """Сообщение для UI без путей и текста исключения (могут содержать ФИО в имени файла)."""
    if isinstance(exc, PermissionError):
        return "файл открыт в другой программе (закройте его в Word) или нет прав на запись"
    return f"сбой при создании документа ({type(exc).__name__})"


def sanitize_filename(value: str) -> str:
    value = _BAD_FILENAME_CHARS.sub("", value).strip().strip(".")
    return re.sub(r"\s+", "_", value)


def file_prefix(worker: Worker) -> str:
    """«ФАМИЛИЯ_ИМЯ» заглавными, как в образцах."""
    return sanitize_filename(f"{worker.surname}_{worker.name}".upper()) or f"РАБОТНИК_{worker.row_no}"


def pad_field(value: str, width: int, fill: str = "_") -> str:
    """Дополняет значение подчеркиваниями до ширины поля (не обрезает)."""
    value = value or ""
    if len(value) >= width:
        return value
    return value + fill * (width - len(value))


def pad_to_line(value: str, cap: int, fill: str = "_") -> str:
    """Текст плюс «_» до cap; при длинном тексте хвост не добавляется (без переноса)."""
    value = value or ""
    if len(value) >= cap:
        return value
    return value + fill * (cap - len(value))


def _dist_underline_slot(value: str, width: int) -> str:
    """Минимум width символов; короче — пробелы (дальше font underline в docx_engine)."""
    text = (value or "").strip()
    if len(text) < width:
        text = text.ljust(width)
    return text


def passport_dist_slot(series: str, width: int | None = None) -> str:
    """Серия: мин. width символов + пробел перед «№» (подчёркиваются в docx_engine)."""
    width = width if width is not None else DIST_WIDTH["series"]
    return f"{_dist_underline_slot(series, width)} "


def passport_dist_number_slot(number: str, width: int | None = None) -> str:
    width = width if width is not None else DIST_WIDTH["number"]
    return _dist_underline_slot(number, width)


def passport_processing_line(series: str, number: str, issue_date: str) -> str:
    """Строка паспорта в согласии на обработку — те же поля серии/№, что в согласии на распространение."""
    return passport_dist_line(series, number, issue_date)


def passport_dist_line(series: str, number: str, issue_date: str) -> str:
    # Пустые места до правого поля — лидер табуляции, без символов «_» в тексте.
    issue_date = (issue_date or "").strip()
    return (
        f"паспорт серии {passport_dist_slot(series)}№ {passport_dist_number_slot(number)}, "
        f"выдан: {issue_date} года"
    )


def phone_email_dist_line(phone: str, email: str) -> str:
    return (
        f"телефон: {pad_field((phone or '').strip(), DIST_WIDTH['phone'])}, "
        f"адрес электронной почты: {pad_field((email or '').strip(), DIST_WIDTH['email'])}"
    )


ADDRESS_FIRST_LINE = 44  # сколько символов адреса помещается в строку после надписи «адрес регистрации…»


def split_address_lines(
    address: str,
    width: int = PROCESSING_ADDR_LINE_WIDTH,
    max_lines: int = PROCESSING_ADDR_MAX_LINES,
) -> list[str]:
    """Адрес для согласия на обработку: несколько строк, перенос по словам."""
    address = (address or "").strip()
    if not address:
        return [""]
    lines: list[str] = []
    rest = address
    while rest and len(lines) < max_lines:
        if len(rest) <= width:
            lines.append(rest)
            rest = ""
            break
        cut = rest.rfind(" ", 0, width + 1)
        if cut < width // 2:
            cut = width
        lines.append(rest[:cut].rstrip())
        rest = rest[cut:].lstrip()
    if rest and lines:
        lines[-1] = f"{lines[-1]} {rest}".strip()
    return lines


def split_address(address: str, first: int = ADDRESS_FIRST_LINE) -> tuple[str, str]:
    """Делит адрес работника на две строки (в шаблоне «обработка» для него две строки таблицы)."""
    address = address.strip()
    if len(address) <= first:
        return address, ""
    cut = address.rfind(" ", 0, first + 1)
    if cut < first // 2:
        cut = first
    return address[:cut].rstrip(), address[cut:].lstrip()


def split_address_before_street(address: str) -> tuple[str, str]:
    """До улицы/проспекта — одна строка, остальное — вторая (ул., ул, пр-кт, Пр-кт и т. п.)."""
    address = (address or "").strip().rstrip(",")
    if not address:
        return "", ""
    match = _STREET_SPLIT.search(address)
    if match:
        line1 = address[: match.start()].rstrip(" ,")
        line2 = address[match.start() :].lstrip()
        return line1, line2
    return address, ""


def split_employer_address(address: str) -> tuple[str, str]:
    """Адрес работодателя в шапке согласия на распространение — перенос перед улицей."""
    return split_address_before_street(address)


def build_context(worker: Worker, employer: Employer, *, year: str) -> dict[str, str]:
    """Значения всех плейсхолдеров шаблонов."""
    series = worker.series.strip()
    okved = employer.okved.strip()
    address_1, address_2 = split_address(worker.address)
    dist_addr_1, dist_addr_2 = split_address_before_street(worker.address)
    employer_line1, employer_line2 = split_employer_address(employer.address)
    if employer_line1 and not employer_line1.endswith(","):
        # как в оригинале шапки: после города стоит запятая
        if employer_line2:
            employer_line1 = employer_line1 + ","
    proc_addr_lines = split_address_lines(worker.address)
    proc_addr_placeholders = {
        f"PROCESSING_ADDRESS_LINE{n}": (
            proc_addr_lines[n - 1] if n <= len(proc_addr_lines) else "")
        for n in range(1, PROCESSING_ADDR_MAX_LINES + 1)
    }
    proc_header_1, proc_header_2 = processing_consent_header_lines(
        employer, worker.fio_imported,
    )
    return {
        # работник
        "FIO": worker.full_name,
        "FROM_FIO": pad_to_line(worker.full_name, DIST_LINE_CAP["from"]),
        "FIO_PAD": worker.full_name,
        "FROM_LINE_PAD": worker.full_name,
        "PASSPORT_DIST_LINE": passport_dist_line(series, worker.number, worker.issue_date),
        "PASSPORT_PROCESSING_LINE": passport_processing_line(
            series, worker.number, worker.issue_date),
        "PASSPORT_DEPT_CODE": (worker.department_code or "").strip(),
        **proc_addr_placeholders,
        "ISSUER_DIST_LINE": pad_to_line((worker.issued_by or "").strip(), DIST_LINE_CAP["issuer"]),
        "PHONE_EMAIL_DIST_LINE": phone_email_dist_line(worker.phone, worker.email),
        "FIO_ME_SLOT": pad_field(worker.full_name, DIST_WIDTH["me_fio_slot"]),
        "SIGN_NAME": worker.sign_name,
        "PROCESSING_HEADER_LINE1": proc_header_1,
        "PROCESSING_HEADER_LINE2": proc_header_2,
        "PROCESSING_EMPLOYER_ORG_KIND": employer.org_kind_resolved(),
        "SIGN_YEAR": year or "202___",
        "SERIES_NOM": f"серия {series} " if series else "",
        "SERIES_GEN": f"серии {series} " if series else "",
        "SERIES_SLOT": pad_field(series, DIST_WIDTH["series"]),
        "PASSPORT_NUMBER": worker.number,
        "PASSPORT_NUMBER_PAD": pad_field(worker.number, DIST_WIDTH["number"]),
        "PASSPORT_DATE": worker.issue_date,
        "PASSPORT_DATE_PAD": pad_field(worker.issue_date, DIST_WIDTH["date"]),
        "YEAR_PAD": "_" * DIST_WIDTH["year_tail"],
        "PASSPORT_ISSUED_BY": worker.issued_by,
        "PASSPORT_ISSUED_BY_PAD": (worker.issued_by or "").strip(),
        "PASSPORT_ISSUED_BY_LINE": (worker.issued_by or "").strip(),
        "ADDRESS": worker.address,
        "ADDRESS_PAD": pad_field(worker.address, DIST_WIDTH["address"]),
        "ADDRESS_LINE1": address_1,
        "ADDRESS_LINE2": address_2,
        "REG_LABEL_PAD": "",
        "DIST_ADDRESS_LINE1": dist_addr_1,
        "DIST_ADDRESS_LINE2": dist_addr_2,
        "DIST_ADDRESS_LINE1_PAD": dist_addr_1,
        "DIST_ADDRESS_LINE2_PAD": dist_addr_2 or "",
        "PHONE": worker.phone,
        "PHONE_PAD": pad_field(worker.phone, DIST_WIDTH["phone"]),
        "EMAIL": worker.email,
        "EMAIL_PAD": pad_field(worker.email, DIST_WIDTH["email"]),
        # работодатель
        "EMPLOYER_NAME_FULL": employer.name_full,
        "EMPLOYER_NAME_HEADER": strip_parenthetical_short(
            employer.name_full, employer.name_short,
        ) or employer.name_full,
        "EMPLOYER_NAME_SHORT": employer.name_short,
        "EMPLOYER_NAME_UPPER": employer_consent_header_name(employer),
        "EMPLOYER_INN": employer.inn,
        "EMPLOYER_OGRN": employer.ogrn,
        "EMPLOYER_OKVED_PART": f", ОКВЭД {okved}" if okved else "",
        "EMPLOYER_ADDRESS": employer.address,
        "EMPLOYER_ADDRESS_LINE1": employer_line1 or employer.address,
        "EMPLOYER_ADDRESS_LINE2": employer_line2,
        "EMPLOYER_BANK": employer.bank,
    }


def output_folder(base: str | Path, employer: Employer, *, group: bool, today: date | None = None) -> Path:
    path = Path(base)
    if group:
        name = sanitize_filename(employer.title.replace("«", "").replace("»", "")) or "Работодатель"
        path = path / name / (today or date.today()).isoformat()
    return path


def _free_path(path: Path, reserved: set[Path]) -> Path:
    if path not in reserved and not path.exists():
        return path
    counter = 2
    while True:
        candidate = path.with_name(f"{path.stem}_{counter}{path.suffix}")
        if candidate not in reserved and not candidate.exists():
            return candidate
        counter += 1


@dataclass
class WorkerResult:
    worker: Worker
    files: list[Path] = field(default_factory=list)
    error: str = ""

    @property
    def ok(self) -> bool:
        return not self.error


@dataclass
class GenerationReport:
    folder: Path
    results: list[WorkerResult] = field(default_factory=list)

    @property
    def done(self) -> int:
        return sum(1 for r in self.results if r.ok)

    @property
    def failed(self) -> int:
        return sum(1 for r in self.results if not r.ok)


def _context_for_kind(
    kind: DocKind,
    worker: Worker,
    employer: Employer,
    *,
    year: str,
    workplace: str,
    today: date,
) -> dict[str, str]:
    if kind.id == "labor":
        return build_labor_context(worker, employer, workplace=workplace, today=today)
    return build_context(worker, employer, year=year)


def generate(
    workers: Iterable[Worker],
    employer: Employer,
    *,
    output_dir: str | Path,
    use_current_year: bool = True,
    overwrite: bool = False,
    group: bool = True,
    doc_kinds: list[DocKind] | None = None,
    workplace: str = "",
    on_progress: Callable[[int, int, WorkerResult], None] | None = None,
) -> GenerationReport:
    """Создаёт выбранные документы для каждого работника."""
    workers = list(workers)
    kinds = doc_kinds or list(CONSENT_KINDS)
    if not kinds:
        raise ValueError("Не выбран ни один тип документа")
    folder = output_folder(output_dir, employer, group=group)
    folder.mkdir(parents=True, exist_ok=True)
    year = str(date.today().year) if use_current_year else ""
    today = date.today()
    report = GenerationReport(folder=folder)
    reserved: set[Path] = set()
    template_root = templates_dir()
    total_files = len(workers) * len(kinds)
    progress = 0

    for worker in workers:
        result = WorkerResult(worker)
        try:
            for kind in kinds:
                context = _context_for_kind(
                    kind, worker, employer, year=year, workplace=workplace, today=today,
                )
                target = folder / f"{file_prefix(worker)}_{kind.file_suffix}.docx"
                if not overwrite:
                    target = _free_path(target, reserved)
                elif target in reserved:
                    target = _free_path(target, reserved)
                reserved.add(target)
                render_template(
                    str(template_root / kind.template),
                    context,
                    str(target),
                    clear_red=True,
                )
                result.files.append(target)
                progress += 1
                if on_progress:
                    on_progress(progress, total_files, result)
        except Exception as exc:  # noqa: BLE001
            result.error = generation_error_message(exc)
        report.results.append(result)
    return report
