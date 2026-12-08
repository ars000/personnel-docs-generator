"""Работодатели: хранение в JSON (%APPDATA%\\AgreementDocs\\employers.json) и импорт из файла."""

from __future__ import annotations

import csv
import io
import json
import re
import uuid
from collections.abc import Mapping
from dataclasses import asdict, dataclass, field, fields
from pathlib import Path

import docx

from .config import data_dir

ORG_KIND_OOO = "ooo"
ORG_KIND_IP = "ip"

ORG_KIND_LABELS: dict[str, str] = {
    ORG_KIND_OOO: "Общество с ограниченной ответственностью",
    ORG_KIND_IP: "Индивидуальный предприниматель",
}

FIELD_TITLES = {
    "org_kind": "Организация",
    "name_short": "Наименование",
    "inn": "ИНН",
    "ogrn": "ОГРН",
    "ogrip": "ОГРИП",
    "ogrip_issue_date": "Дата получения ОГРИП",
    "okved": "ОКВЭД",
    "address": "Юридический адрес",
    "bank": "Банк (зарплатный проект)",
    "kpp": "КПП",
    "director_fio": "Директор (ФИО полностью)",
    "director_sign_name": "Подпись директора (инициалы, таблица)",
    "settlement_account": "Расчётный счёт",
    "bik": "БИК (банка)",
    "corr_account": "Корр. счёт",
    "bank_name": "Наименование банка",
    "contract_number": "№ договора (шаблон)",
    "contract_city": "Город заключения договора",
}

EMPLOYER_UI_REQUIRED = (
    "name_short", "inn", "ogrn", "okved", "address", "bank",
    "director_fio", "settlement_account", "bik", "corr_account",
)
EMPLOYER_FIELD_ORDER = (
    "name_short", "director_fio", "okved", "inn", "ogrn", "kpp", "ogrip_issue_date",
    "address", "bank", "settlement_account", "bik", "corr_account", "contract_city",
)
DIGIT_ONLY_FIELDS = ("inn", "ogrn", "kpp", "settlement_account", "bik", "corr_account")
LEN_INN_OOO = 10
LEN_INN_IP = 12
LEN_OGRN = 13
LEN_OGRIP = 15
LEN_KPP = 9
LEN_BIK = 9
LEN_BANK_ACCOUNT = 20
_DIGIT_LENGTH_COMMON: dict[str, int] = {
    "kpp": LEN_KPP,
    "settlement_account": LEN_BANK_ACCOUNT,
    "corr_account": LEN_BANK_ACCOUNT,
    "bik": LEN_BIK,
}
LABOR_FORM_FIELDS = (
    "kpp", "director_fio", "ogrip_issue_date",
    "settlement_account", "bik", "corr_account",
)


def employer_digit_field_keys(org_kind: str) -> tuple[str, ...]:
    keys = ["inn", "ogrn", "settlement_account", "corr_account", "bik"]
    if org_kind != ORG_KIND_IP:
        keys.insert(2, "kpp")
    return tuple(keys)


def field_digit_length(key: str, org_kind: str) -> int | None:
    """Ожидаемое число цифр в поле или None, если поле не цифровое по длине."""
    if key == "inn":
        return LEN_INN_IP if org_kind == ORG_KIND_IP else LEN_INN_OOO
    if key == "ogrn":
        return LEN_OGRIP if org_kind == ORG_KIND_IP else LEN_OGRN
    if key == "kpp" and org_kind == ORG_KIND_IP:
        return None
    return _DIGIT_LENGTH_COMMON.get(key)


def employer_field_title(key: str, org_kind: str) -> str:
    if key == "address" and org_kind == ORG_KIND_IP:
        return "Адрес регистрации"
    if key == "ogrn":
        return FIELD_TITLES["ogrip"] if org_kind == ORG_KIND_IP else FIELD_TITLES["ogrn"]
    if key == "director_fio" and org_kind == ORG_KIND_IP:
        return "Предприниматель (ФИО полностью)"
    return FIELD_TITLES[key]

_ALIASES = {
    "name_full": ("полноенаименование", "наименование", "названиеполное", "организация", "name_full", "namefull", "name"),
    "name_short": ("краткоенаименование", "названиекраткое", "name_short", "nameshort", "short"),
    "inn": ("инн", "inn"),
    "ogrn": ("огрн", "огрнип", "ogrn"),
    "okved": ("оквэд", "okved"),
    "address": ("юридическийадрес", "адрес", "address"),
    "bank": ("банк", "bank"),
}


@dataclass
class Employer:
    org_kind: str = ORG_KIND_OOO
    name_full: str = ""
    name_short: str = ""
    inn: str = ""
    ogrn: str = ""
    okved: str = ""
    address: str = ""
    bank: str = ""
    kpp: str = ""
    director_fio: str = ""
    director_sign_name: str = ""
    settlement_account: str = ""
    bik: str = ""
    corr_account: str = ""
    bank_name: str = ""
    contract_number: str = "1111-ТД-И"
    contract_city: str = "г. Алагир"
    ogrip_issue_date: str = ""
    id: str = field(default_factory=lambda: uuid.uuid4().hex)

    @property
    def title(self) -> str:
        return self.name_short or self.name_full or "(без названия)"

    def org_kind_resolved(self) -> str:
        if self.org_kind in (ORG_KIND_OOO, ORG_KIND_IP):
            return self.org_kind
        return infer_org_kind_from_legacy(self)

    def missing_fields(self, *, doc_kind_ids: set[str] | None = None) -> list[str]:
        from .doc_kinds import DOC_KIND_BY_ID

        kind = self.org_kind_resolved()
        need = set(EMPLOYER_UI_REQUIRED)
        if doc_kind_ids:
            for kid in doc_kind_ids:
                doc_kind = DOC_KIND_BY_ID.get(kid)
                if doc_kind:
                    need.update(doc_kind.employer_required)
        need.discard("name_full")
        if kind == ORG_KIND_IP:
            need.discard("kpp")
            need.add("ogrip_issue_date")
        else:
            need.add("kpp")
            need.discard("ogrip_issue_date")
        titles: list[str] = []
        for key in EMPLOYER_FIELD_ORDER:
            if key in need and not getattr(self, key).strip():
                titles.append(employer_field_title(key, kind))
        return titles

    def clean(self) -> "Employer":
        for f in fields(self):
            if f.name in ("id", "org_kind"):
                continue
            value = re.sub(r"\s+", " ", getattr(self, f.name)).strip()
            value = re.sub(r"«\s+", "«", value)
            value = re.sub(r"\s+»", "»", value)
            if f.name == "address":
                value = re.sub(r",(?=[А-Яа-яA-Za-z])", ", ", value)
            setattr(self, f.name, value)
        self.org_kind = self.org_kind_resolved()
        self.name_short = normalize_name_short(self.org_kind, self.name_short, self.director_fio)
        self.name_full = build_name_full(self.org_kind, self.name_short, self.director_fio)
        for key in DIGIT_ONLY_FIELDS:
            setattr(self, key, re.sub(r"\D", "", getattr(self, key)))
        parsed_date = parse_ogrip_issue_date(self.ogrip_issue_date)
        self.ogrip_issue_date = parsed_date or ""
        if self.org_kind == ORG_KIND_IP:
            self.kpp = ""
        return self

    def copy(self) -> "Employer":
        data = asdict(self)
        data["id"] = uuid.uuid4().hex
        return Employer(**data)


class EmployerStore:
    """Простое хранилище работодателей. Файл не содержит данных работников."""

    def __init__(self, path: Path | None = None) -> None:
        self.path = path or (data_dir() / "employers.json")
        self.employers: list[Employer] = []
        self.load()

    def load(self) -> None:
        self.employers = []
        if not self.path.exists():
            return
        try:
            raw = json.loads(self.path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            # повреждённый файл не затираем - переименуем, чтобы данные не потерялись
            try:
                self.path.replace(self.path.with_suffix(".broken"))
            except OSError:
                pass
            return
        known = {f.name for f in fields(Employer)}
        for item in raw.get("employers", []):
            if isinstance(item, dict):
                self.employers.append(Employer(**{k: str(v) for k, v in item.items() if k in known}))

    def save(self) -> None:
        payload = {"version": 1, "employers": [asdict(e) for e in self.employers]}
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(self.path)

    def get(self, employer_id: str) -> Employer | None:
        return next((e for e in self.employers if e.id == employer_id), None)

    def upsert(self, employer: Employer) -> None:
        for index, existing in enumerate(self.employers):
            if existing.id == employer.id:
                self.employers[index] = employer
                break
        else:
            self.employers.append(employer)
        self.save()

    def delete(self, employer_id: str) -> None:
        self.employers = [e for e in self.employers if e.id != employer_id]
        self.save()


# ------------------------------------------------------------------ импорт из файла


class ImportError_(Exception):
    pass


def _norm(value: str) -> str:
    return re.sub(r"[\s_\-:]+", "", value.replace("\ufeff", "").strip().lower().replace("ё", "е"))


def _employer_from_mapping(mapping: dict) -> Employer | None:
    alias_to_key = {alias: key for key, aliases in _ALIASES.items() for alias in aliases}
    values: dict[str, str] = {}
    for raw_key, value in mapping.items():
        key = alias_to_key.get(_norm(str(raw_key)))
        if key and value is not None and key not in values:
            values[key] = str(value)
    if not values:
        return None
    employer = Employer(**values)
    if not employer.name_short and employer.name_full:
        employer.name_short = short_name_from_full(employer.name_full)
    employer.org_kind = infer_org_kind_from_legacy(employer)
    return employer.clean()


_FORMS = {
    "общество с ограниченной ответственностью": "ООО",
    "акционерное общество": "АО",
    "публичное акционерное общество": "ПАО",
    "индивидуальный предприниматель": "ИП",
}


def short_name_from_full(full: str) -> str:
    lowered = full.lower()
    for long_form in sorted(_FORMS, key=len, reverse=True):
        if lowered.startswith(long_form):
            return (_FORMS[long_form] + full[len(long_form):]).strip()
    return full


def infer_org_kind_from_legacy(employer: Employer) -> str:
    full = (employer.name_full or "").lower()
    short = (employer.name_short or "").upper()
    if full.startswith("индивидуальный предприниматель") or short.startswith("ИП "):
        return ORG_KIND_IP
    ogrn = re.sub(r"\D", "", employer.ogrn)
    if len(ogrn) == 15 and ogrn.startswith("3"):
        return ORG_KIND_IP
    return ORG_KIND_OOO


def _title_word(word: str) -> str:
    return "-".join(p.capitalize() for p in word.split("-"))


def _person_parts(text: str) -> tuple[str, str, str]:
    parts = [p for p in re.split(r"\s+", (text or "").strip()) if p]
    if len(parts) >= 3:
        return parts[0], parts[1], parts[2]
    if len(parts) == 2:
        return parts[0], parts[1], ""
    if parts:
        return parts[0], "", ""
    return "", "", ""


def _ooo_inner_from_short(name_short: str) -> str:
    quoted = re.search(r"«([^»]+)»", name_short)
    if quoted:
        return quoted.group(1).strip()
    return re.sub(r"^ООО\s*", "", name_short, flags=re.I).strip(" «»\"'")


def ip_short_label(surname: str, name: str = "", patronymic: str = "") -> str:
    surname = _title_word(surname) if surname else ""
    initials = "".join(f"{p[0].upper()}." for p in (name, patronymic) if p)
    return f"ИП {surname} {initials}".strip()


def normalize_name_short(org_kind: str, raw: str, director_fio: str = "") -> str:
    text = re.sub(r"\s+", " ", (raw or "").strip())
    if not text:
        return ""
    if org_kind == ORG_KIND_IP:
        text = re.sub(r"^(?:ИП|Индивидуальный предприниматель)\s*", "", text, flags=re.I)
        surname, name, patronymic = _person_parts(text)
        if surname and name and "." in name and len(name) <= 6:
            initials = name.upper().replace(" ", "")
            if patronymic and "." in patronymic:
                initials += patronymic.upper().replace(" ", "")
            return f"ИП {_title_word(surname)} {initials}".strip()
        if surname and not name and "." in surname:
            return f"ИП {text}".strip()
        if surname and name and len(name) <= 2 and name.endswith("."):
            return ip_short_label(surname, name.rstrip("."), patronymic.rstrip("."))
        if surname and name and patronymic:
            return ip_short_label(surname, name, patronymic)
        ds, dn, dp = _person_parts(director_fio)
        if ds:
            return ip_short_label(ds, dn, dp)
        return f"ИП {_title_word(surname)}".strip()
    text = re.sub(r"^(?:ООО|Общество с ограниченной ответственностью)\s*", "", text, flags=re.I)
    quoted = re.search(r"[«\"]([^»\"]+)[»\"]", text)
    inner = quoted.group(1).strip() if quoted else text.strip(" «»\"'")
    return f"ООО «{inner}»"


def entrepreneur_fio_title(director_fio: str) -> str:
    surname, name, patronymic = _person_parts(director_fio)
    parts = [_title_word(surname)] if surname else []
    if name:
        parts.append(_title_word(name))
    if patronymic:
        parts.append(_title_word(patronymic))
    return " ".join(parts)


def build_name_full(org_kind: str, name_short: str, director_fio: str = "") -> str:
    if org_kind == ORG_KIND_IP:
        fio = entrepreneur_fio_title(director_fio)
        if fio and name_short:
            return f"Индивидуальный предприниматель {fio} ({name_short})"
        if name_short:
            return name_short
        return f"Индивидуальный предприниматель {fio}".strip()
    inner = _ooo_inner_from_short(name_short)
    if not inner:
        return name_short
    short = name_short or f"ООО «{inner}»"
    return f"Общество с ограниченной ответственностью «{inner}» ({short})"


def strip_parenthetical_short(name_full: str, name_short: str = "") -> str:
    """Полное наименование без «(краткое)» в конце — для шапки согласий."""
    full = (name_full or "").strip()
    short = (name_short or "").strip()
    if short:
        tail = f"({short})"
        if full.endswith(tail):
            return full[: -len(tail)].strip().rstrip(",")
    return full


def employer_consent_header_name(employer: Employer) -> str:
    """Заголовок в шапке согласия на обработку: без краткого имени в скобках; у ИП — без капса."""
    base = strip_parenthetical_short(employer.name_full, employer.name_short)
    if not base:
        base = (employer.name_short or employer.name_full or "").strip()
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return base
    return base.upper()


def processing_consent_header_lines(
    employer: Employer,
    worker_fio: str,
) -> tuple[str, str]:
    """Две строки шапки согласия на обработку: работодатель; ФИО работника."""
    if employer.org_kind_resolved() == ORG_KIND_IP:
        fio = entrepreneur_fio_title(employer.director_fio)
        line1 = ORG_KIND_LABELS[ORG_KIND_IP]
        if fio:
            line1 = f"{line1}\n{fio}"
        return line1, worker_fio
    return employer_consent_header_name(employer), worker_fio


def employer_ip_fio_short_block(employer: Employer) -> str:
    """Фрагмент преамбулы ИП для выделения жирным: «Иванов Олег Александрович (ИП Иванов О.А.)»."""
    fio = entrepreneur_fio_title(employer.director_fio)
    short = (employer.name_short or "").strip()
    if fio and short:
        return f"{fio} ({short})"
    if short:
        return short
    return fio


def employer_preamble_names(employer: Employer) -> str:
    kind = employer.org_kind_resolved()
    if kind == ORG_KIND_IP:
        fio = entrepreneur_fio_title(employer.director_fio)
        short = (employer.name_short or "").strip()
        if fio and short:
            return f"Индивидуальный предприниматель {fio} ({short})"
        return (employer.name_full or short).strip()
    inner = _ooo_inner_from_short(employer.name_short)
    short = (employer.name_short or "").strip()
    return f"Общество с ограниченной ответственностью «{inner}» ({short})"


def parse_ogrip_issue_date(raw: str) -> str | None:
    from .csv_loader import _date_from_russian_phrase, normalize_date

    text = re.sub(r"\s+", " ", (raw or "").strip())
    if not text:
        return None
    return _date_from_russian_phrase(text) or normalize_date(text)


def normalize_ogrip_issue_date(raw: str) -> str:
    return parse_ogrip_issue_date(raw) or ""


def validate_employer_input(values: Mapping[str, str], *, org_kind: str) -> list[str]:
    """Проверка формата полей до сохранения. Пустые поля не проверяются (их ловит missing_fields)."""
    errors: list[str] = []
    for key in employer_digit_field_keys(org_kind):
        expected = field_digit_length(key, org_kind)
        if expected is None:
            continue
        title = employer_field_title(key, org_kind)
        val = (values.get(key) or "").strip()
        if not val:
            continue
        if not val.isdigit():
            errors.append(f"{title}: допустимы только цифры.")
            continue
        if len(val) != expected:
            errors.append(f"{title}: должно быть {expected} цифр (сейчас {len(val)}).")
    date_raw = (values.get("ogrip_issue_date") or "").strip()
    if date_raw and not parse_ogrip_issue_date(date_raw):
        errors.append(
            f"{FIELD_TITLES['ogrip_issue_date']}: неверный формат даты (например, 30.06.2026)."
        )
    return errors


def ogrnip_registration_date(ogrn: str) -> str:
    digits = re.sub(r"\D", "", ogrn or "")
    if len(digits) != 15 or digits[0] != "3":
        return ""
    yy, mm, dd = int(digits[1:3]), int(digits[3:5]), int(digits[5:7])
    year = 2000 + yy if yy < 50 else 1900 + yy
    if not (1 <= mm <= 12 and 1 <= dd <= 31):
        return ""
    return f"{dd:02d}.{mm:02d}.{year}"


def employer_workplace_name(employer: Employer) -> str:
    if employer.org_kind_resolved() == ORG_KIND_IP:
        fio = entrepreneur_fio_title(employer.director_fio)
        return f"Индивидуальный предприниматель {fio}" if fio else employer_preamble_names(employer)
    return (employer.name_short or "").strip()


_OPEN_Q, _CLOSE_Q = "«\"“", "»\"”"
_STOP_WORDS = (r"ИНН|КПП|ОГРН|ОГРНИП|ОКПО|ОКВЭД|ОКТМО|БИК|Банк|тел\b|тел\.|Телефон|E-?mail|Эл\.? ?почта|"
               r"р/с|Р/с|Расчетный|Директор|Генеральный|Руководитель|на\s+автоматизированную")


def parse_requisites(text: str, bank_candidates: list[str] | None = None) -> Employer:
    """Находит реквизиты работодателя в произвольном тексте (карточка организации, письмо, документ).

    Возвращает Employer, где заполнены только найденные поля. Ничего не угадывает вслепую:
    лучше оставить поле пустым, чем подставить неверное значение.
    """
    flat = re.sub(r"\s+", " ", text.replace("\xa0", " "))

    def find(pattern: str, source: str = flat, flags: int = re.I) -> str:
        match = re.search(pattern, source, flags)
        return match.group(1).strip() if match else ""

    forms = "|".join(re.escape(f) for f in sorted(_FORMS, key=len, reverse=True))
    quoted = rf"[{_OPEN_Q}][^{_CLOSE_Q}]+[{_CLOSE_Q}]"
    name_full = find(rf"((?:{forms})\s*{quoted})")
    short = ""
    for match in re.finditer(rf"\b((?:ООО|ПАО|АО|ИП)\s*{quoted})", flat):
        candidate = match.group(1)
        if re.search("банк", candidate, re.I):
            continue  # это банк, а не работодатель
        inner = re.search(quoted, candidate)
        if name_full and inner and inner.group(0) not in name_full:
            continue  # другая организация
        short = candidate
        break
    if not name_full:
        name_full = find(rf"(?:полное\s+)?(?:наименование|название)\s*:\s*(.+?)(?=\s+(?:сокращ[её]нное|краткое)\b|\s+(?:{_STOP_WORDS})|$)")
    if not short:
        short = find(rf"(?:сокращ[её]нное|краткое)\s+(?:наименование|название)\s*:\s*(.+?)(?=\s+(?:{_STOP_WORDS})|$)")
    if not name_full and not short:
        ip = re.search(r"\b(?:ИП|Индивидуальный предприниматель)\s+([А-ЯЁ][а-яё\-]+(?:\s+[А-ЯЁ][а-яё\-]+){1,2})", flat)
        if ip:
            name_full = f"Индивидуальный предприниматель {ip.group(1)}"
            short = f"ИП {ip.group(1)}"
    address = (
        find(rf"юридический\s+адрес\s*:?\s*(.+?)(?=\s+(?:{_STOP_WORDS})|$)")
        or find(rf"адрес\s+места\s+нахождения\s*:?\s*(.+?)(?=\s+(?:{_STOP_WORDS})|$)")
        or find(rf"адрес\s*:\s*(.+?)(?=\s+(?:{_STOP_WORDS})|$)")
    ).rstrip(", ;")
    org_kind = ORG_KIND_IP if (
        (name_full and name_full.lower().startswith("индивидуальный предприниматель"))
        or (short and short.upper().startswith("ИП "))
    ) else ORG_KIND_OOO
    employer = Employer(
        org_kind=org_kind,
        name_full=name_full,
        name_short=short or (short_name_from_full(name_full) if name_full else ""),
        inn=find(r"ИНН\s*(?:/\s*КПП)?\s*:?\s*(\d{10,12})"),
        ogrn=find(r"ОГРН(?:ИП)?\s*:?\s*(\d{13,15})"),
        okved=find(r"ОКВЭД\s*(?:\d\s*)?:?\s*(\d{2}(?:\.\d{1,2}){0,2})"),
        address=address,
    )
    bank = find(r"(?:^|\n)\s*Банк\s*:\s*(.+)", text, re.I)
    if not bank:
        bank_re = re.compile(rf"^(?:[А-ЯA-Z]{{2,4}}\s*)?[{_OPEN_Q}][^{_CLOSE_Q}]*банк[^{_CLOSE_Q}]*[{_CLOSE_Q}]", re.I)
        for chunk in (bank_candidates if bank_candidates is not None else text.splitlines()):
            chunk = chunk.strip()
            if len(chunk) < 100 and bank_re.search(chunk):
                bank = chunk
                break
    employer.bank = bank
    if org_kind == ORG_KIND_IP:
        ip_fio = find(
            r"(?:ИП|Индивидуальный предприниматель)\s+([А-ЯЁ][а-яё\-]+(?:\s+[А-ЯЁ][а-яё\-]+){1,2})"
        )
        if ip_fio:
            employer.director_fio = ip_fio
    return employer.clean()


def has_requisites(employer: Employer) -> bool:
    return any([employer.name_full, employer.name_short, employer.inn, employer.ogrn, employer.address])


def _from_docx(path: Path) -> Employer:
    document = docx.Document(str(path))
    chunks = [p.text for p in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                chunks.append(cell.text)
    employer = parse_requisites("\n".join(chunks), bank_candidates=chunks)
    if not has_requisites(employer):
        raise ImportError_("В документе не найдены реквизиты работодателя (название, ИНН, ОГРН, адрес).")
    return employer


def import_employers(path: str | Path) -> list[Employer]:
    """Читает работодателей из .docx, .json или .csv. Возвращает один и более."""
    path = Path(path)
    suffix = path.suffix.lower()
    try:
        if suffix == ".docx":
            return [_from_docx(path)]
        if suffix == ".json":
            raw = json.loads(path.read_text(encoding="utf-8-sig"))
            if isinstance(raw, dict) and "employers" in raw:
                raw = raw["employers"]
            items = raw if isinstance(raw, list) else [raw]
            result = [e for e in (_employer_from_mapping(i) for i in items if isinstance(i, dict)) if e]
        elif suffix in (".csv", ".txt"):
            data = path.read_bytes()
            try:
                text = data.decode("utf-8-sig")
            except UnicodeDecodeError:
                text = data.decode("cp1251")
            first = next((l for l in text.splitlines() if l.strip()), "")
            delimiter = max((";", ",", "\t"), key=first.count)
            rows = csv.DictReader(io.StringIO(text), delimiter=delimiter)
            result = [e for e in (_employer_from_mapping(r) for r in rows) if e]
        else:
            raise ImportError_("Поддерживаются файлы .docx, .json и .csv.")
    except ImportError_:
        raise
    except (OSError, ValueError, KeyError) as exc:
        raise ImportError_(f"Не удалось прочитать файл: {exc}") from exc
    if not result:
        raise ImportError_("В файле не найдено данных работодателя.")
    return result
