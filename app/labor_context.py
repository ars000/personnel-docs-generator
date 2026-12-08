"""Плейсхолдеры трудового договора (текст шаблона не меняем — только подстановка)."""

from __future__ import annotations

import re
from datetime import date

from .csv_loader import Worker, _date_from_russian_phrase
from .employers import (
    ORG_KIND_IP,
    ORG_KIND_OOO,
    Employer,
    employer_ip_fio_short_block,
    employer_preamble_names,
    employer_workplace_name,
)

_MONTHS = (
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
)
_REPUBLIC_STATES = frozenset({"таджикистан", "узбекистан"})


def _fmt_contract_header(day: date) -> str:
    return f"«{day.day}» {_MONTHS[day.month - 1]} {day.year} г."


def _fmt_start_date(day: date) -> str:
    return f"{day.day} {_MONTHS[day.month - 1]} {day.year} года."


def _title_fio(worker: Worker) -> str:
    def cap(word: str) -> str:
        return "-".join(p.capitalize() for p in word.split("-"))

    parts = [cap(worker.surname), cap(worker.name)]
    if worker.patronymic:
        parts.append(cap(worker.patronymic))
    return " ".join(parts)


def _sign_short(worker: Worker) -> str:
    initials = "".join(f"{p[0].upper()}." for p in (worker.name, worker.patronymic) if p)
    surname = worker.surname.replace("-", "-".join(p.capitalize() for p in worker.surname.split("-")))
    surname = " ".join(w.capitalize() for w in surname.split())
    return f"{initials} {surname}".strip()


def _title_word(word: str) -> str:
    return "-".join(p.capitalize() for p in word.split("-"))


def _parse_person_fio(text: str) -> tuple[str, str, str]:
    parts = [p for p in re.split(r"\s+", (text or "").strip()) if p]
    if len(parts) >= 3:
        return parts[0], parts[1], parts[2]
    if len(parts) == 2:
        return parts[0], parts[1], ""
    if parts:
        return parts[0], "", ""
    return "", "", ""


def _patronymic_genitive(patronymic: str) -> str:
    p = patronymic.strip()
    low = p.lower()
    for suf, rep in (("ович", "овича"), ("евич", "евича"), ("овна", "овны"), ("евна", "евны")):
        if low.endswith(suf):
            return p[: -len(suf)] + rep
    return p


def _surname_genitive(surname: str) -> str:
    s = surname.strip()
    low = s.lower()
    for suf, rep in (("ский", "ского"), ("цкий", "цкого"), ("ской", "ского")):
        if low.endswith(suf):
            return s[: -len(suf)] + rep
    if low.endswith("ий"):
        return s[:-2] + "ия"
    if low.endswith(("ов", "ев", "ёв", "ин", "ын")):
        return s + "а"
    if low.endswith(("ова", "ева", "ина", "ына")):
        return s[:-1] + "ой" if low.endswith("а") else s + "ой"
    vowels = "аеёиоуыэюя"
    if s and s[-1].lower() not in vowels:
        return s + "а"
    return s


def _name_genitive(name: str) -> str:
    n = name.strip()
    low = n.lower()
    if low.endswith("й") and len(n) > 1:
        return n[:-1] + "я"
    vowels = "аеёиоуыэюя"
    if n and n[-1].lower() not in vowels:
        return n + "а"
    return n


def _looks_like_genitive_fio(text: str) -> bool:
    _, _, patronymic = _parse_person_fio(text)
    if not patronymic:
        return False
    low = patronymic.lower()
    return low.endswith(("ича", "евна", "овна"))


def _director_fio_genitive(text: str) -> str:
    if _looks_like_genitive_fio(text):
        return text.strip().upper()
    surname, name, patronymic = _parse_person_fio(text)
    if not surname:
        return text.strip().upper()
    parts = [_surname_genitive(surname)]
    if name:
        parts.append(_name_genitive(name))
    if patronymic:
        parts.append(_patronymic_genitive(patronymic))
    return " ".join(parts).upper()


def _director_sign_parts(full_fio: str) -> tuple[str, str]:
    surname, name, patronymic = _parse_person_fio(full_fio)
    if not surname:
        return "", (full_fio or "").strip()
    initials = "".join(f"{p[0].upper()}." for p in (name, patronymic) if p)
    if initials:
        return f"{initials} ", _title_word(surname)
    return "", _title_word(surname)


def _director_sign_context(full_fio: str) -> dict[str, str]:
    sign, tail = _director_sign_parts(full_fio)
    return {"EMPLOYER_DIRECTOR_SIGN": sign, "EMPLOYER_DIRECTOR_SIGN_TAIL": tail}


def _title_country(text: str) -> str:
    return " ".join(part.capitalize() for part in text.split())


def _country_only(text: str) -> str:
    value = (text or "").strip() or "Таджикистан"
    if "," in value:
        value = value.split(",", 1)[0].strip()
    low = value.lower()
    if low.startswith("республики "):
        value = value[11:].strip()
    return _title_country(value)


def _split_citizenship(text: str) -> tuple[str, str, str]:
    """Преамбула «гражданин …» и подпись «Паспорт гражданина …»."""
    country = _country_only(text)
    low = country.lower()
    if low in _REPUBLIC_STATES:
        table = f" Республики {country}"
        return "Республики", f" {country}, ", table
    if low == "россия":
        table = " Российской Федерации"
        return "", f" Российской Федерации, ", table
    table = f" {country}"
    return "", f" {country}, ", table


def _workplace_parts(text: str) -> tuple[str, str, str, str]:
    """Весь текст места работы — только из поля ввода пользователя."""
    line = re.sub(r"\s+", " ", (text or "").strip())
    return line, "", "", ""


def _employer_name_block(employer: Employer) -> str:
    names = employer_preamble_names(employer)
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return names
    return names.upper()


def _employer_ip_preamble_tail(employer: Employer) -> str:
    ogrn = re.sub(r"\D", "", employer.ogrn)
    reg_date = (employer.ogrip_issue_date or "").strip()
    date_part = f" от {reg_date}" if reg_date else ""
    return (
        f", действующий на основании сведений о государственной регистрации "
        f"физического лица в качестве индивидуального предпринимателя № {ogrn}{date_part}, "
        f"именуемый в дальнейшем «Работодатель»,"
    )


def _employer_preamble_part1(employer: Employer) -> str:
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return "Индивидуальный предприниматель "
    return ""


def _employer_preamble_part2(employer: Employer) -> str:
    """Жирный блок: ФИО ИП или наименование ООО."""
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return employer_ip_fio_short_block(employer)
    return employer_preamble_names(employer)


def _employer_director_role_phrase(employer: Employer) -> str:
    """Нежирная вставка «в лице генерального директора» (только ООО с директором)."""
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return ""
    if not employer.director_fio.strip():
        return ""
    return " в лице генерального директора "


def _employer_director_fio_genitive_ph(employer: Employer) -> str:
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return ""
    director = employer.director_fio.strip()
    return _director_fio_genitive(director) if director else ""


def _employer_preamble_ustav_phrase(employer: Employer) -> str:
    """Нежирная вставка «действующего на основании устава» (только ООО с директором)."""
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return ""
    if not employer.director_fio.strip():
        return ""
    return ", действующего на основании устава"


def _employer_preamble_part3(employer: Employer) -> str:
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return _employer_ip_preamble_tail(employer)
    return ", именуемый в дальнейшем «Работодатель»,"


def _employer_labor_preamble_lead(employer: Employer) -> str:
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return (
            f"{_employer_preamble_part1(employer)}{_employer_preamble_part2(employer)}"
            f"{_employer_ip_preamble_tail(employer)}"
        )
    return (
        f"{_employer_preamble_part2(employer)}"
        f"{_employer_director_role_phrase(employer)}"
        f"{_employer_director_fio_genitive_ph(employer)}"
        f"{_employer_preamble_ustav_phrase(employer)}"
        f"{_employer_preamble_part3(employer)}"
    )


def _employer_kpp_line(employer: Employer) -> str:
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return ""
    kpp = (employer.kpp or "").strip()
    return f"КПП: {kpp}" if kpp else "КПП: "


def _employer_ogrn_line(employer: Employer) -> str:
    reg = re.sub(r"\D", "", employer.ogrn)
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return f"ОГРИП: {reg}" if reg else "ОГРИП: "
    return f"ОГРН: {reg}" if reg else "ОГРН: "


def _employer_address_line(employer: Employer) -> str:
    addr = (employer.address or "").strip()
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return f"Адрес регистрации по месту жительства: {addr}"
    return f"Юридический адрес: {addr}"


def _is_russian_citizen(citizenship: str) -> bool:
    country = _country_only(citizenship).lower()
    return country in {"россия", "российская федерация", "рф"}


def _worker_address_line(worker: Worker) -> str:
    addr = (worker.address or "").strip()
    if _is_russian_citizen(worker.citizenship):
        return f"Адрес регистрации по месту жительства: {addr}"
    return f"Адрес регистрации по месту пребывания: {addr}"


def _employer_sign_role(employer: Employer) -> str:
    if employer.org_kind_resolved() == ORG_KIND_IP:
        return "Индивидуальный предприниматель"
    return "Генеральный директор"


def _passport_identity_line(worker: Worker, citizenship_table: str) -> str:
    """Страна, серия …, № … для строки «Паспорт гражданина:»."""
    country = (citizenship_table or "").strip()
    series = (worker.series or "").strip()
    number = (worker.number or "").strip()
    parts: list[str] = []
    if country:
        parts.append(country)
    if series:
        parts.append(f"серия {series}")
    if number:
        parts.append(f"№ {number}")
    return ", ".join(parts)


def _build_passport_issue_line(worker: Worker) -> str:
    """Строка после «выдан:» — дата, срок действия в скобках, кем выдан."""
    raw = (worker.passport_issue_line or "").strip()
    issuer = (worker.issued_by or "").strip()
    issue_phrase = ""
    until_dd = ""

    if raw:
        until_m = re.search(r"действует\s+до\s*:?\s*([^,]+)", raw, re.I)
        if until_m:
            until_dd = _date_from_russian_phrase(until_m.group(1).strip()) or ""
        issue_m = re.match(r"^([^,]+)", raw)
        if issue_m:
            issue_phrase = issue_m.group(1).strip().rstrip(".")
        issuer_m = re.search(r"выдан\s+([^,]+)", raw, re.I)
        if issuer_m:
            issuer = issuer_m.group(1).strip().rstrip(",")

    if not issue_phrase and worker.issue_date:
        issue_phrase = f"{worker.issue_date} года"

    parts: list[str] = []
    if issue_phrase:
        parts.append(issue_phrase)
    if until_dd:
        parts.append(f"(действующий до {until_dd} года)")
    if issuer:
        parts.append(issuer)
    dept = (worker.department_code or "").strip()
    if dept:
        parts.append(f"код подр: {dept}")
    return ", ".join(parts)


def build_labor_context(
    worker: Worker,
    employer: Employer,
    *,
    workplace: str,
    today: date | None = None,
) -> dict[str, str]:
    today = today or date.today()
    c1, c2, c_table = _split_citizenship(worker.citizenship)
    wp1, wp2, wp3, wp4 = _workplace_parts(workplace)
    patent = (worker.labor_patent_line or "").strip()
    issue_line = _build_passport_issue_line(worker)
    employer_address = (employer.address or "").strip()
    bik = (employer.bik or "").strip()
    bik_line = f"{bik}, " if bik else ""

    return {
        "EMPLOYER_PREAMBLE_LEAD": _employer_labor_preamble_lead(employer),
        "EMPLOYER_PREAMBLE_PART1": _employer_preamble_part1(employer),
        "EMPLOYER_PREAMBLE_PART2": _employer_preamble_part2(employer),
        "EMPLOYER_PREAMBLE_PART3": _employer_preamble_part3(employer),
        "EMPLOYER_PREAMBLE_NAMES": employer_preamble_names(employer),
        "EMPLOYER_DIRECTOR_ROLE": _employer_director_role_phrase(employer),
        "EMPLOYER_DIRECTOR_FIO_GENITIVE": _employer_director_fio_genitive_ph(employer),
        "EMPLOYER_PREAMBLE_USTAV": _employer_preamble_ustav_phrase(employer),
        "EMPLOYER_WORKPLACE_NAME": employer_workplace_name(employer),
        "EMPLOYER_KPP_LINE": _employer_kpp_line(employer),
        "EMPLOYER_OGRN_LINE": _employer_ogrn_line(employer),
        "EMPLOYER_SIGN_ROLE": _employer_sign_role(employer),
        "WORKER_CITIZENSHIP_PART1": c1,
        "WORKER_CITIZENSHIP_PART2": c2,
        "WORKER_FIO_CAPS": worker.full_name,
        "LABOR_PATENT_LINE": patent,
        "EMPLOYER_NAME_SHORT": employer.name_short,
        "WORKPLACE_PART1": wp1,
        "WORKPLACE_PART2": wp2,
        "WORKPLACE_PART3": wp3,
        "WORKPLACE_PART4": wp4,
        "EMPLOYER_NAME_BLOCK": _employer_name_block(employer),
        "EMPLOYER_NAME_UPPER_BLOCK": _employer_name_block(employer),
        "EMPLOYER_ADDRESS_LINE": _employer_address_line(employer),
        "LABOR_ORG_KIND": employer.org_kind_resolved() or ORG_KIND_OOO,
        "WORKER_FIO_TITLE": _title_fio(worker),
        "EMPLOYER_INN": employer.inn,
        "EMPLOYER_KPP": employer.kpp,
        "EMPLOYER_OGRN": employer.ogrn,
        "EMPLOYER_SETTLEMENT_ACCOUNT": employer.settlement_account,
        "EMPLOYER_BIK": bik_line,
        "EMPLOYER_BANK_NAME": employer.bank or employer.bank_name,
        "EMPLOYER_CORR_ACCOUNT": employer.corr_account,
        "EMPLOYER_ADDRESS": employer_address,
        "EMPLOYER_ADDR_PART1": "",
        "EMPLOYER_ADDR_PART2": "",
        "EMPLOYER_ADDR_PART3": "",
        "EMPLOYER_ADDR_STREET": employer_address,
        "WORKER_CITIZENSHIP_TABLE": c_table,
        "PASSPORT_IDENTITY_LINE": _passport_identity_line(worker, c_table),
        "PASSPORT_NO_PREFIX": "№ ",
        "PASSPORT_NUMBER": worker.number,
        "PASSPORT_ISSUE_LINE": issue_line,
        "WORKER_INN": worker.worker_inn,
        "WORKER_SNILS": worker.snils,
        "WORKER_ADDRESS_TABLE": worker.address,
        "WORKER_ADDRESS_LINE": _worker_address_line(worker),
        **_director_sign_context(employer.director_fio),
        "WORKER_SIGN_SHORT": _sign_short(worker),
        "CONTRACT_START_DATE": _fmt_start_date(today),
        "CONTRACT_DATE_HEADER": _fmt_contract_header(today),
        "CONTRACT_CITY": employer.contract_city,
        "JOB_TITLE": (worker.job_title or "").strip().lower(),
    }