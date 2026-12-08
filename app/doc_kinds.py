"""Типы генерируемых документов."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class DocKind:
    id: str
    template: str
    file_suffix: str
    label: str
    employer_required: tuple[str, ...]
    worker_required: tuple[str, ...] = ()
    needs_workplace: bool = False


# Поля работодателя — ключи dataclass Employer (см. employers.LABOR_EMPLOYER_REQUIRED)
_CONSENT_EMPLOYER: tuple[str, ...] = ("name_short", "inn", "ogrn", "address")
_LABOR_EMPLOYER: tuple[str, ...] = (
    "name_short", "inn", "ogrn", "address", "bank", "kpp",
    "director_fio",
    "settlement_account", "bik", "corr_account",
    "contract_city",
)

DOC_KINDS: tuple[DocKind, ...] = (
    DocKind(
        "processing",
        "consent_processing.docx",
        "Согласие_на_обраб_ПД",
        "Согласие на обработку ПДн",
        _CONSENT_EMPLOYER,
    ),
    DocKind(
        "distribution",
        "consent_distribution.docx",
        "Согласие_на_распростр_ПД",
        "Согласие на распространение ПДн",
        _CONSENT_EMPLOYER,
    ),
    DocKind(
        "labor",
        "labor_contract.docx",
        "Трудовой_договор",
        "Трудовой договор",
        _LABOR_EMPLOYER,
        worker_required=("job_title",),
        needs_workplace=True,
    ),
)

DOC_KIND_BY_ID = {k.id: k for k in DOC_KINDS}


def kinds_from_flags(*, processing: bool, distribution: bool, labor: bool) -> list[DocKind]:
    out: list[DocKind] = []
    if processing:
        out.append(DOC_KIND_BY_ID["processing"])
    if distribution:
        out.append(DOC_KIND_BY_ID["distribution"])
    if labor:
        out.append(DOC_KIND_BY_ID["labor"])
    return out