"""Подготовка шаблона трудового договора: красные/зелёные фрагменты → {{KEY}}; чёрный текст без изменений.

Строки в RED_RUN_MAP должны совпадать с красным текстом в локальном ``templates/ТД_….docx``.
В git — только вымышленный макет (ООО «ДЕМО СТРОЙ»); свой макет с реальными реквизитами не коммитьте.
"""

from __future__ import annotations

import re
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import docx

from app.docx_engine import iter_paragraphs, paragraph_text, remove_paragraph, sub_paragraph

RED = "FF0000"

RED_RUN_MAP: dict[str, str] = {
    "Общество с ограниченной ответственностью «ДЕМО СТРОЙ» (ООО «ДЕМО СТРОЙ»)": "{{EMPLOYER_PREAMBLE_NAMES}}",
    "в лице генерального директора": "{{EMPLOYER_DIRECTOR_ROLE}}",
    " ПЕТРОВА ПЕТРА ПЕТРОВИЧА": "{{EMPLOYER_DIRECTOR_FIO_GENITIVE}}",
    "ПЕТРОВА ПЕТРА ПЕТРОВИЧА": "{{EMPLOYER_DIRECTOR_FIO_GENITIVE}}",
    "Республики": "{{WORKER_CITIZENSHIP_PART1}}",
    "Примерия, ": "{{WORKER_CITIZENSHIP_PART2}}",
    "Примерия,": "{{WORKER_CITIZENSHIP_PART2}}",
    "СИДОРОВ СИДОР СИДОРОВИЧ": "{{WORKER_FIO_CAPS}}",
    "15 № 1234567890 выданный УВМ г. Пример 01.01.2026 года.": "{{LABOR_PATENT_LINE}}",
    "ООО «ДЕМО СТРОЙ», ": "{{EMPLOYER_NAME_SHORT}}, ",
    "ООО «ДЕМО СТРОЙ»,": "{{EMPLOYER_NAME_SHORT}},",
    "«Строительство учебного объекта на территории г. Примерск, ул. Примерная. ": "{{WORKPLACE_PART1}}",
    "Корпус 1»": "{{WORKPLACE_PART2}}",
    "ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ «ДЕМО СТРОЙ» (ООО «ДЕМО СТРОЙ»)": "{{EMPLOYER_NAME_UPPER_BLOCK}}",
    "Сидоров Сидор Сидорович": "{{WORKER_FIO_TITLE}}",
    " 7707083893": "{{EMPLOYER_INN}}",
    "7707083893": "{{EMPLOYER_INN}}",
    "770701001": "{{EMPLOYER_KPP}}",
    " 1234567890123": "{{EMPLOYER_OGRN}}",
    "1234567890123": "{{EMPLOYER_OGRN}}",
    "40702810000000000001": "{{EMPLOYER_SETTLEMENT_ACCOUNT}}",
    "044525225": "{{EMPLOYER_BIK}}",
    'ПАО "Банк Пример" г. Москва': "{{EMPLOYER_BANK_NAME}}",
    "30101810000000000225": "{{EMPLOYER_CORR_ACCOUNT}}",
    "123456, ": "{{EMPLOYER_ADDR_PART1}}",
    "123456,": "{{EMPLOYER_ADDR_PART1}}",
    "г. Москва, ": "{{EMPLOYER_ADDR_PART2}}",
    "г. Москва,": "{{EMPLOYER_ADDR_PART2}}",
    "ул.": "{{EMPLOYER_ADDR_PART3}}",
    " Примерная, д. 1": "{{EMPLOYER_ADDR_STREET}}",
    "Республики Примерия": "{{WORKER_CITIZENSHIP_TABLE}}",
    "№ ": "{{PASSPORT_NO_PREFIX}}",
    "401234567": "{{PASSPORT_NUMBER}}",
    "123456789012": "{{WORKER_INN}}",
    "123-456-789 01": "{{WORKER_SNILS}}",
    "П.П. ": "{{EMPLOYER_DIRECTOR_SIGN}}",
    "Петров": "{{EMPLOYER_DIRECTOR_SIGN_TAIL}}",
    "С.С. Сидоров": "{{WORKER_SIGN_SHORT}}",
}

GREEN_PARAGRAPH: list[tuple[str, str]] = [
    (r"18 ноября 2026 года\.", "{{CONTRACT_START_DATE}}"),
    (r"«18» ноября 2026 г\.", "{{CONTRACT_DATE_HEADER}}"),
    (r"г\. Примерск", "{{CONTRACT_CITY}}"),
]

# Чёрный текст договора: меняем только слово должности (п. 1.1).
LITERAL_PARAGRAPH: list[tuple[str, str]] = [
    (r"\bбетонщик\b", "{{JOB_TITLE}}"),
]


def _run_rgb(run) -> str | None:
    color = run.font.color
    if color is None or color.rgb is None:
        return None
    return str(color.rgb).upper()


def _lookup_run(text: str) -> str | None:
    if not text:
        return None
    if text in RED_RUN_MAP:
        return RED_RUN_MAP[text]
    stripped = text.strip()
    if stripped in RED_RUN_MAP:
        return RED_RUN_MAP[stripped]
    return None


def _replace_red_runs(document) -> int:
    n = 0
    for par in iter_paragraphs(document):
        for run in par.runs:
            if _run_rgb(run) != RED:
                continue
            repl = _lookup_run(run.text or "")
            if repl is None:
                continue
            run.text = repl
            n += 1
    return n


def _collapse_red_paragraph(par, placeholder: str) -> int:
    reds = [r for r in par.runs if _run_rgb(r) == RED]
    if not reds:
        return 0
    reds[0].text = placeholder
    for run in reds[1:]:
        run.text = ""
    return 1


def _collapse_special_paragraphs(document) -> int:
    n = 0
    for par in iter_paragraphs(document):
        text = paragraph_text(par)
        if not any(_run_rgb(r) == RED for r in par.runs):
            continue
        if "15 декабря" in text and "выдан" in text:
            n += _collapse_red_paragraph(par, "{{PASSPORT_ISSUE_LINE}}")
        elif "363025" in text or "Правобережный" in text or "м.р" in text:
            n += _collapse_red_paragraph(par, "{{WORKER_ADDRESS_TABLE}}")
        elif any(not (r.text or "").startswith("{{") for r in par.runs if _run_rgb(r) == RED):
            for run in par.runs:
                if _run_rgb(run) == RED and run.text and not run.text.startswith("{{"):
                    if re.fullmatch(r"[,.\s\d]+", run.text) and len(run.text) < 8:
                        run.text = ""
                        n += 1
    return n


def _replace_green_patterns(document) -> int:
    n = 0
    for par in iter_paragraphs(document):
        for pattern, repl in GREEN_PARAGRAPH:
            n += sub_paragraph(par, pattern, repl)
    return n


def _replace_literal_patterns(document) -> int:
    n = 0
    for par in iter_paragraphs(document):
        for pattern, repl in LITERAL_PARAGRAPH:
            n += sub_paragraph(par, pattern, repl)
    return n


LABOR_READY_TEXT_PATCHES: dict[str, str] = {
    "ОБЩИЕ ПОЛОЖЕНИЯ": "1. ОБЩИЕ ПОЛОЖЕНИЯ",
    "1.3. Место работы Работника: {{EMPLOYER_NAME_SHORT}}, {{WORKPLACE_PART1}}{{WORKPLACE_PART2}}{{WORKPLACE_PART3}}{{WORKPLACE_PART4}}":
    "1.3. Место работы Работника: {{EMPLOYER_WORKPLACE_NAME}}, {{WORKPLACE_PART1}}{{WORKPLACE_PART2}}{{WORKPLACE_PART3}}{{WORKPLACE_PART4}}",
    "ИНН:{{EMPLOYER_INN}}": "ИНН: {{EMPLOYER_INN}}",
    "КПП:{{EMPLOYER_KPP}}": "{{EMPLOYER_KPP_LINE}}",
    "ОГРН:{{EMPLOYER_OGRN}}": "{{EMPLOYER_OGRN_LINE}}",
    "Р/С №{{EMPLOYER_SETTLEMENT_ACCOUNT}}": "Р/С № {{EMPLOYER_SETTLEMENT_ACCOUNT}}",
    "БИК{{EMPLOYER_BIK}}{{EMPLOYER_BANK_NAME}}": "БИК: {{EMPLOYER_BIK}}{{EMPLOYER_BANK_NAME}}",
    "К/С{{EMPLOYER_CORR_ACCOUNT}}": "К/С {{EMPLOYER_CORR_ACCOUNT}}",
    "ЮРИДИЧЕСКИЙ АДРЕС:{{EMPLOYER_ADDR_PART1}}": "{{EMPLOYER_ADDRESS_LINE}}",
    "ЮРИДИЧЕСКИЙ АДРЕС: {{EMPLOYER_ADDRESS}}": "{{EMPLOYER_ADDRESS_LINE}}",
    "Юридический адрес: {{EMPLOYER_ADDRESS}}": "{{EMPLOYER_ADDRESS_LINE}}",
    "{{EMPLOYER_ADDR_PART2}}{{EMPLOYER_ADDR_PART3}}{{EMPLOYER_ADDR_STREET}}": "",
    "Паспорт гражданина: {{WORKER_CITIZENSHIP_TABLE}}, {{PASSPORT_NO_PREFIX}}{{PASSPORT_NUMBER}}":
    "Паспорт гражданина: {{PASSPORT_IDENTITY_LINE}}",
    "Паспорт гражданина: {{WORKER_CITIZENSHIP_TABLE}}":
    "Паспорт гражданина: {{PASSPORT_IDENTITY_LINE}}",
    "Паспорт гражданина:{{WORKER_CITIZENSHIP_TABLE}}":
    "Паспорт гражданина: {{PASSPORT_IDENTITY_LINE}}",
    "Паспорт гражданина{{WORKER_CITIZENSHIP_TABLE}}":
    "Паспорт гражданина: {{PASSPORT_IDENTITY_LINE}}",
    "{{PASSPORT_NO_PREFIX}}{{PASSPORT_NUMBER}}": "",
    "выдан:{{PASSPORT_ISSUE_LINE}}": "выдан: {{PASSPORT_ISSUE_LINE}}",
    "ИНН:{{WORKER_INN}}": "ИНН: {{WORKER_INN}}",
    "СНИЛС:{{WORKER_SNILS}}": "СНИЛС: {{WORKER_SNILS}}",
    "Адрес регистрации по месту пребывания:{{WORKER_ADDRESS_TABLE}}":
    "{{WORKER_ADDRESS_LINE}}",
    "Адрес регистрации по месту пребывания: {{WORKER_ADDRESS_TABLE}}":
    "{{WORKER_ADDRESS_LINE}}",
}


_PREAMBLE_RUNS: list[tuple[str, bool | None]] = [
    ("{{EMPLOYER_PREAMBLE_PART1}}", False),
    ("{{EMPLOYER_PREAMBLE_PART2}}", True),
    ("{{EMPLOYER_DIRECTOR_ROLE}}", False),
    ("{{EMPLOYER_DIRECTOR_FIO_GENITIVE}}", True),
    ("{{EMPLOYER_PREAMBLE_USTAV}}", False),
    ("{{EMPLOYER_PREAMBLE_PART3}}", False),
    (" с одной стороны и гражданин ", False),
    ("{{WORKER_CITIZENSHIP_PART1}}", False),
    ("{{WORKER_CITIZENSHIP_PART2}}", False),
    ("{{WORKER_FIO_CAPS}}", True),
    (
        ", именуемый в дальнейшем «Работник», с другой стороны заключили "
        "настоящий трудовой договор о нижеследующем:",
        False,
    ),
]


def _set_paragraph_runs(par, specs: list[tuple[str, bool | None]]) -> None:
    for run in list(par.runs):
        run.text = ""
    while len(par.runs) < len(specs):
        par.add_run("")
    while len(par.runs) > len(specs):
        el = par.runs[-1]._element
        el.getparent().remove(el)
    for run, (text, bold) in zip(par.runs, specs):
        run.text = text
        if bold is not None:
            run.bold = bold


def finalize_labor_ready_template(document) -> int:
    """Плейсхолдеры преамбулы (ИП/ООО), реквизитов и подписи — после prepare_labor_template."""
    changed = 0
    preamble_done = False
    for par in list(iter_paragraphs(document)):
        text = paragraph_text(par)
        if not preamble_done and (
            "EMPLOYER_PREAMBLE" in text or "EMPLOYER_DIRECTOR" in text
        ) and "с одной стороны" in text:
            _set_paragraph_runs(par, _PREAMBLE_RUNS)
            preamble_done = True
            changed += 1
            continue
        if not preamble_done and (
            "EMPLOYER_PREAMBLE" in text or "EMPLOYER_DIRECTOR" in text
        ):
            _set_paragraph_runs(par, _PREAMBLE_RUNS)
            preamble_done = True
            changed += 1
    # убрать лишние копии преамбулы (оставить первую)
    kept_preamble = False
    for par in list(iter_paragraphs(document)):
        text = paragraph_text(par)
        if "EMPLOYER_PREAMBLE_PART" not in text or "с одной стороны" not in text:
            continue
        if kept_preamble:
            remove_paragraph(par)
            changed += 1
        else:
            kept_preamble = True
    for par in iter_paragraphs(document):
        text = paragraph_text(par).strip()
        if text in ("{{EMPLOYER_NAME_UPPER_BLOCK}}", "{{EMPLOYER_NAME_BLOCK}}"):
            _set_paragraph_runs(par, [("{{EMPLOYER_NAME_BLOCK}}", None)])
            changed += 1
        elif text == "Генеральный директор":
            _set_paragraph_runs(par, [("{{EMPLOYER_SIGN_ROLE}}", None)])
            changed += 1
        elif "{{EMPLOYER_SIGN_ROLE}}" in text and "Генеральный" in text:
            sub_paragraph(par, r"Генеральный директор", "{{EMPLOYER_SIGN_ROLE}}")
            changed += 1
    return changed


def patch_labor_ready_layout(document) -> int:
    """Пробелы после меток и актуальные плейсхолдеры (после prepare_labor_template)."""
    n = 0
    for par in iter_paragraphs(document):
        text = paragraph_text(par)
        for old, new in LABOR_READY_TEXT_PATCHES.items():
            if old not in text:
                continue
            if old == "ОБЩИЕ ПОЛОЖЕНИЯ" and text.strip() != old:
                continue
            sub_paragraph(par, re.escape(old), new)
            n += 1
    return n


def prepare_labor_template(src: Path, dst: Path) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    doc = docx.Document(dst)
    for _ in range(3):
        _replace_red_runs(doc)
        _collapse_special_paragraphs(doc)
    _replace_green_patterns(doc)
    _replace_literal_patterns(doc)
    patch_labor_ready_layout(doc)
    finalize_labor_ready_template(doc)
    from app.labor_requisites_format import format_labor_requisites_section

    format_labor_requisites_section(doc)
    doc.save(dst)
    ph_count = sum(
        1
        for p in iter_paragraphs(doc)
        for m in re.finditer(r"\{\{[A-Z0-9_]+\}\}", paragraph_text(p))
    )
    print(f"  labor template: placeholders {ph_count}")


def main() -> None:
    src = ROOT / "templates" / "ТД_трудовой_договор.docx"
    if not src.exists():
        raise SystemExit(f"Не найден {src}")
    prepare_labor_template(src, ROOT / "templates_ready" / "labor_contract.docx")


if __name__ == "__main__":
    main()