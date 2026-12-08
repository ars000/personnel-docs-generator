"""Раздел 11 трудового договора: метки жирные, значения — обычный текст."""

from __future__ import annotations

import re

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from .docx_engine import add_run_like, iter_paragraphs, paragraph_text, remove_paragraph
from .employers import ORG_KIND_IP

_EMPTY_KPP_RE = re.compile(r"^КПП:\s*$", re.I)
_EMPTY_LINE_RE = re.compile(r"^\s*$")
_GENERAL_SECTION_TITLE = "1. ОБЩИЕ ПОЛОЖЕНИЯ"
_BODY_FONT = "Times New Roman"

# (префикс для распознавания, каноническая метка с пробелом после)
_REQUISITES_LABEL_SPECS: tuple[tuple[str, str], ...] = (
    ("ИНН:", "ИНН: "),
    ("КПП:", "КПП: "),
    ("ОГРН:", "ОГРН: "),
    ("ОГРИП:", "ОГРИП: "),
    ("ОГРНИП:", "ОГРНИП: "),
    ("Р/С № ", "Р/С № "),
    ("Р/С №", "Р/С № "),
    ("БИК: ", "БИК: "),
    ("БИК:", "БИК: "),
    ("БИК", "БИК: "),
    ("К/С ", "К/С "),
    ("К/С", "К/С "),
    ("Юридический адрес: ", "Юридический адрес: "),
    ("Юридический адрес:", "Юридический адрес: "),
    ("ЮРИДИЧЕСКИЙ АДРЕС: ", "Юридический адрес: "),
    ("ЮРИДИЧЕСКИЙ АДРЕС:", "Юридический адрес: "),
    ("Адрес регистрации по месту жительства: ", "Адрес регистрации по месту жительства: "),
    ("Адрес регистрации по месту жительства:", "Адрес регистрации по месту жительства: "),
    ("Адрес регистрации по месту пребывания: ", "Адрес регистрации по месту пребывания: "),
    ("Адрес регистрации по месту пребывания:", "Адрес регистрации по месту пребывания: "),
    ("Паспорт гражданина: ", "Паспорт гражданина: "),
    ("Паспорт гражданина:", "Паспорт гражданина: "),
    ("выдан: ", "выдан: "),
    ("выдан:", "выдан: "),
    ("СНИЛС: ", "СНИЛС: "),
    ("СНИЛС:", "СНИЛС: "),
)

_SECTION_START = "11. АДРЕСА, РЕКВИЗИТЫ И ПОДПИСИ СТОРОН"
_PASSPORT_NUM_RE = re.compile(r"^(\{\{PASSPORT_NO_PREFIX\}\}|\№\s*)", re.IGNORECASE)
_SIGN_ROLE_MARKERS = frozenset({
    "Генеральный директор",
    "Индивидуальный предприниматель",
    "{{EMPLOYER_SIGN_ROLE}}",
})


def _rewrite_runs(par: Paragraph, label: str, value: str, *, label_bold: bool = True) -> None:
    for run in list(par.runs):
        run.text = ""
    if not par.runs:
        par.add_run("")
    par.runs[0].text = label
    par.runs[0].bold = label_bold if label else False
    if value:
        tail = add_run_like(par, value, par.runs[0])
        tail.bold = False


def _format_requisites_paragraph(par: Paragraph) -> bool:
    text = paragraph_text(par)
    if not text.strip():
        return False
    if _PASSPORT_NUM_RE.match(text):
        for run in par.runs:
            run.bold = False
        return True
    for prefix, label in _REQUISITES_LABEL_SPECS:
        if not text.startswith(prefix):
            continue
        value = text[len(prefix) :].lstrip()
        _rewrite_runs(par, label, value)
        return True
    return False


def remove_blank_between_passport_and_issued(document) -> int:
    """Убирает пустой абзац между «Паспорт гражданина» и «выдан:»."""
    pars = list(iter_paragraphs(document))
    removed = 0
    for i, par in enumerate(pars):
        if "Паспорт гражданина" not in paragraph_text(par):
            continue
        j = i + 1
        while j < len(pars):
            nxt = paragraph_text(pars[j]).strip()
            if nxt.startswith("выдан:"):
                break
            if not nxt:
                remove_paragraph(pars[j])
                pars.pop(j)
                removed += 1
                continue
            j += 1
        break
    return removed


def _remove_empty_kpp_lines(document) -> int:
    removed = 0
    for par in list(iter_paragraphs(document)):
        if _EMPTY_KPP_RE.match(paragraph_text(par).strip()):
            remove_paragraph(par)
            removed += 1
    return removed


def _set_run_font_times(run: Run) -> None:
    run.font.name = _BODY_FONT
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for key in ("ascii", "hAnsi", "cs", "eastAsia"):
        r_fonts.set(qn(f"w:{key}"), _BODY_FONT)


def _apply_document_font_times(document) -> None:
    for par in iter_paragraphs(document):
        for run in par.runs:
            if run.text:
                _set_run_font_times(run)


def _strip_paragraph_xml(par: Paragraph, local_names: tuple[str, ...]) -> None:
    p_pr = par._p.pPr
    if p_pr is None:
        return
    for name in local_names:
        el = p_pr.find(qn(f"w:{name}"))
        if el is not None:
            p_pr.remove(el)


def _center_general_provisions(document) -> None:
    """Заголовок раздела 1 — по центру, те же поля, что у обычного текста (не List Paragraph)."""
    titles = {_GENERAL_SECTION_TITLE, "ОБЩИЕ ПОЛОЖЕНИЯ"}
    normal = document.styles["Normal"]
    for par in iter_paragraphs(document):
        if paragraph_text(par).strip() not in titles:
            continue
        par.style = normal
        _strip_paragraph_xml(par, ("numPr", "ind", "tabs", "pStyle"))
        pf = par.paragraph_format
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.left_indent = None
        pf.right_indent = None
        pf.first_line_indent = None
        pf.hanging_indent = None
        for run in list(par.runs):
            run.text = ""
        if not par.runs:
            par.add_run("")
        par.runs[0].text = _GENERAL_SECTION_TITLE
        _set_run_font_times(par.runs[0])


def _bold_ip_employer_name_block(document, *, is_ip: bool) -> None:
    if not is_ip:
        return
    after_employer_heading = False
    for par in iter_paragraphs(document):
        text = paragraph_text(par).strip()
        if text == "Работодатель:":
            after_employer_heading = True
            continue
        if not after_employer_heading:
            continue
        if text == "Работник:":
            break
        if text.startswith("Индивидуальный предприниматель"):
            for run in par.runs:
                run.bold = True
            break


def _paragraph_all_text(par: Paragraph) -> str:
    """Текст абзаца включая «лишние» text nodes вне runs (иначе Word может показать старый плейсхолдер)."""
    return "".join(par._p.itertext())


def _set_paragraph_plain(par: Paragraph, text: str, *, bold: bool = True) -> None:
    """Заменить содержимое абзаца одним run (удаляет старые w:r, сохраняет pPr)."""
    p_el = par._p
    p_pr = p_el.find(qn("w:pPr"))
    for child in list(p_el):
        if child is p_pr:
            continue
        p_el.remove(child)
    run = par.add_run(text)
    run.bold = bold


def _apply_sign_role(document, *, sign_role: str) -> None:
    if not sign_role:
        return
    token = "{{EMPLOYER_SIGN_ROLE}}"
    for par in iter_paragraphs(document):
        runs_text = paragraph_text(par).strip()
        all_text = _paragraph_all_text(par).strip()
        if (
            runs_text not in _SIGN_ROLE_MARKERS
            and all_text not in _SIGN_ROLE_MARKERS
            and token not in runs_text
            and token not in all_text
            and runs_text != sign_role
            and all_text != sign_role
        ):
            continue
        _set_paragraph_plain(par, sign_role, bold=True)


def scrub_literal_placeholder(document, key: str, value: str) -> int:
    """Страховка: заменить оставшиеся {{KEY}} в w:t (и tail) по всему document.xml."""
    token = "{{%s}}" % key
    n = 0
    for el in document.element.iter():
        tag = el.tag.split("}")[-1] if isinstance(el.tag, str) else ""
        if tag == "t" and el.text and token in el.text:
            el.text = el.text.replace(token, value)
            n += 1
        tail = el.tail
        if tail and token in tail:
            el.tail = tail.replace(token, value)
            n += 1
    return n


def _set_labeled_line(par: Paragraph, line: str) -> None:
    label, _, value = line.partition(":")
    _rewrite_runs(par, f"{label}: ", value.lstrip())


def _replace_employer_labeled_line(
    document,
    *,
    line: str,
    markers: tuple[str, ...],
) -> bool:
    """Строка реквизитов работодателя — до блока «Паспорт гражданина»."""
    in_section = False
    for par in iter_paragraphs(document):
        text = paragraph_text(par).strip()
        if _SECTION_START in text:
            in_section = True
            continue
        if not in_section:
            continue
        if text.startswith("Паспорт гражданина"):
            break
        if text in _SIGN_ROLE_MARKERS:
            break
        if any(text.startswith(marker) for marker in markers) or text in markers:
            if not line.strip():
                remove_paragraph(par)
            else:
                _set_labeled_line(par, line)
            return True
    return False


def _replace_employer_address_line(document, *, line: str) -> bool:
    return _replace_employer_labeled_line(
        document,
        line=line,
        markers=(
            "ЮРИДИЧЕСКИЙ АДРЕС:",
            "Юридический адрес:",
            "Адрес регистрации по месту жительства:",
            "{{EMPLOYER_ADDRESS_LINE}}",
        ),
    )


def _replace_worker_address_line(document, *, line: str) -> bool:
    """Адрес работника — после паспорта, до роли подписанта."""
    if not line:
        return False
    in_section = False
    after_passport = False
    for par in iter_paragraphs(document):
        text = paragraph_text(par).strip()
        if _SECTION_START in text:
            in_section = True
            continue
        if not in_section:
            continue
        if text.startswith("Паспорт гражданина"):
            after_passport = True
            continue
        if not after_passport:
            continue
        if text in _SIGN_ROLE_MARKERS:
            break
        if text.startswith((
            "Адрес регистрации по месту пребывания:",
            "Адрес регистрации по месту жительства:",
        )) or text in ("{{WORKER_ADDRESS_LINE}}", "{{WORKER_ADDRESS_TABLE}}"):
            _set_labeled_line(par, line)
            return True
    return False


def _clear_orphan_address_tail(document) -> int:
    """Убирает хвост адреса работодателя, если строка адреса уже собрана в EMPLOYER_ADDRESS_LINE."""
    removed = 0
    in_section = False
    seen_address = False
    for par in list(iter_paragraphs(document)):
        text = paragraph_text(par).strip()
        if _SECTION_START in text:
            in_section = True
            continue
        if not in_section:
            continue
        if text.startswith("Паспорт гражданина") or text in _SIGN_ROLE_MARKERS:
            break
        if text.startswith((
            "Юридический адрес:",
            "ЮРИДИЧЕСКИЙ АДРЕС:",
            "Адрес регистрации по месту жительства:",
        )):
            seen_address = True
            continue
        if not seen_address:
            continue
        if not text:
            continue
        if text.startswith((
            "ИНН:", "КПП:", "ОГРН:", "ОГРИП:", "Р/С", "БИК", "К/С", "Паспорт",
            "СНИЛС:", "выдан:", "Адрес регистрации",
        )):
            break
        remove_paragraph(par)
        removed += 1
    return removed


def _remove_blank_after_employer_inn(document, *, is_ip: bool) -> None:
    if not is_ip:
        return
    pars = list(iter_paragraphs(document))
    in_section = False
    for i, par in enumerate(pars):
        text = paragraph_text(par).strip()
        if _SECTION_START in text:
            in_section = True
            continue
        if not in_section:
            continue
        if not re.match(r"^ИНН:\s*\d", text):
            continue
        j = i + 1
        while j < len(pars):
            nxt = paragraph_text(pars[j]).strip()
            if nxt.startswith(("ОГРИП:", "ОГРН:", "Р/С")):
                break
            if not nxt or _EMPTY_LINE_RE.match(nxt):
                remove_paragraph(pars[j])
                pars.pop(j)
                continue
            j += 1
        break


def format_labor_requisites_section(
    document,
    *,
    org_kind: str = "",
    sign_role: str = "",
    employer_address_line: str = "",
    worker_address_line: str = "",
    employer_kpp_line: str | None = None,
    employer_ogrn_line: str | None = None,
) -> int:
    """Жирные только метки в блоке реквизитов (п. 11); доработки для ИП/ООО."""
    is_ip = org_kind == ORG_KIND_IP
    if not sign_role:
        sign_role = (
            "Индивидуальный предприниматель" if is_ip else "Генеральный директор"
        )
    _center_general_provisions(document)
    remove_blank_between_passport_and_issued(document)
    changed = 0
    if employer_kpp_line is not None:
        if _replace_employer_labeled_line(
            document,
            line=employer_kpp_line,
            markers=("КПП:", "{{EMPLOYER_KPP_LINE}}", "{{EMPLOYER_KPP}}"),
        ):
            changed += 1
    if employer_ogrn_line is not None:
        if _replace_employer_labeled_line(
            document,
            line=employer_ogrn_line,
            markers=(
                "ОГРН:",
                "ОГРИП:",
                "ОГРНИП:",
                "{{EMPLOYER_OGRN_LINE}}",
                "{{EMPLOYER_OGRN}}",
            ),
        ):
            changed += 1
    changed += _remove_empty_kpp_lines(document)
    _bold_ip_employer_name_block(document, is_ip=is_ip)
    if employer_address_line:
        if _replace_employer_address_line(document, line=employer_address_line):
            changed += 1
        changed += _clear_orphan_address_tail(document)
    if worker_address_line:
        if _replace_worker_address_line(document, line=worker_address_line):
            changed += 1
    _apply_sign_role(document, sign_role=sign_role)
    changed += scrub_literal_placeholder(document, "EMPLOYER_SIGN_ROLE", sign_role)
    _remove_blank_after_employer_inn(document, is_ip=is_ip)
    in_section = False
    for par in iter_paragraphs(document):
        text = paragraph_text(par).strip()
        if _SECTION_START in text:
            in_section = True
            continue
        if not in_section:
            continue
        if text in _SIGN_ROLE_MARKERS or text == sign_role:
            break
        if _format_requisites_paragraph(par):
            changed += 1
    _apply_sign_role(document, sign_role=sign_role)
    changed += scrub_literal_placeholder(document, "EMPLOYER_SIGN_ROLE", sign_role)
    _apply_document_font_times(document)
    return changed
