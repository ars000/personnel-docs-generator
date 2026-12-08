"""Одноразовая подготовка шаблонов.

В репозитории строки поиска/замены завязаны на вымышленный макет (ООО «ДЕМО СТРОЙ»).
Локальные ``templates/*.docx`` должны содержать те же демо-реквизиты или скрипт правьте без коммита ПДн.

Берет оригинальные шаблоны из ``templates/`` (они не изменяются), заменяет
подчеркивания и вшитые реквизиты работодателя на плейсхолдеры вида ``{{KEY}}``
и сохраняет результат в ``templates_ready/``.

Запуск (из корня проекта):

    python tools/prepare_templates.py

Готовые файлы можно открывать и править в Word: плейсхолдеры подставляются
даже если Word разбил их на несколько кусков текста.
"""

from __future__ import annotations

import copy
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import docx  # noqa: E402

from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.text.run import Run  # noqa: E402

from app.docx_engine import (  # noqa: E402
    add_run_like,
    align_page_bottom_margin_to_top,
    apply_distribution_worker_block_layout,
    ensure_article9_new_line,
    flatten_hyperlinks,
    iter_paragraphs,
    paragraph_text,
    replace_span,
    sub_paragraph,
)

TEMPLATE_DIR = ROOT / "templates"
SRC_PROCESSING = TEMPLATE_DIR / "Согласие на обраб.персон.данных.docx"
SRC_DISTRIBUTION = TEMPLATE_DIR / "Согласие на распростр.перс.дан..docx"
SRC_LABOR = TEMPLATE_DIR / "ТД_трудовой_договор.docx"
OUT_DIR = ROOT / "templates_ready"
OUT_PROCESSING = OUT_DIR / "consent_processing.docx"
OUT_DISTRIBUTION = OUT_DIR / "consent_distribution.docx"


def ph(name: str) -> str:
    return "{{" + name + "}}"


def resolve_template_source(canonical: Path, *, globs: tuple[str, ...]) -> Path:
    """Каноническое имя в templates/ или единственный файл по маске (локальные копии не в git)."""
    if canonical.is_file():
        return canonical
    matches: list[Path] = []
    for pattern in globs:
        matches.extend(canonical.parent.glob(pattern))
    unique = sorted({p.resolve() for p in matches if p.is_file()})
    if len(unique) == 1:
        print(f"  источник для «{canonical.name}»: {unique[0].name}")
        return unique[0]
    if not unique:
        patterns = ", ".join(globs)
        raise SystemExit(
            f"Не найден исходный шаблон: {canonical}\n"
            f"  Положите файл с таким именем в templates\\ или один файл по маске: {patterns}"
        )
    names = ", ".join(p.name for p in unique)
    raise SystemExit(f"Несколько кандидатов для «{canonical.name}»: {names}")


class Counter:
    def __init__(self) -> None:
        self.counts: dict[str, int] = {}

    def apply(self, document, label: str, pattern: str, repl: str, *,
              only=None, flags: int = 0) -> int:
        total = 0
        for par in iter_paragraphs(document):
            if only is not None and not only(paragraph_text(par)):
                continue
            total += sub_paragraph(par, pattern, repl, flags)
        self.counts[label] = self.counts.get(label, 0) + total
        return total


def expect(counter: Counter, label: str, expected: int) -> None:
    actual = counter.counts.get(label, 0)
    status = "OK " if actual == expected else "!! "
    print(f"  {status}{label}: {actual} (ожидалось {expected})")
    if actual != expected:
        raise SystemExit(f"Шаблон не соответствует ожиданиям: {label}")


# --------------------------------------------------------------- реквизиты работодателя

EMPLOYER_SENTENCE = (
    r"Общество с ограниченной ответственностью\s*«\s*ДЕМО СТРОЙ\s*»\s*"
    r"\(ООО\s*«\s*ДЕМО СТРОЙ\s*»\),\s*ИНН\s*\d+,\s*ОГРН:\s*\d+,\s*"
    r"юридический адрес:\s*.*?(?=\s+на автоматизированную)"
)
EMPLOYER_SENTENCE_TAIL = (
    f", ИНН {ph('EMPLOYER_INN')}, ОГРН: {ph('EMPLOYER_OGRN')}, "
    f"юридический адрес: {ph('EMPLOYER_ADDRESS')}"
)


def replace_employer_sentence(document) -> int:
    """Реквизиты работодателя в тексте согласия.

    Жирным в образцах выделено только полное название, остальное - обычным шрифтом,
    поэтому название и «хвост» с ИНН/ОГРН/адресом - разные куски текста.
    """
    count = 0
    regex = re.compile(EMPLOYER_SENTENCE, re.S)
    for par in iter_paragraphs(document):
        match = regex.search(paragraph_text(par))
        if not match:
            continue
        replace_span(par, match.start(), match.end(), ph("EMPLOYER_NAME_FULL"))
        runs = par.runs
        name_run = next(r for r in runs if ph("EMPLOYER_NAME_FULL") in r.text)
        assert name_run.text == ph("EMPLOYER_NAME_FULL"), "название должно занимать отдельный кусок"
        # образец обычного (не жирного) форматирования - соседний текст абзаца
        plain = next(r for r in runs if r is not name_run and r.text.strip() and not r.bold)
        tail = copy.deepcopy(plain._r)
        name_run._r.addnext(tail)
        Run(tail, par).text = EMPLOYER_SENTENCE_TAIL
        count += 1
    return count


def prepare_processing_header_tables(document) -> int:
    """Шапка согласия на обработку: работодатель; ФИО работника."""
    count = 0
    for table in document.tables:
        if not table.rows:
            continue
        cell0 = table.rows[0].cells[0].text.strip()
        marker = ph("EMPLOYER_NAME_UPPER")
        if marker not in cell0 and ph("PROCESSING_HEADER_LINE1") not in cell0:
            continue
        table.rows[0].cells[0].text = ph("PROCESSING_HEADER_LINE1")
        if len(table.rows) < 2:
            table.add_row()
        table.rows[1].cells[0].text = ph("PROCESSING_HEADER_LINE2")
        while len(table.rows) > 2:
            table._tbl.remove(table.rows[-1]._tr)
        count += 1
    return count


def replace_employer_names(document, counter: Counter, prefix: str) -> None:
    counter.apply(document, f"{prefix}: ООО в тексте", r"ООО\s*«\s*ДЕМО СТРОЙ\s*»",
                  ph("EMPLOYER_NAME_SHORT"))
    counter.apply(document, f"{prefix}: полное название",
                  r"Общество с ограниченной ответственностью\s*«\s*ДЕМО СТРОЙ\s*»",
                  ph("EMPLOYER_NAME_FULL"))
    counter.apply(document, f"{prefix}: название заглавными",
                  r"ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ\s*«\s*ДЕМО СТРОЙ\s*»",
                  ph("EMPLOYER_NAME_UPPER"))


# --------------------------------------------------------------- шаблон 1: обработка ПДн


def _find_processing_worker_blocks(pars) -> list[dict[str, int]]:
    """Два блока персональных данных в теле документа (как в образце .docx)."""
    texts = [paragraph_text(p) for p in pars]
    blocks: list[dict[str, int]] = []
    for i, text in enumerate(texts):
        if not text.startswith("паспорт серии"):
            continue
        if i < 2 or not texts[i - 2].startswith("Я,"):
            continue
        if i + 3 >= len(texts):
            continue
        blocks.append({"me": i - 2, "pass": i, "issuer": i + 1, "code_reg": i + 2, "addr": i + 3})
    return blocks


def _split_processing_code_reg(code_reg, like: Run | None) -> None:
    """В образце «код подразделения» и «зарегистрированного…» — две отдельные строки."""
    full = paragraph_text(code_reg)
    marker = "зарегистрированного(ой) по адресу:"
    pos = full.find(marker)
    if pos < 0:
        return
    dept = full[:pos].rstrip()
    _clear_runs(code_reg)
    add_run_like(code_reg, f"{dept}\t", like)
    _insert_paragraph_after(
        code_reg._p,
        f"{marker} \t",  # один пробел после двоеточия, как у «кем выдан:»
        like,
        code_reg._parent,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
    )


def _prepare_processing_worker_block(document, counter: Counter, indices: dict[str, int]) -> None:
    pars = document.paragraphs
    me = pars[indices["me"]]
    passport_p = pars[indices["pass"]]
    issuer = pars[indices["issuer"]]
    code_reg = pars[indices["code_reg"]]
    addr = pars[indices["addr"]]
    like = me.runs[0] if me.runs else None

    counter.counts["блок: Я, ФИО"] = counter.counts.get("блок: Я, ФИО", 0) + sub_paragraph(
        me, r"^Я,\s*.+$", f"Я,  {ph('FIO')}\t")
    counter.counts["блок: паспорт"] = counter.counts.get("блок: паспорт", 0) + sub_paragraph(
        passport_p, r"^паспорт серии.*$", f"{ph('PASSPORT_PROCESSING_LINE')}\t")
    counter.counts["блок: кем выдан"] = counter.counts.get("блок: кем выдан", 0) + sub_paragraph(
        issuer, r"^кем выдан:.*$", f"кем выдан: {ph('PASSPORT_ISSUED_BY_PAD')}\t")
    counter.counts["блок: код подразделения"] = counter.counts.get("блок: код подразделения", 0) + \
        sub_paragraph(code_reg, r"код подразделения:\s*[\d\-]+_+",
                      f"код подразделения: {ph('PASSPORT_DEPT_CODE')}")
    counter.counts["блок: адрес регистрации"] = counter.counts.get("блок: адрес регистрации", 0) + \
        sub_paragraph(
            code_reg,
            r"(зарегистрированного\(ой\) по адресу: )_+",
            lambda m: m.group(1),
        )
    counter.counts["блок: строки адреса"] = counter.counts.get("блок: строки адреса", 0) + \
        sub_paragraph(addr, r"^.+_+$", f"{ph('PROCESSING_ADDRESS_LINE1')}\t")
    anchor = addr._p
    for n in range(2, 5):
        anchor = _insert_paragraph_after(
            anchor, f"{ph(f'PROCESSING_ADDRESS_LINE{n}')}\t", like, addr._parent,
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
        )
        counter.counts["блок: строки адреса"] = counter.counts.get("блок: строки адреса", 0) + 1
    _split_processing_code_reg(code_reg, like)


def prepare_processing(src: Path) -> None:
    print("Шаблон: согласие на обработку ПДн")
    document = docx.Document(str(src))
    flatten_hyperlinks(document)
    counter = Counter()
    pars = document.paragraphs

    counter.counts["реквизиты работодателя в тексте согласия"] = replace_employer_sentence(document)
    replace_employer_names(document, counter, "обраб")
    counter.counts["обраб: шапка таблица"] = prepare_processing_header_tables(document)

    blocks = _find_processing_worker_blocks(pars)
    if len(blocks) != 2:
        raise SystemExit(f"ожидалось 2 блока персональных данных, найдено {len(blocks)}")
    for indices in sorted(blocks, key=lambda b: b["me"], reverse=True):
        _prepare_processing_worker_block(document, counter, indices)

    def is_sign(text: str) -> bool:
        return text.startswith("«") and "г." in text

    counter.apply(document, "дата: год", r"202_+", ph("SIGN_YEAR"), only=is_sign)
    counter.apply(document, "подпись: расшифровка", r"_+$", f"_____{ph('SIGN_NAME')}_____",
                  only=is_sign)

    ensure_article9_new_line(document)

    print(f"  найдено замен: {sum(counter.counts.values())}")
    expect(counter, "реквизиты работодателя в тексте согласия", 2)
    expect(counter, "блок: Я, ФИО", 2)
    expect(counter, "блок: паспорт", 2)
    expect(counter, "блок: кем выдан", 2)
    expect(counter, "блок: код подразделения", 2)
    expect(counter, "блок: адрес регистрации", 2)
    expect(counter, "блок: строки адреса", 8)
    expect(counter, "дата: год", 2)
    expect(counter, "подпись: расшифровка", 2)
    expect(counter, "обраб: название заглавными", 2)
    for label, count in counter.counts.items():
        print(f"     {label}: {count}")
    OUT_DIR.mkdir(exist_ok=True)
    document.save(OUT_PROCESSING)


# --------------------------------------------------------------- шаблон 2: распространение


def _set_bottom_border(paragraph, size: str = "12") -> None:
    """Черта на всю ширину абзаца (как в скрине подписи)."""
    p_pr = paragraph._p.get_or_add_pPr()
    # убрать старую рамку, если есть
    for child in list(p_pr):
        if child.tag == qn("w:pBdr"):
            p_pr.remove(child)
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)  # единицы 1/8 pt
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")
    p_bdr.append(bottom)
    p_pr.append(p_bdr)



def _full_width_line_table(text: str, *, align: str = "left",
                           border_sz: str = "6", font_pt: int | None = None,
                           right_indent_twips: int = 0):
    """Одноячеечная таблица 100% ширины с нижней чертой - линия не сжимается до длины текста."""
    tbl = OxmlElement("w:tbl")
    tbl_pr = OxmlElement("w:tblPr")
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), "5000")
    tbl_w.set(qn("w:type"), "pct")
    tbl_pr.append(tbl_w)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tbl_pr.append(borders)
    tbl.append(tbl_pr)
    grid = OxmlElement("w:tblGrid")
    grid_col = OxmlElement("w:gridCol")
    grid_col.set(qn("w:w"), "9000")
    grid.append(grid_col)
    tbl.append(grid)

    tr = OxmlElement("w:tr")
    tr_pr = OxmlElement("w:trPr")
    tr_pr.append(OxmlElement("w:cantSplit"))
    tr.append(tr_pr)
    tc = OxmlElement("w:tc")
    tc_pr = OxmlElement("w:tcPr")
    tc_w = OxmlElement("w:tcW")
    tc_w.set(qn("w:w"), "5000")
    tc_w.set(qn("w:type"), "pct")
    tc_pr.append(tc_w)
    tc_borders = OxmlElement("w:tcBorders")
    for edge, val in (("top", "nil"), ("left", "nil"), ("right", "nil"), ("bottom", "single")):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), val)
        if val == "single":
            el.set(qn("w:sz"), border_sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
        tc_borders.append(el)
    tc_pr.append(tc_borders)
    tc.append(tc_pr)
    p = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), align)
    p_pr.append(jc)
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "40")
    spacing.set(qn("w:after"), "40")
    p_pr.append(spacing)
    if right_indent_twips:
        ind = OxmlElement("w:ind")
        ind.set(qn("w:right"), str(right_indent_twips))
        p_pr.append(ind)
    p.append(p_pr)
    r = OxmlElement("w:r")
    if font_pt is not None:
        r_pr = OxmlElement("w:rPr")
        for tag in ("w:sz", "w:szCs"):
            sz = OxmlElement(tag)
            sz.set(qn("w:val"), str(font_pt * 2))
            r_pr.append(sz)
        r.append(r_pr)
    t = OxmlElement("w:t")
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    p.append(r)
    tc.append(p)
    tr.append(tc)
    tbl.append(tr)
    return tbl


def _replace_paragraph_with_table(paragraph, table_element) -> None:
    paragraph._p.addnext(table_element)
    paragraph._element.getparent().remove(paragraph._element)


def _insert_paragraph_after(anchor, text: str, like: Run | None, parent,
                            *, alignment=WD_ALIGN_PARAGRAPH.LEFT):
    """Новый абзац сразу после элемента (таблица или абзац)."""
    from docx.text.paragraph import Paragraph

    new_p = OxmlElement("w:p")
    anchor.addnext(new_p)
    par = Paragraph(new_p, parent)
    par.alignment = alignment
    add_run_like(par, text, like)
    return new_p


def _layout_distribution_address_paragraphs(addr_par, like: Run | None) -> None:
    """«кем выдан», «код подразделения», адрес регистрации — как в согласии на обработку ПД."""
    block_parent = addr_par._parent
    full = paragraph_text(addr_par)
    if "\n" in full:
        _, label_part = full.split("\n", 1)
        label_part = label_part.strip()
        if not label_part.startswith("зарегистрированного"):
            label_part = "зарегистрированного(ой) по адресу: \t"
        elif "по адресу:" in label_part and "\t" not in label_part:
            label_part = re.sub(r"(по адресу:\s*)(.*)$", r"\1\t", label_part)
    else:
        label_part = "зарегистрированного(ой) по адресу: \t"

    _clear_runs(addr_par)
    add_run_like(addr_par, f"кем выдан: {ph('PASSPORT_ISSUED_BY_PAD')}\t", like)
    addr_par.alignment = WD_ALIGN_PARAGRAPH.LEFT

    dept_p = _insert_paragraph_after(
        addr_par._p,
        f"код подразделения: {ph('PASSPORT_DEPT_CODE')}\t",
        like,
        block_parent,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
    )
    label_p = _insert_paragraph_after(
        dept_p, label_part, like, block_parent,
        alignment=WD_ALIGN_PARAGRAPH.LEFT)
    addr1_p = _insert_paragraph_after(
        label_p, f"{ph('DIST_ADDRESS_LINE1')}\t", like, block_parent,
        alignment=WD_ALIGN_PARAGRAPH.LEFT)
    _insert_paragraph_after(
        addr1_p, f"{ph('DIST_ADDRESS_LINE2')}\t", like, block_parent,
        alignment=WD_ALIGN_PARAGRAPH.LEFT)


def _clear_runs(paragraph) -> None:
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)


def prepare_distribution(src: Path) -> None:
    print("Шаблон: согласие на распространение ПДн")
    document = docx.Document(str(src))
    counter = Counter()
    pars = document.paragraphs
    worker_style_p_pr = copy.deepcopy(pars[5]._p.pPr) if pars[5]._p.pPr is not None else None

    # ---- шапка работодателя: адрес в две строки (после города)
    counter.apply(document, "распр: полное название",
                  r"Общество с ограниченной ответственностью\s*«\s*ДЕМО СТРОЙ\s*»",
                  ph("EMPLOYER_NAME_HEADER"), only=lambda t: t.strip().startswith("Общество"))
    # убрать ведущие пробелы (они были для выравнивания вправо) - оставляем выравнивание абзаца
    sub_paragraph(pars[1], r"^\s*Адрес:.*$", f"Адрес: {ph('EMPLOYER_ADDRESS_LINE1')}")
    assert paragraph_text(pars[2]).strip().startswith("Пр-кт"), "ожидалась вторая строка адреса"
    _clear_runs(pars[2])
    add_run_like(pars[2], ph("EMPLOYER_ADDRESS_LINE2"), pars[1].runs[0] if pars[1].runs else None)
    sub_paragraph(
        pars[3], r"^\s*ИНН.*$",
        f"ИНН {ph('EMPLOYER_INN')}, ОГРН: {ph('EMPLOYER_OGRN')}{ph('EMPLOYER_OKVED_PART')}")

    texts = [paragraph_text(p) for p in pars]
    i_from = next(i for i, t in enumerate(texts) if t.startswith("от:"))
    i_pass = next(i for i, t in enumerate(texts) if t.startswith("паспорт серии"))
    i_addr = i_pass + 1
    i_phone = next(i for i, t in enumerate(texts) if t.startswith("телефон:"))
    i_me = next(i for i, t in enumerate(texts) if t.startswith("Я,"))
    i_sign = next(i for i, t in enumerate(texts) if "Дата, подпись" in t and "______" in t)

    # ---- блок данных работника: поля с «_» и выравнивание влево (как в образце)
    n = sub_paragraph(pars[i_from], r"от: _+", f"от: {ph('FROM_FIO')}\t")
    counter.counts["от: ФИО"] = n
    pars[i_from].alignment = WD_ALIGN_PARAGRAPH.LEFT

    n = sub_paragraph(pars[i_pass], r"^паспорт серии.*$", f"{ph('PASSPORT_DIST_LINE')}\t")
    counter.counts["паспорт: строка 1"] = n
    # паспорт — подчёркивания только в полях
    pars[i_pass].alignment = WD_ALIGN_PARAGRAPH.LEFT
    pars[i_phone].alignment = WD_ALIGN_PARAGRAPH.LEFT

    n = sub_paragraph(pars[i_addr], r"^_+(?=\s*\n)", "")
    counter.counts["паспорт: кем выдан"] = n
    n = sub_paragraph(pars[i_addr], r"(?<=по адресу: )_+", "")
    counter.counts["адрес регистрации"] = n

    n = sub_paragraph(pars[i_phone], r"^телефон:.*$", f"{ph('PHONE_EMAIL_DIST_LINE')}\t")
    counter.counts["телефон и email"] = 1

    like = pars[i_from].runs[0] if pars[i_from].runs else None
    _layout_distribution_address_paragraphs(pars[i_addr], like)
    counter.counts["паспорт: кем выдан"] = 1
    counter.counts["код подразделения"] = 1

    # ---- «Я, ФИО___ , руководствуясь…» — один абзац, как в образце (запятая, без разрыва)
    texts = [paragraph_text(p) for p in document.paragraphs]
    i_me = next(i for i, t in enumerate(texts) if t.startswith("Я,"))
    me = document.paragraphs[i_me]
    n = sub_paragraph(me, r"ООО\s*«\s*ДЕМО СТРОЙ\s*»", ph("EMPLOYER_NAME_SHORT"))
    counter.counts["ООО в тексте"] = n
    n = sub_paragraph(
        me,
        r"Я,\s*_+,\s*руководствуясь",
        f"Я,____{ph('FIO_ME_SLOT')}, руководствуясь",
    )
    counter.counts["Я, ФИО"] = n

    apply_distribution_worker_block_layout(document, style_p_pr=worker_style_p_pr)
    from app.docx_engine import _distribution_worker_block_paragraphs
    worker_block = _distribution_worker_block_paragraphs(document)
    if len(worker_block) != 8:
        raise SystemExit(f"ожидалось 8 строк блока работника под шапкой, найдено {len(worker_block)}")
    if not paragraph_text(worker_block[-1]).startswith("телефон:") and "PHONE_EMAIL" not in paragraph_text(
            worker_block[-1]):
        raise SystemExit("последняя строка блока работника должна быть телефон / email")

    # ---- подпись: таблица на всю ширину
    texts = [paragraph_text(p) for p in document.paragraphs]
    i_sign = next(i for i, t in enumerate(texts) if "Дата, подпись" in t and "______" in t)
    sign = document.paragraphs[i_sign]
    prev = sign._p.getprevious()
    while prev is not None and prev.tag == qn("w:p") and not "".join(prev.itertext()).strip():
        gone = prev
        prev = prev.getprevious()
        gone.getparent().remove(gone)

    # таблица на всю ширину: фамилия (справа, с отступом) и строка подписи 7 пт
    tbl = OxmlElement("w:tbl")
    tbl_pr = OxmlElement("w:tblPr")
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), "5000")
    tbl_w.set(qn("w:type"), "pct")
    tbl_pr.append(tbl_w)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tbl_pr.append(borders)
    tbl.append(tbl_pr)
    grid = OxmlElement("w:tblGrid")
    grid_col = OxmlElement("w:gridCol")
    grid_col.set(qn("w:w"), "9000")
    grid.append(grid_col)
    tbl.append(grid)

    def _row(text: str, align: str, *, bottom_border: bool = False,
             font_pt: int | None = None, right_indent_twips: int = 0):
        # берём единственную строку из helper-таблицы
        helper = _full_width_line_table(
            text, align=align, border_sz="12" if bottom_border else "0",
            font_pt=font_pt, right_indent_twips=right_indent_twips)
        tr = helper.find(qn("w:tr"))
        if not bottom_border:
            # убрать нижнюю границу у ячейки
            tc_pr = tr.find(qn("w:tc")).find(qn("w:tcPr"))
            tc_borders = tc_pr.find(qn("w:tcBorders"))
            if tc_borders is not None:
                tc_pr.remove(tc_borders)
        return tr

    tbl.append(_row(ph("SIGN_NAME"), "right", bottom_border=True, right_indent_twips=1100))
    tbl.append(_row("Дата, подпись, расшифровка подписи", "center", font_pt=7))
    sign._p.addnext(tbl)
    sign._element.getparent().remove(sign._element)
    counter.counts["подпись"] = 1

    # убрать хвостовые пустые абзацы (из-за них Word иногда делает пустую страницу)
    body = document.element.body
    for child in list(body)[::-1]:
        if child.tag == qn("w:sectPr"):
            continue
        if child.tag != qn("w:p"):
            break
        if "".join(child.itertext()).strip():
            break
        body.remove(child)

    n = counter.apply(document, "банк", r'ПАО\s*"Банк Пример"\s*г\.\s*Москва', ph("EMPLOYER_BANK"))

    for label, expected in [("от: ФИО", 1), ("паспорт: строка 1", 1), ("паспорт: кем выдан", 1),
                            ("код подразделения", 1), ("адрес регистрации", 1),
                            ("телефон и email", 1), ("Я, ФИО", 1),
                            ("ООО в тексте", 1), ("подпись", 1), ("банк", 1)]:
        expect(counter, label, expected)
    align_page_bottom_margin_to_top(document)
    OUT_DIR.mkdir(exist_ok=True)
    document.save(OUT_DISTRIBUTION)



def main() -> None:
    TEMPLATE_DIR.mkdir(exist_ok=True)
    proc_src = resolve_template_source(
        SRC_PROCESSING,
        globs=("Согласие на обраб.персон.данных.docx", "*обраб*персон*.docx"),
    )
    dist_src = resolve_template_source(
        SRC_DISTRIBUTION,
        globs=("Согласие на распростр.перс.дан..docx", "*распростр*.docx"),
    )
    prepare_processing(proc_src)
    prepare_distribution(dist_src)
    sys.path.insert(0, str(ROOT / "tools"))
    from labor_template import prepare_labor_template

    labor_matches = sorted(TEMPLATE_DIR.glob("*трудовой*договор*.docx"))
    if SRC_LABOR.is_file():
        labor_src = SRC_LABOR
    elif len(labor_matches) == 1:
        labor_src = labor_matches[0]
        print(f"  источник для «{SRC_LABOR.name}»: {labor_src.name}")
    else:
        labor_src = None
    if labor_src is not None:
        prepare_labor_template(labor_src, OUT_DIR / "labor_contract.docx")
    else:
        print(f"  пропуск трудового договора: нет {SRC_LABOR} и подходящей маски *трудовой*договор*.docx")
    print(f"Готово. Шаблоны с плейсхолдерами: {OUT_DIR}")


if __name__ == "__main__":
    main()
