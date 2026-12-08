"""Работа с текстом в .docx с сохранением форматирования.

Главная сложность Word-документов: один видимый фрагмент текста часто разбит на
несколько «runs» (кусков с одинаковым или разным форматированием). Поэтому
замены делаются по символьным диапазонам абзаца: форматирование первого
затронутого куска сохраняется, остальные затронутые куски очищаются.
"""

from __future__ import annotations

import copy
import re
from typing import Callable, Iterator, Mapping, Union

import docx
from docx.document import Document as _Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from docx.shared import Pt

PLACEHOLDER_RE = re.compile(r"\{\{\s*(\w+)\s*\}\}")

Replacement = Union[str, Callable[[re.Match], str]]


# ---------------------------------------------------------------- обход документа


def _iter_table_paragraphs(table: Table) -> Iterator[Paragraph]:
    seen = set()
    for row in table.rows:
        for cell in row.cells:
            # объединенные ячейки возвращаются несколько раз
            if id(cell._tc) in seen:
                continue
            seen.add(id(cell._tc))
            for par in cell.paragraphs:
                yield par
            for inner in cell.tables:
                yield from _iter_table_paragraphs(inner)


def iter_paragraphs(document: _Document) -> Iterator[Paragraph]:
    """Все абзацы документа: тело, таблицы (в т.ч. вложенные), колонтитулы."""
    yield from document.paragraphs
    for table in document.tables:
        yield from _iter_table_paragraphs(table)
    for section in document.sections:
        for part in (section.header, section.footer, section.first_page_header,
                     section.first_page_footer, section.even_page_header,
                     section.even_page_footer):
            if part is None or part.is_linked_to_previous:
                continue
            yield from part.paragraphs
            for table in part.tables:
                yield from _iter_table_paragraphs(table)


# ---------------------------------------------------------------- замены в абзаце


def paragraph_text(par: Paragraph) -> str:
    return "".join(run.text for run in par.runs)


def replace_span(par: Paragraph, start: int, end: int, new_text: str) -> None:
    """Заменяет символы [start, end) абзаца на new_text.

    Форматирование берется у куска, в котором начинается заменяемый диапазон.
    При start == end текст просто вставляется в позицию start.
    """
    runs = par.runs
    hit: list[tuple[Run, int, int, str]] = []
    pos = 0
    for run in runs:
        text = run.text
        r0, r1 = pos, pos + len(text)
        pos = r1
        if end > start:
            if r0 < end and r1 > start:
                hit.append((run, r0, r1, text))
        elif r0 <= start <= r1:
            hit.append((run, r0, r1, text))
            break
    if not hit:
        if runs:
            runs[-1].text = runs[-1].text + new_text
        else:
            par.add_run(new_text)
        return
    first_run, f0, _f1, first_text = hit[0]
    last_run, l0, _l1, last_text = hit[-1]
    left = first_text[: start - f0]
    right = last_text[end - l0:] if end > l0 else last_text
    if first_run is last_run:
        first_run.text = left + new_text + right
        return
    first_run.text = left + new_text
    for run, *_ in hit[1:-1]:
        run.text = ""
    last_run.text = right


def sub_paragraph(par: Paragraph, pattern: Union[str, re.Pattern], repl: Replacement,
                  flags: int = 0) -> int:
    """Аналог re.sub для абзаца. Возвращает количество замен."""
    regex = re.compile(pattern, flags) if isinstance(pattern, str) else pattern
    text = paragraph_text(par)
    matches = list(regex.finditer(text))
    for match in reversed(matches):
        new = repl(match) if callable(repl) else repl
        replace_span(par, match.start(), match.end(), new)
    return len(matches)


def add_run_like(par: Paragraph, text: str, like: Run | None = None) -> Run:
    """Добавляет в конец абзаца кусок текста с форматированием другого куска."""
    run = par.add_run(text)
    if like is not None and like._r.rPr is not None:
        if run._r.rPr is not None:
            run._r.remove(run._r.rPr)
        run._r.insert(0, copy.deepcopy(like._r.rPr))
    return run


def remove_paragraph(par: Paragraph) -> None:
    element = par._element
    element.getparent().remove(element)


# ---------------------------------------------------------------- подстановка данных


def _paragraph_has_placeholders(par: Paragraph) -> bool:
    """Плейсхолдеры в гиперссылках Word не входят в run.text — смотрим и itertext."""
    if "{{" in paragraph_text(par):
        return True
    return "{{" in "".join(par._p.itertext())


def fill_placeholders(document: _Document, values: Mapping[str, str]) -> set[str]:
    """Подставляет значения вместо {{KEY}}. Возвращает набор не найденных ключей."""
    flatten_hyperlinks(document)
    missing: set[str] = set()

    def repl(match: re.Match) -> str:
        key = match.group(1)
        if key in values:
            return values[key]
        missing.add(key)
        return match.group(0)

    for par in iter_paragraphs(document):
        if _paragraph_has_placeholders(par):
            sub_paragraph(par, PLACEHOLDER_RE, repl)
    return missing


_LABEL_FRAGMENTS = (
    "паспорт серии", "№", "выдан", "года", "телефон:", "адрес электронной почты:",
    "зарегистрированного(ой) по адресу:", "руководствуясь", "кем выдан:",
    "код подразделения:",
)


def _insert_run_after(run: Run, text: str, *, underline: bool | None = None) -> Run:
    new_r = OxmlElement("w:r")
    run._r.addnext(new_r)
    new_run = Run(new_r, run._parent)
    new_run.text = text
    if run._r.rPr is not None:
        if new_run._r.rPr is not None:
            new_run._r.remove(new_run._r.rPr)
        new_run._r.insert(0, copy.deepcopy(run._r.rPr))
    if underline is False:
        new_run.underline = False
    elif underline is True:
        new_run.underline = True
    return new_run


def _has_letter_or_digit(text: str) -> bool:
    return bool(re.search(r"[\w\dА-Яа-яЁё]", text))


def _is_label_only(text: str) -> bool:
    stripped = text.strip()
    if not stripped or set(stripped) <= {"_", " "}:
        return True
    for label in _LABEL_FRAGMENTS:
        if stripped == label or stripped.startswith(label) and not _has_letter_or_digit(
                stripped[len(label):].lstrip(":_ ")):
            return True
    return stripped in ("от:", "Я,", ",")


def _passport_dist_line_pieces(text: str) -> list[tuple[str, bool]] | None:
    """Строка паспорта в распространении: фиксированные поля серии и номера с underline."""
    plain = text.replace("\t", "")
    m = re.match(
        r"^(?P<prefix>паспорт серии )(?P<series>.+)№ (?P<number>.+), выдан: "
        r"(?P<date>[\d./]+)(?P<suffix> года.*)$",
        plain,
        flags=re.DOTALL,
    )
    if not m:
        return None
    tail = m.group("suffix")
    tab = "\t" if text.endswith("\t") else ""
    return [
        (m.group("prefix"), False),
        (m.group("series"), True),
        ("№ ", False),
        (m.group("number"), True),
        (", выдан: ", False),
        (m.group("date"), True),
        (tail.rstrip("\t"), False),
        *((("\t", False),) if tab else ()),
    ]


def _passport_tail_pieces(text: str) -> list[tuple[str, bool]]:
    pattern = re.compile(
        r"№|, выдан:?| года|_+|[\d/\.]+(?:_+)?|[^_№\d/\.]+",
    )
    pieces: list[tuple[str, bool]] = []
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            pieces.append((text[pos:m.start()], False))
        chunk = m.group(0)
        ul = bool(re.fullmatch(r"[\d/\.]+(?:_+)?", chunk) and re.search(r"\d", chunk))
        if re.fullmatch(r"[\d/\.]+", chunk):
            ul = True
        elif re.fullmatch(r"[\d/\.]+_+", chunk):
            val, pad = re.match(r"^([\d/\.]+)(_+)$", chunk).groups()
            pieces.append((val, True))
            pieces.append((pad, False))
            pos = m.end()
            continue
        pieces.append((chunk, ul))
        pos = m.end()
    if pos < len(text):
        pieces.append((text[pos:], False))
    return pieces


def _split_run_into_pieces(par: Paragraph, run: Run, text: str) -> None:
    """Разбивает один run с подписью и полями на куски; подчёркивает только значения."""
    if text.lower().startswith("кем выдан:"):
        issuer_line = _processing_issuer_line_pieces(text)
        if issuer_line is not None:
            pieces = issuer_line
            run.text = pieces[0][0]
            run.underline = pieces[0][1]
            prev = run
            for piece, ul in pieces[1:]:
                if not piece:
                    continue
                prev = _insert_run_after(prev, piece, underline=ul)
            return

    if "паспорт" in text or "телефон:" in text:
        dist_line = _passport_dist_line_pieces(text)
        if dist_line is not None:
            pieces = dist_line
        elif "телефон:" in text:
            pattern = re.compile(
                r"телефон:|, адрес электронной почты:|_+"
                r"|[\d/\.@]+(?:_+)?"
                r"|[^_№\d/\.@]+",
            )
            pieces = []
            pos = 0
            for m in pattern.finditer(text):
                if m.start() > pos:
                    pieces.append((text[pos:m.start()], False))
                chunk = m.group(0)
                ul = bool(re.fullmatch(r"[\d/\.@]+(?:_+)?", chunk) and re.search(r"[\d@]", chunk))
                if re.fullmatch(r"[\d/\.@]+", chunk):
                    ul = True
                elif re.fullmatch(r"[\d/\.@]+_+", chunk):
                    val, pad = re.match(r"^([\d/\.@]+)(_+)$", chunk).groups()
                    pieces.append((val, True))
                    pieces.append((pad, False))
                    pos = m.end()
                    continue
                pieces.append((chunk, ul))
                pos = m.end()
            if pos < len(text):
                pieces.append((text[pos:], False))
        else:
            pieces = _passport_tail_pieces(text)
        if not pieces:
            return
        run.text = pieces[0][0]
        run.underline = pieces[0][1]
        prev = run
        for piece, ul in pieces[1:]:
            if not piece:
                continue
            prev = _insert_run_after(prev, piece, underline=ul)
        return

    m = re.match(r"^(от:\s*)(.+)$", text)
    if m:
        prefix, rest = m.group(1), m.group(2)
        run.text = prefix
        tail = re.match(r"^(.+?)(_+)$", rest)
        if tail and _has_letter_or_digit(tail.group(1)):
            val_run = _insert_run_after(run, tail.group(1), underline=True)
            _insert_run_after(val_run, tail.group(2), underline=False)
        elif _has_letter_or_digit(rest):
            _insert_run_after(run, rest, underline=True)
        return

    m = re.match(r"^(Я,____)(.+?)(_+)(,.*)$", text) or re.match(r"^(Я,)(.+?)(_+)(,.*)$", text)
    if m:
        run.text = m.group(1)
        val_run = _insert_run_after(run, m.group(2), underline=True)
        pad_run = _insert_run_after(val_run, m.group(3), underline=False)
        _insert_run_after(pad_run, m.group(4), underline=False)
        return

    m = re.match(r"^(зарегистрированного\(ой\) по адресу:\s*)(_+)$", text)
    if m:
        run.text = m.group(1)
        _insert_run_after(run, m.group(2), underline=False)
        return

    tail = re.match(r"^(.+?)(_+)$", text)
    if tail and _has_letter_or_digit(tail.group(1)) and not _is_label_only(tail.group(1)):
        run.text = tail.group(1)
        run.underline = True
        _insert_run_after(run, tail.group(2), underline=False)
        return

    if (
        _has_letter_or_digit(text)
        and not _is_label_only(text)
        and "_" not in text
        and not text.startswith((",", "паспорт", "телефон", "зарегистрированного"))
        and "руководствуясь" not in text
    ):
        run.underline = True


def underline_me_paragraph(par: Paragraph) -> None:
    raw = paragraph_text(par)
    tab_suffix = "\t" if raw.endswith("\t") else ""
    text = raw.rstrip("\t")
    m = re.match(r"^(Я,)(\s{2,})(.+)$", text)
    if m and _has_letter_or_digit(m.group(3)):
        prefix = m.group(1) + m.group(2)
        value = m.group(3)
        while len(par.runs) > 1:
            par.runs[-1]._r.getparent().remove(par.runs[-1]._r)
        run = par.runs[0] if par.runs else par.add_run("")
        run.text = prefix
        run.underline = False
        val_run = _insert_run_after(run, value, underline=True)
        if tab_suffix:
            _insert_run_after(val_run, tab_suffix, underline=False)
        return
    for run in list(par.runs):
        text = run.text or ""
        m = re.match(r"^(Я,____)(.+?)(_+)(,.*)$", text)
        if not m:
            m = re.match(r"^(Я,)(.+?)(_+)(,.*)$", text)
        if m and _has_letter_or_digit(m.group(2)):
            run.text = m.group(1)
            val_run = _insert_run_after(run, m.group(2), underline=True)
            pad_run = _insert_run_after(val_run, m.group(3), underline=False)
            _insert_run_after(pad_run, m.group(4), underline=False)
            return


def _underline_tab_line_values(par: Paragraph) -> None:
    """Строка с табом: подчеркнуть значения; линия до края — только лидер табуляции."""
    full = paragraph_text(par).rstrip("\t")
    if full.startswith("паспорт") or full.startswith("телефон:"):
        for run in list(par.runs):
            chunk = (run.text or "").replace("\t", "")
            if chunk and ("паспорт" in chunk or "телефон:" in chunk or re.search(r"\d", chunk)):
                _split_run_into_pieces(par, run, chunk)
        _ensure_trailing_tab(par)
        return
    if full.startswith("от:"):
        for run in list(par.runs):
            raw = run.text or ""
            chunk = raw.replace("\t", "")
            m = re.match(r"^(от:\s*)(.+)$", chunk)
            if not m:
                run.underline = False
                continue
            val = re.sub(r"_+$", "", m.group(2))
            tail_tab = "\t" if raw.endswith("\t") else ""
            if val and _has_letter_or_digit(val):
                run.text = m.group(1)
                run.underline = False
                val_run = _insert_run_after(run, val, underline=True)
                if tail_tab:
                    _insert_run_after(val_run, tail_tab, underline=False)
            else:
                run.text = m.group(1) + val + tail_tab
                run.underline = False
        return
    if full.startswith("зарегистрированного"):
        for run in par.runs:
            run.underline = False
        return
    if full.lower().startswith("кем выдан:"):
        for run in list(par.runs):
            chunk = (run.text or "").replace("\t", "")
            if chunk and chunk.lower().startswith("кем выдан"):
                _split_run_into_pieces(
                    par, run, chunk + ("\t" if paragraph_text(par).endswith("\t") else ""))
        for run in par.runs:
            if (run.text or "").lower().startswith("кем выдан"):
                run.underline = False
        _ensure_trailing_tab(par)
        return
    if full.lower().startswith("код подразделения"):
        for run in list(par.runs):
            chunk = (run.text or "").replace("\t", "")
            if chunk.lower().startswith("код подразделения"):
                pieces = _processing_dept_line_pieces(
                    chunk + ("\t" if paragraph_text(par).endswith("\t") else ""))
                if pieces:
                    run.text = pieces[0][0]
                    run.underline = False
                    prev = run
                    for piece, ul in pieces[1:]:
                        if piece:
                            prev = _insert_run_after(prev, piece, underline=ul)
                break
        _ensure_trailing_tab(par)
        return
    for run in par.runs:
        raw = run.text or ""
        val = re.sub(r"_+$", "", raw.replace("\t", ""))
        run.text = val + ("\t" if raw.endswith("\t") else "")
        run.underline = bool(val and _has_letter_or_digit(val) and not _is_label_only(val))
    _ensure_trailing_tab(par)


def underline_worker_values(par: Paragraph) -> None:
    """Подчёркивание введённых значений; символы «_» в хвосте поля остаются без underline."""
    text_all = paragraph_text(par).strip()
    if text_all.startswith("Я,"):
        underline_me_paragraph(par)
        return
    if text_all.endswith("\t") or "\t" in text_all:
        _underline_tab_line_values(par)
        _collapse_underscores_before_tab(par)
        _clear_underscore_underlines(par)
        return
    if text_all.startswith("паспорт") or text_all.startswith("телефон:"):
        for run in list(par.runs):
            if run.text and (
                "паспорт" in run.text or "телефон:" in run.text or re.search(r"\d", run.text)
            ):
                _split_run_into_pieces(par, run, run.text)
        return

    idx = 0
    while idx < len(par.runs):
        run = par.runs[idx]
        text = run.text or ""
        if not text or set(text) <= {"_", " "}:
            idx += 1
            continue
        if text.startswith(", ") or "руководствуясь" in text:
            idx += 1
            continue
        before = len(par.runs)
        _split_run_into_pieces(par, run, text)
        idx += max(1, len(par.runs) - before + 1)


def _distribution_worker_block_paragraphs(document: _Document) -> list[Paragraph]:
    """Абзацы под шапкой: от «от:» до строки «телефон:» включительно."""
    pars = document.paragraphs
    start: int | None = None
    for i, par in enumerate(pars):
        if paragraph_text(par).startswith("от:"):
            start = i
            break
    if start is None:
        return []
    block: list[Paragraph] = []
    for par in pars[start:]:
        block.append(par)
        text = paragraph_text(par).lstrip()
        if text.startswith("телефон:") or "PHONE_EMAIL_DIST_LINE" in text:
            break
        if len(block) >= 8:
            break
    return block


def _ensure_trailing_tab(par: Paragraph) -> None:
    if paragraph_text(par).endswith("\t"):
        return
    if par.runs:
        par.runs[-1].text = par.runs[-1].text + "\t"
    else:
        par.add_run("\t")


def _section_text_width_twips(section) -> int:
    """Ширина текстовой области (twips), не EMU."""
    return int(section.page_width.twips - section.left_margin.twips - section.right_margin.twips)


PROCESSING_PASSPORT_LINE_PT = 12 * 1.1
PROCESSING_PASSPORT_LINE_TWIPS = "220"  # 200 twips + 10%

def _worker_line_spacing(p_pr, *, line_twips: str = "200") -> None:
    """Плотнее шапки: фиксированная высота строки, без отступов до/после."""
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:beforeAutospacing"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:afterAutospacing"), "0")
    spacing.set(qn("w:line"), line_twips)
    spacing.set(qn("w:lineRule"), "exact")
    p_pr.append(spacing)


def _collapse_underscores_before_tab(par: Paragraph) -> None:
    """Убрать символы «_» сразу перед табом — линию рисует лидер табуляции."""
    for run in par.runs:
        if "\t" not in (run.text or ""):
            continue
        run.text = re.sub(r"_+(?=\t)", "", run.text)
    runs = par.runs
    if len(runs) >= 2 and (runs[-1].text or "").endswith("\t"):
        prev = runs[-2].text or ""
        if prev and set(prev) <= {"_"}:
            runs[-2].text = ""


def _clear_underscore_underlines(par: Paragraph) -> None:
    for run in par.runs:
        t = (run.text or "").replace("\t", "")
        if not t or set(t) <= {"_"}:
            run.underline = False


def _strip_underscore_chars_except_phone(par: Paragraph) -> None:
    """Убрать «_» перед конечным табом; в строке телефона «_» оставляем."""
    if paragraph_text(par).lstrip().startswith("телефон:"):
        _collapse_underscores_before_tab(par)
        return
    for run in par.runs:
        if run.text and "_" in run.text:
            run.text = run.text.replace("_", "")


def _clear_distribution_tab_line_underlines(par: Paragraph) -> None:
    """Линия до края — лидер табуляции; font underline даёт «двойную» линию."""
    for run in par.runs:
        run.underline = False


def _detach_trailing_tab_from_runs(par: Paragraph) -> None:
    """Таб с лидером «_» — отдельный run без подчёркивания (как в образце)."""
    for run in list(par.runs):
        text = run.text or ""
        if not text.endswith("\t") or text == "\t":
            continue
        if len(text) == 1:
            run.underline = False
            continue
        run.text = text[:-1]
        _insert_run_after(run, "\t", underline=False)


def trim_trailing_empty_paragraphs(document: _Document) -> int:
    """Хвостовые пустые абзацы перед sectPr — частая причина пустой страницы в Word."""
    body = document.element.body
    removed = 0
    for child in list(body)[::-1]:
        if child.tag == qn("w:sectPr"):
            continue
        if child.tag != qn("w:p"):
            break
        if "".join(child.itertext()).strip():
            break
        p_pr = child.find(qn("w:pPr"))
        if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
            break
        body.remove(child)
        removed += 1
    return removed


def align_page_bottom_margin_to_top(document: _Document) -> None:
    """В шаблоне распространения нижнее поле заметно больше верхнего — Word часто добирает пустой лист."""
    for section in document.sections:
        section.bottom_margin = section.top_margin


def strip_hard_page_breaks(document: _Document) -> None:
    """Убирает принудительные разрывы страницы и артефакты вёрстки Word."""
    for el in document.element.body.iter():
        if el.tag == qn("w:br"):
            if el.get(qn("w:type")) in ("page", "column"):
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
        elif el.tag == qn("w:lastRenderedPageBreak"):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)


def _header_spacer_p_pr() -> OxmlElement:
    p_pr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    p_pr.append(spacing)
    return p_pr


def _style_header_spacer(par: Paragraph) -> None:
    """Одна пустая строка между шапкой и «от:» — без табов и разрывов страницы."""
    _clear_runs(par)
    p_pr = par._p.get_or_add_pPr()
    for tag in ("w:tabs", "w:ind", "w:jc", "w:pageBreakBefore"):
        for child in list(p_pr):
            if child.tag == qn(tag):
                p_pr.remove(child)
    for child in list(p_pr):
        if child.tag == qn("w:spacing"):
            p_pr.remove(child)
    fresh = _header_spacer_p_pr().find(qn("w:spacing"))
    if fresh is not None:
        p_pr.append(copy.deepcopy(fresh))


def _clear_runs(par: Paragraph) -> None:
    for run in list(par.runs):
        run._r.getparent().remove(run._r)


def ensure_distribution_header_spacer(document: _Document) -> None:
    """Ровно одна пустая строка после шапки работодателя, перед «от:"."""
    while True:
        pars = document.paragraphs
        i_from = next(
            (i for i, p in enumerate(pars) if paragraph_text(p).startswith("от:")),
            None,
        )
        if i_from is None:
            return
        if i_from == 0:
            return
        if not paragraph_text(pars[i_from - 1]).strip():
            first_empty = i_from - 1
            while first_empty > 0 and not paragraph_text(pars[first_empty - 1]).strip():
                first_empty -= 1
            if first_empty < i_from - 1:
                remove_paragraph(pars[first_empty])
                continue
            _style_header_spacer(pars[i_from - 1])
            return
        new_p = OxmlElement("w:p")
        new_p.append(copy.deepcopy(_header_spacer_p_pr()))
        pars[i_from]._p.addprevious(new_p)
        return


def _paragraph_effectively_empty(text: str) -> bool:
    return not text.replace("\t", "").strip()


def _prune_empty_distribution_worker_lines(document: _Document) -> None:
    """Пустая вторая строка адреса (только таб) и прочие пустые строки блока работника."""
    while True:
        block = _distribution_worker_block_paragraphs(document)
        removed = False
        for par in block:
            if _paragraph_effectively_empty(paragraph_text(par)):
                remove_paragraph(par)
                removed = True
                break
        if not removed:
            return


def _remove_empty_paragraphs_before_consent_body(document: _Document) -> None:
    """Пустые абзацы между «телефон:» и заголовком / «Я,» основного текста."""
    pars = document.paragraphs
    i_phone = next(
        (i for i, p in enumerate(pars) if paragraph_text(p).lstrip().startswith("телефон:")),
        None,
    )
    if i_phone is None:
        return
    i = i_phone + 1
    while i < len(pars):
        t = paragraph_text(pars[i])
        if t.startswith("Согласие") or t.startswith("Я,"):
            break
        if _paragraph_effectively_empty(t):
            remove_paragraph(pars[i])
            pars = document.paragraphs
            continue
        i += 1


def remove_empty_body_paragraphs(document: _Document) -> int:
    """Удаляет пустые абзацы вне блока «от:» … «телефон:» (часто дают лишний лист в Word)."""
    body = document.element.body
    p_els = [c for c in body if c.tag == qn("w:p")]
    removed = 0
    in_worker = False
    for idx, child in enumerate(p_els):
        text = "".join(child.itertext())
        if text.lstrip().startswith("от:"):
            in_worker = True
        if in_worker and text.lstrip().startswith("телефон:"):
            in_worker = False
        if in_worker:
            continue
        if not _paragraph_effectively_empty(text):
            continue
        if idx + 1 < len(p_els):
            nxt = "".join(p_els[idx + 1].itertext()).lstrip()
            if nxt.startswith("от:"):
                continue
        p_pr = child.find(qn("w:pPr"))
        if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
            continue
        body.remove(child)
        removed += 1
        p_els = [c for c in body if c.tag == qn("w:p")]
    return removed


def apply_distribution_worker_block_layout(document: _Document, *, style_p_pr=None) -> None:
    """Одинаковая ширина строк: табуляция с лидером «_»; межстрочный интервал как у шапки."""
    block = _distribution_worker_block_paragraphs(document)
    if len(block) not in (7, 8):
        return
    tab_pos = _section_text_width_twips(document.sections[0])
    for par in block:
        p_pr = par._p.get_or_add_pPr()
        for tag in ("w:spacing", "w:ind", "w:tabs", "w:jc", "w:keepLines"):
            for child in list(p_pr):
                if child.tag == qn(tag):
                    p_pr.remove(child)
        _worker_line_spacing(p_pr)
        if style_p_pr is not None:
            ind = style_p_pr.find(qn("w:ind"))
            if ind is not None:
                p_pr.append(copy.deepcopy(ind))
        else:
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), "-142")
            ind.set(qn("w:firstLine"), "142")
            p_pr.append(ind)
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "left")
        p_pr.append(jc)
        tabs = OxmlElement("w:tabs")
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), "right")
        tab.set(qn("w:leader"), "underscore")
        tab.set(qn("w:pos"), str(tab_pos))
        tabs.append(tab)
        p_pr.append(tabs)
        fmt = par.paragraph_format
        fmt.space_before = None
        fmt.space_after = None
        fmt.line_spacing = Pt(10)
        fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        _ensure_trailing_tab(par)


def apply_distribution_worker_underlines(document: _Document) -> None:
    for par in document.paragraphs:
        if paragraph_text(par).strip().startswith("Я,"):
            underline_worker_values(par)


def finalize_distribution_worker_block(document: _Document) -> None:
    """8 строк под шапкой: подчёркнуты только введённые значения; линия до края — таб."""
    for par in _distribution_worker_block_paragraphs(document):
        full = paragraph_text(par).rstrip("\t")
        if full.startswith("паспорт") or full.startswith("телефон:"):
            for run in list(par.runs):
                chunk = (run.text or "").replace("\t", "")
                if chunk and (
                    "паспорт" in chunk or "телефон:" in chunk or re.search(r"[\d@.]", chunk)
                ):
                    _split_run_into_pieces(par, run, chunk)
            _ensure_trailing_tab(par)
        elif full.startswith("кем выдан"):
            for run in list(par.runs):
                chunk = (run.text or "").replace("\t", "")
                if chunk and chunk.lower().startswith("кем выдан"):
                    _split_run_into_pieces(
                        par, run, chunk + ("\t" if full.endswith("\t") else ""))
            for run in par.runs:
                if (run.text or "").lower().startswith("кем выдан"):
                    run.underline = False
            _ensure_trailing_tab(par)
        elif full.startswith("код подразделения"):
            for run in list(par.runs):
                chunk = (run.text or "").replace("\t", "")
                if chunk.lower().startswith("код подразделения"):
                    pieces = _processing_dept_line_pieces(
                        chunk + ("\t" if full.endswith("\t") else ""))
                    if pieces:
                        run.text = pieces[0][0]
                        run.underline = False
                        prev = run
                        for piece, ul in pieces[1:]:
                            if piece:
                                prev = _insert_run_after(prev, piece, underline=ul)
                    break
            _ensure_trailing_tab(par)
        elif full.startswith("зарегистрированного"):
            for run in par.runs:
                run.underline = False
        else:
            underline_worker_values(par)
        _strip_underscore_chars_except_phone(par)
        _collapse_underscores_before_tab(par)
        _clear_underscore_underlines(par)
        _detach_trailing_tab_from_runs(par)


_ARTICLE9_START_RE = re.compile(r"в\s+соответствии\s+со\s+статьей\s+9", re.I)


def flatten_hyperlinks(document: _Document) -> None:
    """Текст внутри гиперссылок Word не попадает в run.text — переносим его в обычные runs."""
    for par in iter_paragraphs(document):
        parent = par._p
        for hyperlink in list(parent.findall(qn("w:hyperlink"))):
            h_parent = hyperlink.getparent()
            if h_parent is None:
                continue
            idx = list(h_parent).index(hyperlink)
            for child in list(hyperlink):
                h_parent.insert(idx, child)
                idx += 1
            h_parent.remove(hyperlink)


def _insert_paragraph_after(par: Paragraph, text: str) -> Paragraph:
    new_p = OxmlElement("w:p")
    if par._p.pPr is not None:
        new_p.append(copy.deepcopy(par._p.pPr))
    par._p.addnext(new_p)
    new_par = Paragraph(new_p, par._parent)
    if par.runs:
        add_run_like(new_par, text, par.runs[0])
    else:
        new_par.add_run(text)
    return new_par


def ensure_article9_new_line(document: _Document) -> None:
    """Фраза «в соответствии со статьей 9» с новой строки (не в той же строке, что текст выше)."""
    for par in list(iter_paragraphs(document)):
        text = paragraph_text(par)
        match = _ARTICLE9_START_RE.search(text)
        if not match or not text[: match.start()].strip():
            continue
        tail = text[match.start() :]
        replace_span(par, match.start(), len(text), "")
        _insert_paragraph_after(par, tail)


def ensure_blank_line_before_article9(document: _Document) -> None:
    """Пустая строка между последней строкой адреса и «в соответствии со статьей 9»."""
    while True:
        pars = document.paragraphs
        inserted = False
        for i in range(1, len(pars)):
            text = paragraph_text(pars[i]).lstrip()
            if not _ARTICLE9_START_RE.match(text):
                continue
            if not paragraph_text(pars[i - 1]).strip():
                continue
            blank = _insert_paragraph_after(pars[i - 1], "")
            _style_header_spacer(blank)
            inserted = True
            break
        if not inserted:
            return


_PROCESSING_ADDR_MAX_LINES = 4


def _is_processing_passport_line(text: str) -> bool:
    return text.startswith("паспорт серии") or "{{PASSPORT_PROCESSING_LINE}}" in text


def _processing_form_lines(document: _Document) -> list[list[Paragraph]]:
    """Строки блока персональных данных (без подсказки «фамилия, имя…»)."""
    pars = document.paragraphs
    texts = [paragraph_text(p) for p in pars]
    blocks: list[list[Paragraph]] = []
    for i, text in enumerate(texts):
        if not _is_processing_passport_line(text):
            continue
        if i < 2 or not texts[i - 2].startswith("Я,"):
            continue
        if i + 4 >= len(texts):
            continue
        if not texts[i + 3].startswith("зарегистрированного"):
            continue
        block = [pars[i - 2], pars[i], pars[i + 1], pars[i + 2], pars[i + 3]]
        j = i + 4
        addr_count = 0
        while j < len(texts) and addr_count < _PROCESSING_ADDR_MAX_LINES:
            tail = texts[j].strip()
            if not tail or tail.startswith("в соответствии"):
                break
            if tail.startswith("-") or tail.startswith("действуя"):
                break
            block.append(pars[j])
            addr_count += 1
            j += 1
        if addr_count < 1:
            block.append(pars[i + 4])
        blocks.append(block)
    return blocks


def _tighten_processing_hint_spacing(document: _Document) -> None:
    """Подсказка «(фамилия…» плотно под строкой «Я,  ФИО» — как в образце (мелкий шрифт)."""
    pars = document.paragraphs
    texts = [paragraph_text(p) for p in pars]
    for i, text in enumerate(texts):
        if not text.startswith("Я,"):
            continue
        if i + 1 >= len(texts) or "фамилия, имя" not in texts[i + 1]:
            continue
        me, hint = pars[i], pars[i + 1]
        for par in (me, hint):
            p_pr = par._p.get_or_add_pPr()
            for child in list(p_pr):
                if child.tag == qn("w:spacing"):
                    p_pr.remove(child)
            _worker_line_spacing(p_pr)
            fmt = par.paragraph_format
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(0)
            fmt.line_spacing = Pt(12)
            fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        hint_fmt = hint.paragraph_format
        hint_fmt.space_before = Pt(0)
        hint_fmt.space_after = Pt(0)
        me_fmt = me.paragraph_format
        me_fmt.space_after = Pt(0)
        for run in hint.runs:
            run.font.size = Pt(8)
            if run._r.rPr is not None:
                for sz in run._r.rPr.findall(qn("w:szCs")):
                    sz.set(qn("w:val"), "16")
                for sz in run._r.rPr.findall(qn("w:sz")):
                    sz.set(qn("w:val"), "16")


def _prune_empty_processing_address_lines(document: _Document) -> None:
    """Убирает пустые строки-заглушки адреса (только таб / плейсхолдер без текста)."""
    pars = document.paragraphs
    i = 0
    while i < len(pars):
        if not paragraph_text(pars[i]).startswith("зарегистрированного"):
            i += 1
            continue
        while i + 1 < len(pars):
            nxt = paragraph_text(pars[i + 1])
            if nxt.strip().startswith("в соответствии"):
                break
            if nxt.strip():
                i += 1
                continue
            remove_paragraph(pars[i + 1])
            pars = document.paragraphs
        i += 1


def apply_processing_worker_block_layout(document: _Document) -> None:
    """7 строк персональных данных: линия до правого поля — табуляция с лидером «_»."""
    blocks = _processing_form_lines(document)
    if not blocks:
        return
    tab_pos = _section_text_width_twips(document.sections[0])
    style_p_pr = blocks[0][0]._p.pPr if blocks[0][0]._p.pPr is not None else None
    for block in blocks:
        for row_idx, par in enumerate(block):
            passport_row = row_idx > 0
            line_pt = PROCESSING_PASSPORT_LINE_PT if passport_row else 12.0
            line_twips = PROCESSING_PASSPORT_LINE_TWIPS if passport_row else "200"
            p_pr = par._p.get_or_add_pPr()
            for tag in ("w:spacing", "w:ind", "w:tabs", "w:jc", "w:keepLines"):
                for child in list(p_pr):
                    if child.tag == qn(tag):
                        p_pr.remove(child)
            _worker_line_spacing(p_pr, line_twips=line_twips)
            if style_p_pr is not None:
                ind = style_p_pr.find(qn("w:ind"))
                if ind is not None:
                    p_pr.append(copy.deepcopy(ind))
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "left")
            p_pr.append(jc)
            tabs = OxmlElement("w:tabs")
            tab = OxmlElement("w:tab")
            tab.set(qn("w:val"), "right")
            tab.set(qn("w:leader"), "underscore")
            tab.set(qn("w:pos"), str(tab_pos))
            tabs.append(tab)
            p_pr.append(tabs)
            fmt = par.paragraph_format
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(0)
            fmt.line_spacing = Pt(line_pt)
            fmt.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            _ensure_trailing_tab(par)


def _processing_dept_line_pieces(text: str) -> list[tuple[str, bool]] | None:
    plain = text.replace("\t", "")
    mobj = re.match(r"^(код подразделения:\s*)(.+?)\s*$", plain, re.I)
    if not mobj:
        return None
    value = mobj.group(2).strip()
    tab = "\t" if text.endswith("\t") else ""
    if not value:
        pieces: list[tuple[str, bool]] = [(mobj.group(1), False)]
        if tab:
            pieces.append(("\t", False))
        return pieces
    return [
        (mobj.group(1), False),
        (value, True),
        *((("\t", False),) if tab else ()),
    ]


def _processing_issuer_line_pieces(text: str) -> list[tuple[str, bool]] | None:
    plain = text.replace("\t", "")
    mobj = re.match(r"^(кем выдан:\s*)(.+?)(_*)\s*$", plain, re.I | re.S)
    if not mobj:
        return None
    value = mobj.group(2).rstrip("_").strip()
    if not value or not _has_letter_or_digit(value):
        return None
    tab = "\t" if text.endswith("\t") else ""
    return [
        (mobj.group(1), False),
        (value, True),
        (mobj.group(3).rstrip("\t"), False),
        *((("\t", False),) if tab else ()),
    ]


def finalize_processing_worker_block(document: _Document) -> None:
    """Блок персональных данных: одна строка — одна линия до края, подчёркнуты только значения."""
    _prune_empty_processing_address_lines(document)
    for block in _processing_form_lines(document):
        for par in block:
            full = paragraph_text(par).rstrip("\t")
            if full.startswith("Я,"):
                underline_me_paragraph(par)
            elif full.startswith("паспорт серии") or full.startswith("кем выдан"):
                for run in list(par.runs):
                    chunk = (run.text or "").replace("\t", "")
                    if chunk and (
                        "паспорт" in chunk
                        or chunk.lower().startswith("кем выдан")
                        or re.search(r"[\d]", chunk)
                    ):
                        _split_run_into_pieces(par, run, chunk)
                _ensure_trailing_tab(par)
            elif full.startswith("код подразделения"):
                for run in list(par.runs):
                    chunk = (run.text or "").replace("\t", "")
                    if chunk.lower().startswith("код подразделения"):
                        pieces = _processing_dept_line_pieces(chunk + ("\t" if full.endswith("\t") else ""))
                        if pieces:
                            run.text = pieces[0][0]
                            run.underline = pieces[0][1]
                            prev = run
                            for piece, ul in pieces[1:]:
                                if piece:
                                    prev = _insert_run_after(prev, piece, underline=ul)
                        break
                _ensure_trailing_tab(par)
            elif full.startswith("зарегистрированного"):
                for run in par.runs:
                    run.underline = False
            else:
                underline_worker_values(par)
            _strip_underscore_chars_except_phone(par)
            _collapse_underscores_before_tab(par)
            _clear_underscore_underlines(par)
            _detach_trailing_tab_from_runs(par)


def _copy_paragraph_ppr(src: Paragraph, dst: Paragraph) -> None:
    src_ppr = src._p.pPr
    if src_ppr is None:
        return
    dst_ppr = dst._p.get_or_add_pPr()
    for child in list(dst_ppr):
        dst_ppr.remove(child)
    for child in src_ppr:
        dst_ppr.append(copy.deepcopy(child))


def _parse_processing_sign_fields(text: str) -> tuple[str, str] | None:
    year_m = re.search(r"_+(\d{4})\s*г\.", text)
    if not year_m:
        return None
    name_m = None
    for m in re.finditer(r"_____([^_\t]+?)_____", text):
        chunk = m.group(1).strip()
        if re.search(r"[А-Яа-яЁёA-Za-z]", chunk):
            name_m = m
    if not name_m:
        return None
    return year_m.group(1), name_m.group(1).strip()


def _processing_sign_line_paragraphs(document: _Document) -> list[Paragraph]:
    out: list[Paragraph] = []
    for par in document.paragraphs:
        text = paragraph_text(par)
        if text.startswith("«") and " г." in text and "_____" in text:
            out.append(par)
    return out


def _processing_sign_caption_paragraphs(document: _Document) -> list[Paragraph]:
    out: list[Paragraph] = []
    for par in document.paragraphs:
        text = paragraph_text(par)
        if "(подпись)" in text and "расшифровка подписи" in text:
            out.append(par)
    return out


def _remove_page_break_before(par: Paragraph) -> None:
    p_pr = par._p.pPr
    if p_pr is None:
        return
    for child in list(p_pr):
        if child.tag == qn("w:pageBreakBefore"):
            p_pr.remove(child)


def _paragraph_has_trailing_page_break(par: Paragraph) -> bool:
    for run in par.runs:
        for br in run._r.findall(qn("w:br")):
            if br.get(qn("w:type")) == "page":
                return True
    return False


def _append_page_break(par: Paragraph) -> None:
    if _paragraph_has_trailing_page_break(par):
        return
    if par.runs:
        par.runs[-1].add_break(WD_BREAK.PAGE)
    else:
        par.add_run().add_break(WD_BREAK.PAGE)


def ensure_processing_page_break_between_consents(document: _Document) -> None:
    """Разрыв после блока подписи первого согласия — шапка второго не наезжает на первый лист."""
    for par in document.paragraphs:
        if paragraph_text(par).strip() == "СОГЛАСИЕ":
            _remove_page_break_before(par)

    captions = _processing_sign_caption_paragraphs(document)
    if len(captions) < 2:
        return
    _append_page_break(captions[0])


def _clone_paragraph_runs(canon: Paragraph, dst: Paragraph,
                          *, map_run_text: Callable[[str], str] | None = None) -> None:
    """Копирует оформление абзаца и все runs (табы, шрифт) — как в образце."""
    _copy_paragraph_ppr(canon, dst)
    _clear_runs(dst)
    for run in canon.runs:
        text = map_run_text(run.text or "") if map_run_text else (run.text or "")
        add_run_like(dst, text, run)


def align_duplicate_processing_signatures(document: _Document) -> None:
    """Второе согласие: строка даты/подписи и подписи — по образцу первого (первое не трогаем)."""
    sign_pars = _processing_sign_line_paragraphs(document)
    if len(sign_pars) < 2:
        return
    canon = sign_pars[0]
    canon_text = paragraph_text(canon)
    canon_fields = _parse_processing_sign_fields(canon_text)
    if canon_fields is None:
        return
    canon_year, canon_name = canon_fields

    def map_sign_run(text: str, *, year: str, name: str) -> str:
        if canon_name and canon_name in text:
            text = text.replace(canon_name, name, 1)
        if canon_year and canon_year in text and canon_year != year:
            text = text.replace(canon_year, year, 1)
        return text

    for par in sign_pars[1:]:
        fields = _parse_processing_sign_fields(paragraph_text(par)) or canon_fields
        year, name = fields

        def run_map(t: str, y=year, n=name) -> str:
            return map_sign_run(t, year=y, name=n)

        _clone_paragraph_runs(canon, par, map_run_text=run_map)

    captions = _processing_sign_caption_paragraphs(document)
    if len(captions) < 2:
        return
    for par in captions[1:]:
        _clone_paragraph_runs(captions[0], par)


def underline_processing_sign_name(document: _Document) -> None:
    """Расшифровка подписи (фамилия) — с подчёркиванием."""
    for par in iter_paragraphs(document):
        text = paragraph_text(par)
        if not (text.startswith("«") and " г." in text):
            continue
        target: Run | None = None
        for run in reversed(par.runs):
            raw = (run.text or "").replace("\t", "")
            if re.search(r"[А-Яа-яЁё]{2,}", raw):
                target = run
                break
        if target is None:
            continue
        raw = target.text or ""
        compact = raw.replace("\t", "")
        mobj = re.match(r"^(_*)([\sА-Яа-яЁёA-Za-z.\-]+)(_*)$", compact)
        if not mobj or not re.search(r"[А-Яа-яЁё]{2,}", mobj.group(2)):
            continue
        tab_suffix = "\t" if raw.endswith("\t") else ""
        target.text = mobj.group(1)
        target.underline = False
        val_run = _insert_run_after(target, mobj.group(2), underline=True)
        pad = mobj.group(3) + tab_suffix
        if pad:
            _insert_run_after(val_run, pad, underline=False)


def _set_run_times_new_roman(run: Run, *, size_pt: float = 12, bold: bool | None = None) -> None:
    font_name = "Times New Roman"
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for key in ("ascii", "hAnsi", "cs", "eastAsia"):
        r_fonts.set(qn(f"w:{key}"), font_name)


def _header_text_lines(text: str) -> list[str]:
    return [line.strip() for line in text.replace("\r", "").split("\n") if line.strip()]


def _format_processing_header_cell(
    cell,
    *,
    size_pt: float,
    bold: bool,
    allow_multiline: bool,
) -> None:
    chunks: list[str] = []
    for par in cell.paragraphs:
        chunks.extend(_header_text_lines(paragraph_text(par)))
    if not chunks:
        return
    lines = chunks if allow_multiline else [chunks[0]]
    par = cell.paragraphs[0]
    tc = cell._tc
    for p_el in list(tc.findall(qn("w:p")))[1:]:
        tc.remove(p_el)
    _clear_runs(par)
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = par.add_run(lines[0])
    _set_run_times_new_roman(run, size_pt=size_pt, bold=bold)
    for line in lines[1:]:
        run.add_break(WD_BREAK.LINE)
        run = par.add_run(line)
        _set_run_times_new_roman(run, size_pt=size_pt, bold=bold)


def format_processing_header_tables(document: _Document, org_kind: str) -> None:
    """Шапка согласия на обработку: по центру, Times New Roman; у ООО работодатель 11 пт жирный."""
    from .employers import ORG_KIND_IP, ORG_KIND_OOO

    for table in document.tables:
        if len(table.rows) != 2 or len(table.columns) != 1:
            continue
        if org_kind == ORG_KIND_OOO:
            _format_processing_header_cell(
                table.rows[0].cells[0], size_pt=11, bold=True, allow_multiline=False,
            )
        elif org_kind == ORG_KIND_IP:
            _format_processing_header_cell(
                table.rows[0].cells[0], size_pt=12, bold=False, allow_multiline=True,
            )
        else:
            _format_processing_header_cell(
                table.rows[0].cells[0], size_pt=12, bold=False, allow_multiline=False,
            )
        _format_processing_header_cell(
            table.rows[1].cells[0], size_pt=12, bold=False, allow_multiline=False,
        )


def finalize_processing_consent(
    document: _Document,
    *,
    employer_org_kind: str = "",
) -> None:
    _tighten_processing_hint_spacing(document)
    apply_processing_worker_block_layout(document)
    finalize_processing_worker_block(document)
    ensure_blank_line_before_article9(document)
    align_duplicate_processing_signatures(document)
    ensure_processing_page_break_between_consents(document)
    underline_processing_sign_name(document)
    format_processing_header_tables(document, employer_org_kind)


def clear_font_color(document: _Document, rgb: str = "FF0000") -> int:
    """Убирает заданный цвет текста (в шаблонах красным помечены изменяемые поля)."""
    count = 0
    for par in iter_paragraphs(document):
        for run in par.runs:
            color = run.font.color
            if color is not None and color.rgb is not None and str(color.rgb).upper() == rgb:
                color.rgb = None
                count += 1
    return count


def render_template(template_path: str, values: Mapping[str, str], output_path: str,
                    *, clear_red: bool = False) -> set[str]:
    document = docx.Document(template_path)
    path_key = template_path.replace("\\", "/")
    is_processing = "consent_processing" in path_key
    missing = fill_placeholders(document, values)
    if is_processing:
        ensure_article9_new_line(document)
        finalize_processing_consent(
            document,
            employer_org_kind=values.get("PROCESSING_EMPLOYER_ORG_KIND", ""),
        )
    if clear_red:
        clear_font_color(document, "FF0000")
    if "labor_contract" in path_key:
        from .labor_requisites_format import format_labor_requisites_section

        format_labor_requisites_section(
            document,
            org_kind=values.get("LABOR_ORG_KIND", ""),
            sign_role=values.get("EMPLOYER_SIGN_ROLE", ""),
            employer_address_line=values.get("EMPLOYER_ADDRESS_LINE", ""),
            worker_address_line=values.get("WORKER_ADDRESS_LINE", ""),
            employer_kpp_line=values.get("EMPLOYER_KPP_LINE"),
            employer_ogrn_line=values.get("EMPLOYER_OGRN_LINE"),
        )
    if "consent_distribution" in path_key:
        apply_distribution_worker_block_layout(document)
        finalize_distribution_worker_block(document)
        apply_distribution_worker_underlines(document)
        _prune_empty_distribution_worker_lines(document)
        _remove_empty_paragraphs_before_consent_body(document)
        strip_hard_page_breaks(document)
        remove_empty_body_paragraphs(document)
        ensure_distribution_header_spacer(document)
        trim_trailing_empty_paragraphs(document)
        align_page_bottom_margin_to_top(document)
    document.save(output_path)
    return missing
