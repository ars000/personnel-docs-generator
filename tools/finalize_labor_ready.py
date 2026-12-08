"""Переприменить плейсхолдеры к templates_ready/labor_contract.docx без пересборки из исходника."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import docx

from app.labor_requisites_format import format_labor_requisites_section
from tools.labor_template import finalize_labor_ready_template, patch_labor_ready_layout

OUT = ROOT / "templates_ready" / "labor_contract.docx"


def main() -> None:
    if not OUT.exists():
        raise SystemExit(f"Нет файла {OUT}")
    doc = docx.Document(OUT)
    patch_labor_ready_layout(doc)
    n = finalize_labor_ready_template(doc)
    format_labor_requisites_section(doc)
    doc.save(OUT)
    print(f"Обновлён {OUT}, правок: {n}")


if __name__ == "__main__":
    main()