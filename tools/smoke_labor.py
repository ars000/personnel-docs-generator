"""Smoke: генерация трудового договора (только вымышленные реквизиты)."""
from __future__ import annotations

import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from app.csv_loader import Worker
from app.doc_kinds import DOC_KIND_BY_ID
from app.employers import Employer
from app.generator import generate

# Вымышленные данные для локальной проверки сборки. Не использовать реальные ПДн в репозитории.
_DEMO_EMPLOYER = Employer(
    org_kind="ooo",
    name_short="ООО «ДЕМО СТРОЙ»",
    inn="7707083893",
    ogrn="1234567890123",
    address="123456, г. Москва, ул. Примерная, д. 1",
    kpp="770701001",
    director_fio="Петров Петр Петрович",
    settlement_account="40702810000000000001",
    bik="044525225",
    corr_account="30101810000000000225",
    bank='ПАО "Банк Пример" г. Москва',
    contract_city="г. Примерск",
)
_DEMO_WORKER = Worker(
    row_no=2,
    surname="Сидоров",
    name="Сидор",
    patronymic="Сидорович",
    series="45 12",
    number="401234567",
    issue_date="15.03.2019",
    issued_by="УМВД России по г. Пример",
    address="123456, г. Москва, ул. Тестовая, д. 5",
    citizenship="Республики Примерия",
    labor_patent_line="15 № 1234567890 выданный УВМ г. Пример 01.01.2026 года.",
    snils="123-456-789 01",
    worker_inn="123456789012",
    job_title="бетонщик",
)
_DEMO_WORKPLACE = (
    "«Строительство учебного объекта на территории г. Примерск, ул. Примерная. "
    "Корпус 1»."
)


def main() -> None:
    out = Path(tempfile.mkdtemp())
    report = generate(
        [_DEMO_WORKER],
        _DEMO_EMPLOYER,
        output_dir=out,
        group=False,
        doc_kinds=[DOC_KIND_BY_ID["labor"]],
        workplace=_DEMO_WORKPLACE,
    )
    r = report.results[0]
    print("ok=", r.ok, "err=", r.error)
    if r.files:
        import docx

        from app.docx_engine import iter_paragraphs, paragraph_text

        text = " ".join(paragraph_text(p) for p in iter_paragraphs(docx.Document(r.files[0])))
        for needle in ("{{", "действующего на основании", "бетонщик"):
            print(needle, "->", needle in text)


if __name__ == "__main__":
    main()