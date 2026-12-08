"""Достать templates_ready\\*.docx из собранного dist\\AgreementDocs.exe (если нет локальной папки)."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
EXE = ROOT / "dist" / "AgreementDocs.exe"
OUT = ROOT / "templates_ready"
NAMES = ("consent_processing.docx", "consent_distribution.docx", "labor_contract.docx")


def main() -> int:
    if not EXE.is_file():
        print(f"Нет файла: {EXE}", file=sys.stderr)
        return 1
    from PyInstaller.archive.readers import CArchiveReader

    arch = CArchiveReader(EXE)
    OUT.mkdir(exist_ok=True)
    for name in NAMES:
        key = f"templates_ready\\{name}"
        if key not in arch.toc:
            print(f"В exe нет {key}", file=sys.stderr)
            return 1
        (OUT / name).write_bytes(arch.extract(key))
        print(f"  OK {name}")
    print(f"Готово: {OUT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())