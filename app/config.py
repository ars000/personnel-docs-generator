"""Пути и пользовательские настройки.

Все данные приложения (работодатели, настройки) лежат в папке пользователя
``%APPDATA%\\PersonnelDocs`` - вне проекта, чтобы они не попали в git/архивы.
Данные работников приложение на диск не сохраняет.
"""

from __future__ import annotations

import json
import os
import sys
from dataclasses import asdict, dataclass
from pathlib import Path

APP_NAME = "PersonnelDocs"
LEGACY_APP_NAME = "AgreementDocs"


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def bundle_dir() -> Path:
    """Папка с ресурсами, упакованными в .exe (или корень проекта при запуске из исходников)."""
    if is_frozen():
        return Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
    return Path(__file__).resolve().parent.parent


def exe_dir() -> Path:
    if is_frozen():
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent.parent


def templates_dir() -> Path:
    """Шаблоны. Папка ``templates_ready`` рядом с .exe имеет приоритет (можно править шаблоны)."""
    external = exe_dir() / "templates_ready"
    if external.is_dir():
        return external
    return bundle_dir() / "templates_ready"


def _migrate_legacy_data_dir(base: Path, path: Path) -> None:
    legacy = base / LEGACY_APP_NAME
    if path.exists() or not legacy.is_dir():
        return
    try:
        legacy.rename(path)
    except OSError:
        path.mkdir(parents=True, exist_ok=True)
        for item in legacy.iterdir():
            dest = path / item.name
            if dest.exists():
                continue
            item.replace(dest)


def data_dir() -> Path:
    base = Path(os.environ.get("APPDATA") or str(Path.home()))
    path = base / APP_NAME
    _migrate_legacy_data_dir(base, path)
    path.mkdir(parents=True, exist_ok=True)
    return path


def default_output_dir() -> Path:
    documents = Path.home() / "Documents"
    return (documents if documents.exists() else Path.home()) / "Согласия"


@dataclass
class Settings:
    output_dir: str = ""
    use_current_year: bool = True
    overwrite: bool = False
    group_by_employer_and_date: bool = True
    last_employer_id: str = ""
    last_csv_dir: str = ""
    doc_processing: bool = True
    doc_distribution: bool = True
    doc_labor: bool = False
    last_workplace: str = ""

    @classmethod
    def load(cls) -> "Settings":
        path = data_dir() / "settings.json"
        settings = cls()
        if path.exists():
            try:
                raw = json.loads(path.read_text(encoding="utf-8"))
                for key, value in raw.items():
                    if hasattr(settings, key):
                        setattr(settings, key, value)
            except (OSError, ValueError):
                pass
        if not settings.output_dir:
            settings.output_dir = str(default_output_dir())
        return settings

    def save(self) -> None:
        path = data_dir() / "settings.json"
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(asdict(self), ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(path)
