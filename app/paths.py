"""Path helpers compatible with both source runs and PyInstaller frozen .exe bundles."""
from __future__ import annotations

import sys
from pathlib import Path


def app_base_dir() -> Path:
    """Return directory containing the executable (frozen) or project root (source)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resource_path(relative_path: str) -> Path:
    """Resolve bundled read-only assets (works both in dev and PyInstaller _MEIPASS)."""
    if hasattr(sys, "_MEIPASS"):
        base = Path(getattr(sys, "_MEIPASS"))
    else:
        base = Path(__file__).resolve().parent.parent
    return base / relative_path


def data_dir() -> Path:
    """Return writable data directory placed next to the app/executable."""
    d = app_base_dir() / "data"
    d.mkdir(parents=True, exist_ok=True)
    return d


def default_db_path() -> Path:
    return data_dir() / "contracts.db"


def template_xlsx_path() -> Path:
    return resource_path("assets/template.xlsx")
