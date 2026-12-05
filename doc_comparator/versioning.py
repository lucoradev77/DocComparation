"""Gestione snapshot locali e rilevamento versioni precedenti per modalità file singolo."""

from __future__ import annotations

import shutil
from datetime import datetime
from pathlib import Path
from typing import Optional

HISTORY_DIR_NAME = ".doccomparator_history"


def _history_folder_for(file_path: Path) -> Path:
    return file_path.parent / HISTORY_DIR_NAME / file_path.name


def save_snapshot(file_path: str | Path) -> Path:
    """Salva una copia snapshot locale del file prima di eventuali modifiche."""
    src = Path(file_path)
    hist_dir = _history_folder_for(src)
    hist_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    snap = hist_dir / f"{src.stem}_{ts}{src.suffix}"
    shutil.copy2(src, snap)
    return snap


def find_previous_version(file_path: str | Path) -> Optional[Path]:
    """
    Cerca una versione precedente locale del file:
    1. File .bak adiacente (es. documento.docx.bak)
    2. Snapshot più recente in .doccomparator_history/<nomefile>/
    """
    p = Path(file_path)
    bak = p.with_suffix(p.suffix + ".bak")
    if bak.is_file():
        return bak

    hist_dir = _history_folder_for(p)
    if hist_dir.is_dir():
        candidates = sorted(
            (f for f in hist_dir.iterdir() if f.is_file() and f.suffix.lower() == p.suffix.lower()),
            key=lambda f: f.stat().st_mtime,
            reverse=True,
        )
        if candidates:
            return candidates[0]

    return None
