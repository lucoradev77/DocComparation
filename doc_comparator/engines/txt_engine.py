"""Motore di confronto per file di testo (.txt, .md, .csv, .log, ecc.)."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from ..diff_utils import diff_sequences
from ..models import CompareOptions, DiffItem, DiffKind, DiffResult


def _read_text_auto(path: Path) -> list[str]:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return path.read_text(encoding=enc).splitlines()
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="replace").splitlines()


def compare_txt(source_path: str | Path, modified_path: str | Path, options: Optional[CompareOptions] = None) -> DiffResult:
    """Confronta due file di testo riga per riga."""
    opts = options or CompareOptions()
    src = Path(source_path)
    mod = Path(modified_path)

    src_lines = _read_text_auto(src)
    mod_lines = _read_text_auto(mod)

    items: list[DiffItem] = []
    idx = 1

    for tag, i1, i2, j1, j2 in diff_sequences(src_lines, mod_lines):
        if tag == "equal":
            continue
        elif tag == "replace":
            pair_count = min(i2 - i1, j2 - j1)
            for k in range(pair_count):
                old_l = src_lines[i1 + k]
                new_l = mod_lines[j1 + k]
                if opts.ignore_whitespace and " ".join(old_l.split()) == " ".join(new_l.split()):
                    continue
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.REPLACE,
                        location=f"Riga {j1 + k + 1}",
                        old_text=old_l,
                        new_text=new_l,
                    )
                )
                idx += 1
            for k in range(pair_count, i2 - i1):
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.DELETE,
                        location=f"Riga origine {i1 + k + 1}",
                        old_text=src_lines[i1 + k],
                        new_text="",
                    )
                )
                idx += 1
            for k in range(pair_count, j2 - j1):
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.INSERT,
                        location=f"Riga {j1 + k + 1}",
                        old_text="",
                        new_text=mod_lines[j1 + k],
                    )
                )
                idx += 1
        elif tag == "delete":
            for k in range(i1, i2):
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.DELETE,
                        location=f"Riga origine {k + 1}",
                        old_text=src_lines[k],
                        new_text="",
                    )
                )
                idx += 1
        elif tag == "insert":
            for k in range(j1, j2):
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.INSERT,
                        location=f"Riga {k + 1}",
                        old_text="",
                        new_text=mod_lines[k],
                    )
                )
                idx += 1

    summary = f"Rilevate {len(items)} variazioni tra '{src.name}' e '{mod.name}'."
    return DiffResult(source_path=src, modified_path=mod, file_type="txt", items=items, summary=summary)
