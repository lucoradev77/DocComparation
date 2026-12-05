"""Motore di confronto per fogli Excel (.xlsx) con evidenziazioni e commenti nelle celle."""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

from ..diff_utils import make_default_output_path
from ..models import CompareOptions, DiffItem, DiffKind, DiffResult, OutputMode

_FILL_INSERT = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
_FILL_REPLACE = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
_FILL_DELETE = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")


def _cell_str(val) -> str:
    if val is None:
        return ""
    return str(val)


def compare_xlsx(source_path: str | Path, modified_path: str | Path, options: Optional[CompareOptions] = None) -> DiffResult:
    """Confronta due file .xlsx foglio per foglio e cella per cella."""
    opts = options or CompareOptions()
    src = Path(source_path)
    mod = Path(modified_path)

    wb_src = openpyxl.load_workbook(str(src), data_only=False)
    wb_mod = openpyxl.load_workbook(str(mod), data_only=False)

    items: list[DiffItem] = []
    idx = 1

    all_sheets = list(dict.fromkeys(wb_src.sheetnames + wb_mod.sheetnames))
    for sheet_name in all_sheets:
        in_src = sheet_name in wb_src.sheetnames
        in_mod = sheet_name in wb_mod.sheetnames

        if in_src and not in_mod:
            items.append(
                DiffItem(
                    index=idx,
                    kind=DiffKind.DELETE,
                    location=f"Foglio '{sheet_name}'",
                    old_text=f"Intero foglio '{sheet_name}' rimosso",
                    new_text="",
                )
            )
            idx += 1
            continue

        if in_mod and not in_src:
            items.append(
                DiffItem(
                    index=idx,
                    kind=DiffKind.INSERT,
                    location=f"Foglio '{sheet_name}'",
                    old_text="",
                    new_text=f"Nuovo foglio '{sheet_name}' aggiunto",
                )
            )
            idx += 1
            continue

        ws_src = wb_src[sheet_name]
        ws_mod = wb_mod[sheet_name]
        max_r = max(ws_src.max_row or 0, ws_mod.max_row or 0)
        max_c = max(ws_src.max_column or 0, ws_mod.max_column or 0)

        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                v_src = _cell_str(ws_src.cell(row=r, column=c).value)
                v_mod = _cell_str(ws_mod.cell(row=r, column=c).value)
                if v_src == v_mod:
                    continue
                if opts.ignore_whitespace and " ".join(v_src.split()) == " ".join(v_mod.split()):
                    continue
                coord = ws_mod.cell(row=r, column=c).coordinate
                loc = f"{sheet_name}!{coord}"
                if not v_src and v_mod:
                    kind = DiffKind.INSERT
                elif v_src and not v_mod:
                    kind = DiffKind.DELETE
                else:
                    kind = DiffKind.REPLACE
                items.append(
                    DiffItem(
                        index=idx,
                        kind=kind,
                        location=loc,
                        old_text=v_src,
                        new_text=v_mod,
                    )
                )
                idx += 1

    wb_src.close()
    wb_mod.close()
    summary = f"Rilevate {len(items)} variazioni tra '{src.name}' e '{mod.name}'."
    return DiffResult(source_path=src, modified_path=mod, file_type="xlsx", items=items, summary=summary)


def apply_xlsx_revisions(
    diff_result: DiffResult,
    output_path: Optional[str | Path] = None,
    options: Optional[CompareOptions] = None,
    custom_comments_by_location: Optional[dict[str, str]] = None,
) -> Path:
    """
    Evidenzia le celle modificate/aggiunte/eliminate e inserisce Commenti Excel reali
    con il valore precedente e le eventuali note dell'utente.
    """
    opts = options or CompareOptions()
    mod = diff_result.modified_path

    if opts.output_mode == OutputMode.MODIFY_SECOND:
        target = mod
        if opts.backup_second_file:
            shutil.copy2(mod, mod.with_suffix(mod.suffix + ".bak"))
    else:
        target = Path(output_path) if output_path else make_default_output_path(mod, "_confronto", ".xlsx")

    wb = openpyxl.load_workbook(str(mod))
    author = opts.author or "DocComparator"
    custom_map = custom_comments_by_location or {}

    for item in diff_result.change_items:
        if "!" not in item.location:
            continue
        sheet_name, coord = item.location.split("!", 1)
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        cell = ws[coord]

        if item.kind == DiffKind.INSERT:
            cell.fill = _FILL_INSERT
            comment_lines = [f"Cella aggiunta: '{item.new_text}'"]
        elif item.kind == DiffKind.DELETE:
            cell.fill = _FILL_DELETE
            comment_lines = [f"Valore rimosso (precedente): '{item.old_text}'"]
        else:
            cell.fill = _FILL_REPLACE
            comment_lines = [f"Precedente: '{item.old_text}'", f"Nuovo: '{item.new_text}'"]

        user_note = item.custom_comment.strip() or custom_map.get(item.location, "").strip()
        if user_note:
            comment_lines.append(f"Nota: {user_note}")

        if opts.add_auto_comments or user_note:
            cell.comment = Comment("\n".join(comment_lines), author)

    if opts.global_comment.strip() and wb.sheetnames:
        ws0 = wb[wb.sheetnames[0]]
        existing = ws0["A1"].comment.text + "\n\n" if ws0["A1"].comment else ""
        ws0["A1"].comment = Comment(existing + opts.global_comment.strip(), author)

    target.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(target))
    wb.close()
    return target
