"""Motore di confronto per file PDF (.pdf) con esportazione PDF annotato."""

from __future__ import annotations

import shutil
from pathlib import Path
from typing import Optional

import pymupdf as fitz

from ..diff_utils import diff_sequences, make_default_output_path
from ..models import CompareOptions, DiffItem, DiffKind, DiffResult, OutputMode


def _extract_pdf_pages(path: Path) -> list[list[str]]:
    pages: list[list[str]] = []
    with fitz.open(str(path)) as doc:
        for page in doc:
            lines = [line.strip() for line in page.get_text("text").splitlines() if line.strip()]
            pages.append(lines)
    return pages


def compare_pdf(source_path: str | Path, modified_path: str | Path, options: Optional[CompareOptions] = None) -> DiffResult:
    """Confronta due PDF pagina per pagina e riga per riga."""
    opts = options or CompareOptions()
    src = Path(source_path)
    mod = Path(modified_path)

    src_pages = _extract_pdf_pages(src)
    mod_pages = _extract_pdf_pages(mod)

    items: list[DiffItem] = []
    idx = 1
    max_pages = max(len(src_pages), len(mod_pages))

    for p_idx in range(max_pages):
        src_lines = src_pages[p_idx] if p_idx < len(src_pages) else []
        mod_lines = mod_pages[p_idx] if p_idx < len(mod_pages) else []
        page_label = f"Pagina {p_idx + 1}"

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
                            location=f"{page_label}, riga {j1 + k + 1}",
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
                            location=f"{page_label} (origine)",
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
                            location=f"{page_label}, riga {j1 + k + 1}",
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
                            location=f"{page_label} (origine)",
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
                            location=f"{page_label}, riga {k + 1}",
                            old_text="",
                            new_text=mod_lines[k],
                        )
                    )
                    idx += 1

    summary = f"Rilevate {len(items)} variazioni su {max_pages} pagine tra '{src.name}' e '{mod.name}'."
    return DiffResult(source_path=src, modified_path=mod, file_type="pdf", items=items, summary=summary)


def _parse_page_number(location: str) -> int:
    """Estrae l'indice 0-based della pagina da 'Pagina N...'."""
    for part in location.split():
        cleaned = part.strip(",:")
        if cleaned.isdigit():
            return max(0, int(cleaned) - 1)
    return 0


def export_annotated_pdf(
    diff_result: DiffResult,
    output_path: Optional[str | Path] = None,
    options: Optional[CompareOptions] = None,
    custom_comments_by_location: Optional[dict[str, str]] = None,
) -> Path:
    """
    Crea un PDF annotato (3° file o modifica del 2°) con evidenziazioni e commenti
    PDF sulle righe aggiunte/modificate/eliminate.
    """
    opts = options or CompareOptions()
    mod = diff_result.modified_path

    if opts.output_mode == OutputMode.MODIFY_SECOND:
        target = mod
        if opts.backup_second_file:
            shutil.copy2(mod, mod.with_suffix(mod.suffix + ".bak"))
    else:
        target = Path(output_path) if output_path else make_default_output_path(mod, "_confronto", ".pdf")

    custom_map = custom_comments_by_location or {}
    author = opts.author or "DocComparator"

    with fitz.open(str(mod)) as doc:
        deleted_y_offset: dict[int, float] = {}
        for item in diff_result.change_items:
            p_idx = _parse_page_number(item.location)
            if p_idx >= len(doc):
                p_idx = max(0, len(doc) - 1)
            page = doc[p_idx]

            user_note = item.custom_comment.strip() or custom_map.get(item.location, "").strip()
            if item.kind in (DiffKind.INSERT, DiffKind.REPLACE) and item.new_text:
                rects = page.search_for(item.new_text[:120])
                note_lines = []
                if item.kind == DiffKind.REPLACE:
                    note_lines.append(f"Modificato. Precedente:\n{item.old_text}")
                else:
                    note_lines.append("Testo aggiunto.")
                if user_note:
                    note_lines.append(user_note)
                note_text = "\n\n".join(note_lines)

                if rects:
                    annot = page.add_highlight_annot(rects[0])
                    color = (1.0, 0.85, 0.2) if item.kind == DiffKind.REPLACE else (0.55, 0.92, 0.55)
                    annot.set_colors(stroke=color)
                    annot.set_info(title=author, content=note_text)
                    annot.update()
                else:
                    y = deleted_y_offset.get(p_idx, 36.0)
                    deleted_y_offset[p_idx] = y + 24.0
                    ta = page.add_text_annot(fitz.Point(page.rect.width - 42, min(y, page.rect.height - 40)), note_text)
                    ta.set_info(title=author)
                    ta.update()

            elif item.kind == DiffKind.DELETE and item.old_text:
                y = deleted_y_offset.get(p_idx, 36.0)
                deleted_y_offset[p_idx] = y + 24.0
                note_lines = [f"Testo rimosso:\n{item.old_text}"]
                if user_note:
                    note_lines.append(user_note)
                ta = page.add_text_annot(
                    fitz.Point(page.rect.width - 42, min(y, page.rect.height - 40)),
                    "\n\n".join(note_lines),
                )
                ta.set_colors(stroke=(0.9, 0.25, 0.25))
                ta.set_info(title=author)
                ta.update()

        if opts.global_comment.strip() and len(doc) > 0:
            ta = doc[0].add_text_annot(fitz.Point(24, 24), opts.global_comment.strip())
            ta.set_info(title=author)
            ta.update()

        target.parent.mkdir(parents=True, exist_ok=True)
        # Se si salva sullo stesso file di input in PyMuPDF, serve incremental=False su file temporaneo
        if target.resolve() == mod.resolve():
            tmp = target.with_suffix(".tmp.pdf")
            doc.save(str(tmp))
            tmp.replace(target)
        else:
            doc.save(str(target))

    return target
