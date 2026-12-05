"""Motore di confronto per file Word (.docx) con Revisioni (Track Changes) e Commenti."""

from __future__ import annotations

import copy
import shutil
from datetime import timezone
from pathlib import Path
from typing import Optional

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.text.paragraph import Paragraph
from lxml import etree

from ..diff_utils import diff_sequences, diff_words, make_default_output_path
from ..models import CompareOptions, DiffItem, DiffKind, DiffResult, OutputMode

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


class _RevIdGen:
    def __init__(self, start: int = 1) -> None:
        self._id = start

    def next(self) -> str:
        val = str(self._id)
        self._id += 1
        return val


def _format_iso_date(options: CompareOptions) -> str:
    dt = options.timestamp
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    else:
        dt = dt.astimezone(timezone.utc)
    return dt.strftime("%Y-%m-%dT%H:%M:%SZ")


def _enable_track_revisions(doc: Document) -> None:
    """Attiva <w:trackRevisions/> in word/settings.xml."""
    settings_el = doc.settings.element
    if settings_el.find(qn("w:trackRevisions")) is None:
        track_rev = OxmlElement("w:trackRevisions")
        settings_el.insert(0, track_rev)


def _make_run(text: str, rpr_template: Optional[etree._Element] = None, is_del: bool = False) -> etree._Element:
    r = OxmlElement("w:r")
    if rpr_template is not None:
        r.append(copy.deepcopy(rpr_template))
    t = OxmlElement("w:delText" if is_del else "w:t")
    if text.startswith(" ") or text.endswith(" ") or "\t" in text or "  " in text:
        t.set(XML_SPACE, "preserve")
    t.text = text
    r.append(t)
    return r


def _make_ins(text: str, rev_id: str, author: str, date_str: str, rpr_template: Optional[etree._Element] = None) -> etree._Element:
    ins = OxmlElement("w:ins")
    ins.set(qn("w:id"), rev_id)
    ins.set(qn("w:author"), author)
    ins.set(qn("w:date"), date_str)
    ins.append(_make_run(text, rpr_template=rpr_template, is_del=False))
    return ins


def _make_del(text: str, rev_id: str, author: str, date_str: str, rpr_template: Optional[etree._Element] = None) -> etree._Element:
    del_el = OxmlElement("w:del")
    del_el.set(qn("w:id"), rev_id)
    del_el.set(qn("w:author"), author)
    del_el.set(qn("w:date"), date_str)
    del_el.append(_make_run(text, rpr_template=rpr_template, is_del=True))
    return del_el


def _clear_paragraph_content(p_el: etree._Element) -> Optional[etree._Element]:
    """Rimuove tutti i figli di <w:p> eccetto <w:pPr> e restituisce il primo <w:rPr> trovato come template."""
    rpr_template: Optional[etree._Element] = None
    to_remove = []
    for child in list(p_el):
        if child.tag == qn("w:pPr"):
            continue
        if rpr_template is None and child.tag == qn("w:r"):
            rpr = child.find(qn("w:rPr"))
            if rpr is not None:
                rpr_template = copy.deepcopy(rpr)
        to_remove.append(child)
    for child in to_remove:
        p_el.remove(child)
    return rpr_template


def _mark_paragraph_mark_revision(p_el: etree._Element, tag_name: str, rev_id: str, author: str, date_str: str) -> None:
    """Segna il segno di fine paragrafo come inserito (<w:ins>) o eliminato (<w:del>)."""
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_el.insert(0, ppr)
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        ppr.append(rpr)
    rev_el = OxmlElement(tag_name)
    rev_el.set(qn("w:id"), rev_id)
    rev_el.set(qn("w:author"), author)
    rev_el.set(qn("w:date"), date_str)
    rpr.append(rev_el)


def _apply_word_diff_to_paragraph(
    p_el: etree._Element,
    old_text: str,
    new_text: str,
    id_gen: _RevIdGen,
    author: str,
    date_str: str,
    ignore_whitespace: bool = False,
) -> None:
    rpr_template = _clear_paragraph_content(p_el)
    ops = diff_words(old_text, new_text, ignore_whitespace=ignore_whitespace)
    for op in ops:
        if op.kind == DiffKind.EQUAL and op.new_text:
            p_el.append(_make_run(op.new_text, rpr_template=rpr_template))
        elif op.kind == DiffKind.DELETE and op.old_text:
            p_el.append(_make_del(op.old_text, id_gen.next(), author, date_str, rpr_template=rpr_template))
        elif op.kind == DiffKind.INSERT and op.new_text:
            p_el.append(_make_ins(op.new_text, id_gen.next(), author, date_str, rpr_template=rpr_template))


def _mark_whole_paragraph_inserted(
    p_el: etree._Element,
    id_gen: _RevIdGen,
    author: str,
    date_str: str,
) -> None:
    text = "".join(t.text or "" for t in p_el.findall(".//w:t", namespaces={"w": W_NS}))
    rpr_template = _clear_paragraph_content(p_el)
    if text:
        p_el.append(_make_ins(text, id_gen.next(), author, date_str, rpr_template=rpr_template))
    _mark_paragraph_mark_revision(p_el, "w:ins", id_gen.next(), author, date_str)


def _create_deleted_paragraph_element(
    text: str,
    id_gen: _RevIdGen,
    author: str,
    date_str: str,
) -> etree._Element:
    p_el = OxmlElement("w:p")
    _mark_paragraph_mark_revision(p_el, "w:del", id_gen.next(), author, date_str)
    if text:
        p_el.append(_make_del(text, id_gen.next(), author, date_str))
    return p_el


def _attach_comment_to_paragraph(doc: Document, p: Paragraph, comment_text: str, author: str) -> None:
    """Allega un commento Word reale a un paragrafo, gestendo anche paragrafi con soli w:ins/w:del."""
    if not comment_text.strip():
        return
    p_el = p._p
    # Trova o crea un run diretto a cui ancorare doc.add_comment
    runs = p.runs
    created_anchor = False
    if not runs:
        p.add_run("")
        runs = p.runs
        created_anchor = True

    initials = "".join(part[0].upper() for part in author.split() if part)[:3] or "DC"
    doc.add_comment(runs, text=comment_text, author=author, initials=initials)

    # Sposta w:commentRangeStart subito dopo w:pPr così copre l'intero paragrafo (incluse w:ins / w:del)
    if created_anchor:
        crs = p_el.find(qn("w:commentRangeStart"))
        if crs is not None:
            p_el.remove(crs)
            ppr = p_el.find(qn("w:pPr"))
            insert_idx = 1 if ppr is not None else 0
            p_el.insert(insert_idx, crs)


def compare_docx(source_path: str | Path, modified_path: str | Path, options: Optional[CompareOptions] = None) -> DiffResult:
    """Confronta due file .docx e restituisce l'elenco delle differenze."""
    opts = options or CompareOptions()
    src = Path(source_path)
    mod = Path(modified_path)

    doc_src = Document(str(src))
    doc_mod = Document(str(mod))

    src_paras = [p.text for p in doc_src.paragraphs]
    mod_paras = [p.text for p in doc_mod.paragraphs]

    items: list[DiffItem] = []
    idx = 1

    opcodes = diff_sequences(src_paras, mod_paras)
    for tag, i1, i2, j1, j2 in opcodes:
        if tag == "equal":
            continue
        elif tag == "replace":
            # Abbina 1-a-1 finché possibile, poi insert/delete residui
            pair_count = min(i2 - i1, j2 - j1)
            for k in range(pair_count):
                old_t = src_paras[i1 + k]
                new_t = mod_paras[j1 + k]
                if opts.ignore_whitespace and " ".join(old_t.split()) == " ".join(new_t.split()):
                    continue
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.REPLACE,
                        location=f"Paragrafo {j1 + k + 1}",
                        old_text=old_t,
                        new_text=new_t,
                    )
                )
                idx += 1
            for k in range(pair_count, i2 - i1):
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.DELETE,
                        location=f"Paragrafo origine {i1 + k + 1}",
                        old_text=src_paras[i1 + k],
                        new_text="",
                    )
                )
                idx += 1
            for k in range(pair_count, j2 - j1):
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.INSERT,
                        location=f"Paragrafo {j1 + k + 1}",
                        old_text="",
                        new_text=mod_paras[j1 + k],
                    )
                )
                idx += 1
        elif tag == "delete":
            for k in range(i1, i2):
                items.append(
                    DiffItem(
                        index=idx,
                        kind=DiffKind.DELETE,
                        location=f"Paragrafo origine {k + 1}",
                        old_text=src_paras[k],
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
                        location=f"Paragrafo {k + 1}",
                        old_text="",
                        new_text=mod_paras[k],
                    )
                )
                idx += 1

    # Confronta anche le celle delle tabelle comuni
    min_tables = min(len(doc_src.tables), len(doc_mod.tables))
    for t_idx in range(min_tables):
        t_src = doc_src.tables[t_idx]
        t_mod = doc_mod.tables[t_idx]
        min_rows = min(len(t_src.rows), len(t_mod.rows))
        for r_idx in range(min_rows):
            min_cols = min(len(t_src.rows[r_idx].cells), len(t_mod.rows[r_idx].cells))
            for c_idx in range(min_cols):
                old_cell = t_src.rows[r_idx].cells[c_idx].text
                new_cell = t_mod.rows[r_idx].cells[c_idx].text
                if old_cell != new_cell:
                    if opts.ignore_whitespace and " ".join(old_cell.split()) == " ".join(new_cell.split()):
                        continue
                    items.append(
                        DiffItem(
                            index=idx,
                            kind=DiffKind.REPLACE,
                            location=f"Tabella {t_idx + 1} (R{r_idx + 1}, C{c_idx + 1})",
                            old_text=old_cell,
                            new_text=new_cell,
                        )
                    )
                    idx += 1

    summary = f"Rilevate {len(items)} variazioni tra '{src.name}' e '{mod.name}'."
    return DiffResult(source_path=src, modified_path=mod, file_type="docx", items=items, summary=summary)


def apply_docx_revisions(
    source_path: str | Path,
    modified_path: str | Path,
    output_path: Optional[str | Path] = None,
    options: Optional[CompareOptions] = None,
    custom_comments_by_location: Optional[dict[str, str]] = None,
) -> Path:
    """
    Genera un file .docx (3° file oppure modifica del 2° file) con le variazioni
    codificate come Revisioni Word (<w:ins>, <w:del>, <w:trackRevisions/>) e Commenti.
    """
    opts = options or CompareOptions()
    src = Path(source_path)
    mod = Path(modified_path)

    if opts.output_mode == OutputMode.MODIFY_SECOND:
        target = mod
        if opts.backup_second_file:
            bak = mod.with_suffix(mod.suffix + ".bak")
            shutil.copy2(mod, bak)
    else:
        target = Path(output_path) if output_path else make_default_output_path(mod, "_confronto", ".docx")

    doc_src = Document(str(src))
    doc_mod = Document(str(mod))

    if opts.enable_track_changes:
        _enable_track_revisions(doc_mod)

    src_paras = [p.text for p in doc_src.paragraphs]
    mod_para_objs = list(doc_mod.paragraphs)
    mod_paras = [p.text for p in mod_para_objs]

    id_gen = _RevIdGen(1)
    date_str = _format_iso_date(opts)
    author = opts.author or "DocComparator"
    custom_map = custom_comments_by_location or {}

    opcodes = diff_sequences(src_paras, mod_paras)
    # Accumula le azioni da fare; inseriamo eventuali paragrafi eliminati in ordine inverso o tracciando gli anchor
    deleted_insertions: list[tuple[etree._Element, etree._Element, str, str]] = []
    # (anchor_p_el_or_body, new_del_p_el, location_label, old_text)

    first_changed_paragraph: Optional[Paragraph] = None

    for tag, i1, i2, j1, j2 in opcodes:
        if tag == "equal":
            continue
        elif tag == "replace":
            pair_count = min(i2 - i1, j2 - j1)
            for k in range(pair_count):
                p_obj = mod_para_objs[j1 + k]
                old_t = src_paras[i1 + k]
                new_t = mod_paras[j1 + k]
                if opts.ignore_whitespace and " ".join(old_t.split()) == " ".join(new_t.split()):
                    continue
                _apply_word_diff_to_paragraph(
                    p_obj._p,
                    old_t,
                    new_t,
                    id_gen,
                    author,
                    date_str,
                    ignore_whitespace=opts.ignore_whitespace,
                )
                if first_changed_paragraph is None:
                    first_changed_paragraph = p_obj
                loc = f"Paragrafo {j1 + k + 1}"
                comment_parts = []
                if opts.add_auto_comments:
                    comment_parts.append(f"Testo modificato.\nPrecedente: \"{old_t}\"")
                if loc in custom_map and custom_map[loc].strip():
                    comment_parts.append(custom_map[loc].strip())
                if comment_parts:
                    _attach_comment_to_paragraph(doc_mod, p_obj, "\n".join(comment_parts), author)

            # Paragrafi eliminati in coda al replace
            for k in range(pair_count, i2 - i1):
                old_t = src_paras[i1 + k]
                del_p_el = _create_deleted_paragraph_element(old_t, id_gen, author, date_str)
                anchor = mod_para_objs[j2]._p if j2 < len(mod_para_objs) else None
                deleted_insertions.append((anchor, del_p_el, f"Paragrafo origine {i1 + k + 1}", old_t))

            # Paragrafi aggiunti in coda al replace
            for k in range(pair_count, j2 - j1):
                p_obj = mod_para_objs[j1 + k]
                _mark_whole_paragraph_inserted(p_obj._p, id_gen, author, date_str)
                if first_changed_paragraph is None:
                    first_changed_paragraph = p_obj
                loc = f"Paragrafo {j1 + k + 1}"
                comment_parts = []
                if opts.add_auto_comments:
                    comment_parts.append("Paragrafo aggiunto.")
                if loc in custom_map and custom_map[loc].strip():
                    comment_parts.append(custom_map[loc].strip())
                if comment_parts:
                    _attach_comment_to_paragraph(doc_mod, p_obj, "\n".join(comment_parts), author)

        elif tag == "delete":
            anchor = mod_para_objs[j1]._p if j1 < len(mod_para_objs) else None
            for k in range(i1, i2):
                old_t = src_paras[k]
                del_p_el = _create_deleted_paragraph_element(old_t, id_gen, author, date_str)
                deleted_insertions.append((anchor, del_p_el, f"Paragrafo origine {k + 1}", old_t))

        elif tag == "insert":
            for k in range(j1, j2):
                p_obj = mod_para_objs[k]
                _mark_whole_paragraph_inserted(p_obj._p, id_gen, author, date_str)
                if first_changed_paragraph is None:
                    first_changed_paragraph = p_obj
                loc = f"Paragrafo {k + 1}"
                comment_parts = []
                if opts.add_auto_comments:
                    comment_parts.append("Paragrafo aggiunto.")
                if loc in custom_map and custom_map[loc].strip():
                    comment_parts.append(custom_map[loc].strip())
                if comment_parts:
                    _attach_comment_to_paragraph(doc_mod, p_obj, "\n".join(comment_parts), author)

    # Inserisce i paragrafi eliminati nel body XML
    body_el = doc_mod.element.body
    sect_pr = body_el.find(qn("w:sectPr"))
    for anchor_el, del_p_el, loc, old_t in deleted_insertions:
        if anchor_el is not None:
            anchor_el.addprevious(del_p_el)
        elif sect_pr is not None:
            sect_pr.addprevious(del_p_el)
        else:
            body_el.append(del_p_el)

        del_p_obj = Paragraph(del_p_el, doc_mod)
        if first_changed_paragraph is None:
            first_changed_paragraph = del_p_obj
        comment_parts = []
        if opts.add_auto_comments:
            comment_parts.append("Paragrafo rimosso rispetto all'originale.")
        if loc in custom_map and custom_map[loc].strip():
            comment_parts.append(custom_map[loc].strip())
        if comment_parts:
            _attach_comment_to_paragraph(doc_mod, del_p_obj, "\n".join(comment_parts), author)

    # Applica revisioni anche alle celle delle tabelle comuni
    min_tables = min(len(doc_src.tables), len(doc_mod.tables))
    for t_idx in range(min_tables):
        t_src = doc_src.tables[t_idx]
        t_mod = doc_mod.tables[t_idx]
        min_rows = min(len(t_src.rows), len(t_mod.rows))
        for r_idx in range(min_rows):
            min_cols = min(len(t_src.rows[r_idx].cells), len(t_mod.rows[r_idx].cells))
            for c_idx in range(min_cols):
                c_src = t_src.rows[r_idx].cells[c_idx]
                c_mod = t_mod.rows[r_idx].cells[c_idx]
                if c_src.text == c_mod.text:
                    continue
                if opts.ignore_whitespace and " ".join(c_src.text.split()) == " ".join(c_mod.text.split()):
                    continue
                if c_mod.paragraphs:
                    p_cell = c_mod.paragraphs[0]
                    _apply_word_diff_to_paragraph(
                        p_cell._p,
                        c_src.text,
                        c_mod.text,
                        id_gen,
                        author,
                        date_str,
                        ignore_whitespace=opts.ignore_whitespace,
                    )
                    # Rimuove eventuali paragrafi extra della cella ormai uniti
                    for extra_p in c_mod.paragraphs[1:]:
                        extra_p._p.getparent().remove(extra_p._p)
                    loc = f"Tabella {t_idx + 1} (R{r_idx + 1}, C{c_idx + 1})"
                    comment_parts = []
                    if opts.add_auto_comments:
                        comment_parts.append(f"Cella modificata.\nPrecedente: \"{c_src.text}\"")
                    if loc in custom_map and custom_map[loc].strip():
                        comment_parts.append(custom_map[loc].strip())
                    if comment_parts:
                        _attach_comment_to_paragraph(doc_mod, p_cell, "\n".join(comment_parts), author)

    # Commento globale opzionale sul primo paragrafo modificato (o sul primo paragrafo)
    if opts.global_comment.strip():
        target_p = first_changed_paragraph or (mod_para_objs[0] if mod_para_objs else None)
        if target_p is not None:
            _attach_comment_to_paragraph(doc_mod, target_p, opts.global_comment.strip(), author)

    target.parent.mkdir(parents=True, exist_ok=True)
    doc_mod.save(str(target))
    return target


def create_docx_revisions_from_diff(
    diff_result: DiffResult,
    output_path: Optional[str | Path] = None,
    options: Optional[CompareOptions] = None,
    custom_comments_by_location: Optional[dict[str, str]] = None,
) -> Path:
    """
    Crea un file .docx con Revisioni Word (<w:ins>/<w:del>) e Commenti a partire da
    un DiffResult generato da TXT, PDF o XLSX (utile per rivedere/accettare in Word).
    """
    opts = options or CompareOptions()
    target = (
        Path(output_path)
        if output_path
        else make_default_output_path(diff_result.modified_path, "_revisioni", ".docx")
    )

    doc = Document()
    if opts.enable_track_changes:
        _enable_track_revisions(doc)

    title = doc.add_heading(f"Confronto: {diff_result.source_path.name} vs {diff_result.modified_path.name}", level=1)
    if opts.global_comment.strip():
        _attach_comment_to_paragraph(doc, title, opts.global_comment.strip(), opts.author)

    id_gen = _RevIdGen(1)
    date_str = _format_iso_date(opts)
    author = opts.author or "DocComparator"
    custom_map = custom_comments_by_location or {}

    if not diff_result.change_items:
        doc.add_paragraph("Nessuna differenza rilevata tra i due file.")
    else:
        for item in diff_result.change_items:
            hdr = doc.add_paragraph()
            run_hdr = hdr.add_run(f"[{item.location}] ")
            run_hdr.bold = True

            p = doc.add_paragraph()
            if item.kind == DiffKind.REPLACE:
                _apply_word_diff_to_paragraph(
                    p._p,
                    item.old_text,
                    item.new_text,
                    id_gen,
                    author,
                    date_str,
                    ignore_whitespace=opts.ignore_whitespace,
                )
            elif item.kind == DiffKind.INSERT:
                p._p.append(_make_ins(item.new_text, id_gen.next(), author, date_str))
            elif item.kind == DiffKind.DELETE:
                p._p.append(_make_del(item.old_text, id_gen.next(), author, date_str))

            comment_parts = []
            if opts.add_auto_comments:
                comment_parts.append(f"Tipo: {item.kind.value} ({item.location})")
            user_note = item.custom_comment.strip() or custom_map.get(item.location, "").strip()
            if user_note:
                comment_parts.append(user_note)
            if comment_parts:
                _attach_comment_to_paragraph(doc, p, "\n".join(comment_parts), author)

    target.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(target))
    return target


def inspect_embedded_docx_revisions(docx_path: str | Path) -> DiffResult:
    """
    Ispeziona un singolo file .docx per rilevare eventuali revisioni Word (<w:ins> / <w:del>)
    già presenti all'interno del documento.
    """
    p = Path(docx_path)
    doc = Document(str(p))

    items: list[DiffItem] = []
    idx = 1

    for p_idx, para in enumerate(doc.paragraphs, start=1):
        p_el = para._p
        ins_texts = [
            "".join(t.text or "" for t in ins.findall(".//w:t", namespaces={"w": W_NS}))
            for ins in p_el.findall(".//w:ins", namespaces={"w": W_NS})
        ]
        del_texts = [
            "".join(t.text or "" for t in d.findall(".//w:delText", namespaces={"w": W_NS}))
            for d in p_el.findall(".//w:del", namespaces={"w": W_NS})
        ]
        ins_str = " ".join(s for s in ins_texts if s)
        del_str = " ".join(s for s in del_texts if s)
        if not ins_str and not del_str:
            continue

        if ins_str and del_str:
            kind = DiffKind.REPLACE
        elif ins_str:
            kind = DiffKind.INSERT
        else:
            kind = DiffKind.DELETE

        items.append(
            DiffItem(
                index=idx,
                kind=kind,
                location=f"Paragrafo {p_idx} (revisione interna)",
                old_text=del_str,
                new_text=ins_str,
            )
        )
        idx += 1

    track_on = doc.settings.element.find(qn("w:trackRevisions")) is not None
    state_lbl = "attive" if track_on else "disattivate"
    summary = (
        f"Revisioni interne trovate in '{p.name}': {len(items)} "
        f"(Track Changes attualmente {state_lbl})."
    )
    return DiffResult(source_path=p, modified_path=p, file_type="docx", items=items, summary=summary)


def enable_docx_track_changes_only(
    docx_path: str | Path,
    output_path: Optional[str | Path] = None,
    options: Optional[CompareOptions] = None,
    custom_comments_by_location: Optional[dict[str, str]] = None,
) -> Path:
    """
    Attiva <w:trackRevisions/> su un singolo file .docx (e opzionalmente aggiunge commenti)
    senza alterarne il testo, salvando in un nuovo file o modificando il file stesso.
    """
    opts = options or CompareOptions()
    src = Path(docx_path)

    if opts.output_mode == OutputMode.MODIFY_SECOND:
        target = src
        if opts.backup_second_file:
            shutil.copy2(src, src.with_suffix(src.suffix + ".bak"))
    else:
        target = Path(output_path) if output_path else make_default_output_path(src, "_revisioni_attive", ".docx")

    doc = Document(str(src))
    if opts.enable_track_changes:
        _enable_track_revisions(doc)

    custom_map = custom_comments_by_location or {}
    author = opts.author or "DocComparator"

    # Eventuali commenti personalizzati sulle revisioni interne rilevate ("Paragrafo N (revisione interna)")
    for loc, note in custom_map.items():
        if not note.strip():
            continue
        for token in loc.split():
            if token.isdigit():
                p_num = int(token)
                if 1 <= p_num <= len(doc.paragraphs):
                    _attach_comment_to_paragraph(doc, doc.paragraphs[p_num - 1], note.strip(), author)
                break

    if opts.global_comment.strip() and doc.paragraphs:
        _attach_comment_to_paragraph(doc, doc.paragraphs[0], opts.global_comment.strip(), author)

    target.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(target))
    return target
