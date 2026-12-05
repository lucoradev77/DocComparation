"""Test automatici per i motori di confronto DOCX, PDF, TXT, XLSX e HTML."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pymupdf as fitz
import openpyxl
from docx import Document
from docx.oxml.ns import qn

from doc_comparator.engines.docx_engine import (
    apply_docx_revisions,
    compare_docx,
    create_docx_revisions_from_diff,
    enable_docx_track_changes_only,
    inspect_embedded_docx_revisions,
)
from doc_comparator.engines.pdf_engine import compare_pdf, export_annotated_pdf
from doc_comparator.engines.txt_engine import compare_txt
from doc_comparator.engines.xlsx_engine import apply_xlsx_revisions, compare_xlsx
from doc_comparator.html_report import export_html_report
from doc_comparator.models import CompareOptions, OutputMode
from doc_comparator.versioning import find_previous_version, save_snapshot


def test_docx_compare_and_revisions_third_file(tmp_path: Path) -> None:
    src = tmp_path / "orig.docx"
    mod = tmp_path / "mod.docx"
    out = tmp_path / "out_confronto.docx"

    d1 = Document()
    d1.add_paragraph("Primo paragrafo invariato.")
    d1.add_paragraph("Il contratto scade il 10 marzo.")
    d1.add_paragraph("Paragrafo che verrà eliminato.")
    t1 = d1.add_table(rows=1, cols=2)
    t1.cell(0, 0).text = "Voce"
    t1.cell(0, 1).text = "100 EUR"
    d1.save(str(src))

    d2 = Document()
    d2.add_paragraph("Primo paragrafo invariato.")
    d2.add_paragraph("Il contratto scade il 25 aprile.")
    d2.add_paragraph("Nuovo paragrafo aggiunto alla fine.")
    t2 = d2.add_table(rows=1, cols=2)
    t2.cell(0, 0).text = "Voce"
    t2.cell(0, 1).text = "150 EUR"
    d2.save(str(mod))

    res = compare_docx(src, mod)
    assert res.has_changes
    assert len(res.change_items) >= 3

    opts = CompareOptions(
        author="Mario Rossi",
        enable_track_changes=True,
        add_auto_comments=True,
        global_comment="Controllo generale effettuato",
        output_mode=OutputMode.THIRD_FILE,
    )
    saved = apply_docx_revisions(
        src,
        mod,
        out,
        opts,
        custom_comments_by_location={"Paragrafo 2": "Verifica la nuova data"},
    )
    assert saved == out
    assert out.exists()

    # Verifica OOXML reale: trackRevisions, w:ins, w:del, w:delText, comments.xml
    with zipfile.ZipFile(out, "r") as zf:
        names = zf.namelist()
        settings_xml = zf.read("word/settings.xml").decode("utf-8")
        doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert "w:trackRevisions" in settings_xml
        assert "<w:ins " in doc_xml
        assert "<w:del " in doc_xml
        assert "<w:delText" in doc_xml
        assert "word/comments.xml" in names
        comments_xml = zf.read("word/comments.xml").decode("utf-8")
        assert "Verifica la nuova data" in comments_xml
        assert "Controllo generale effettuato" in comments_xml


def test_docx_modify_second_with_backup(tmp_path: Path) -> None:
    src = tmp_path / "orig.docx"
    mod = tmp_path / "mod.docx"

    d1 = Document()
    d1.add_paragraph("Testo originale.")
    d1.save(str(src))

    d2 = Document()
    d2.add_paragraph("Testo modificato.")
    d2.save(str(mod))

    opts = CompareOptions(
        output_mode=OutputMode.MODIFY_SECOND,
        backup_second_file=True,
        enable_track_changes=True,
    )
    saved = apply_docx_revisions(src, mod, options=opts)
    assert saved == mod
    bak = tmp_path / "mod.docx.bak"
    assert bak.exists()

    # Il file mod.docx ora contiene le revisioni
    doc_check = Document(str(mod))
    assert doc_check.settings.element.find(qn("w:trackRevisions")) is not None


def test_txt_compare_and_export_docx_and_html(tmp_path: Path) -> None:
    src = tmp_path / "a.txt"
    mod = tmp_path / "b.txt"
    src.write_text("riga uno\nriga due vecchia\nriga tre\n", encoding="utf-8")
    mod.write_text("riga uno\nriga due nuova\nriga tre\nriga quattro\n", encoding="utf-8")

    res = compare_txt(src, mod)
    assert len(res.change_items) == 2

    docx_out = create_docx_revisions_from_diff(res, tmp_path / "txt_rev.docx", CompareOptions(add_auto_comments=True))
    assert docx_out.exists()
    with zipfile.ZipFile(docx_out, "r") as zf:
        assert "w:trackRevisions" in zf.read("word/settings.xml").decode("utf-8")
        assert "word/comments.xml" in zf.namelist()

    html_out = export_html_report(res, tmp_path / "report.html", CompareOptions(global_comment="Nota TXT"))
    assert html_out.exists()
    html_text = html_out.read_text(encoding="utf-8")
    assert "Nota TXT" in html_text
    assert "<ins>" in html_text


def test_pdf_compare_and_annotated_export(tmp_path: Path) -> None:
    src = tmp_path / "p1.pdf"
    mod = tmp_path / "p2.pdf"

    d1 = fitz.open()
    page1 = d1.new_page()
    page1.insert_text((72, 72), "Intestazione fissa\nImporto: 100 euro\nRiga rimossa")
    d1.save(str(src))
    d1.close()

    d2 = fitz.open()
    page2 = d2.new_page()
    page2.insert_text((72, 72), "Intestazione fissa\nImporto: 250 euro\nNuova clausola")
    d2.save(str(mod))
    d2.close()

    res = compare_pdf(src, mod)
    assert res.has_changes

    out_pdf = export_annotated_pdf(res, tmp_path / "p_annot.pdf", CompareOptions(global_comment="Verifica PDF"))
    assert out_pdf.exists()
    with fitz.open(str(out_pdf)) as check_doc:
        annots = list(check_doc[0].annots() or [])
        assert len(annots) >= 2


def test_xlsx_compare_and_annotated_export(tmp_path: Path) -> None:
    src = tmp_path / "x1.xlsx"
    mod = tmp_path / "x2.xlsx"

    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "Dati"
    ws1["A1"] = "Prodotto"
    ws1["B1"] = 100
    ws1["C1"] = "Vecchio"
    wb1.save(str(src))

    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "Dati"
    ws2["A1"] = "Prodotto"
    ws2["B1"] = 120
    ws2["D1"] = "Aggiunto"
    wb2.save(str(mod))

    res = compare_xlsx(src, mod)
    assert len(res.change_items) == 3

    out_xlsx = apply_xlsx_revisions(
        res,
        tmp_path / "x_out.xlsx",
        CompareOptions(add_auto_comments=True),
        custom_comments_by_location={"Dati!B1": "Prezzo aggiornato"},
    )
    assert out_xlsx.exists()

    wb_check = openpyxl.load_workbook(str(out_xlsx))
    ws_check = wb_check["Dati"]
    assert ws_check["B1"].comment is not None
    assert "Prezzo aggiornato" in ws_check["B1"].comment.text
    assert ws_check["C1"].comment is not None
    assert ws_check["D1"].comment is not None
    wb_check.close()


def test_single_file_snapshot_and_embedded_revisions(tmp_path: Path) -> None:
    src = tmp_path / "doc.docx"
    d = Document()
    d.add_paragraph("Versione iniziale del documento.")
    d.save(str(src))

    # Salva snapshot prima della modifica
    snap = save_snapshot(src)
    assert snap.exists()
    assert find_previous_version(src) == snap

    # Modifica il file in locale senza Track Changes
    d2 = Document()
    d2.add_paragraph("Versione aggiornata del documento.")
    d2.save(str(src))

    # Confronta il file singolo con lo snapshot trovato automaticamente
    prev = find_previous_version(src)
    assert prev is not None
    out = apply_docx_revisions(prev, src, tmp_path / "doc_rev.docx", CompareOptions(enable_track_changes=True))
    assert out.exists()

    # Ispeziona le revisioni interne del file risultante come file singolo
    embedded = inspect_embedded_docx_revisions(out)
    assert embedded.has_changes
    assert len(embedded.change_items) == 1

    # Attiva solo Track Changes + commento su un file singolo semplice
    plain = tmp_path / "plain.docx"
    dp = Document()
    dp.add_paragraph("Paragrafo da tracciare.")
    dp.save(str(plain))

    enabled_out = enable_docx_track_changes_only(
        plain,
        tmp_path / "plain_tc.docx",
        CompareOptions(enable_track_changes=True, global_comment="Revisioni attivate"),
    )
    with zipfile.ZipFile(enabled_out, "r") as zf:
        assert "w:trackRevisions" in zf.read("word/settings.xml").decode("utf-8")
        assert "word/comments.xml" in zf.namelist()
