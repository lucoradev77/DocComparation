"""Interfaccia grafica PyQt6 per DocComparator."""

from __future__ import annotations

import getpass
import html
import os
import sys
from pathlib import Path
from typing import Optional

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor, QDragEnterEvent, QDropEvent, QIcon
from PyQt6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from .diff_utils import diff_words, make_default_output_path
from .engines.docx_engine import (
    apply_docx_revisions,
    compare_docx,
    create_docx_revisions_from_diff,
    enable_docx_track_changes_only,
    inspect_embedded_docx_revisions,
)
from .engines.pdf_engine import compare_pdf, export_annotated_pdf
from .engines.txt_engine import compare_txt
from .engines.xlsx_engine import apply_xlsx_revisions, compare_xlsx
from .html_report import export_html_report
from .models import CompareOptions, DiffKind, DiffResult, OutputMode
from .versioning import find_previous_version, save_snapshot

FILE_FILTER = (
    "Tutti i documenti supportati (*.docx *.pdf *.txt *.md *.csv *.log *.xlsx);;"
    "Word (*.docx);;PDF (*.pdf);;Testo (*.txt *.md *.csv *.log);;Excel (*.xlsx);;Tutti i file (*.*)"
)


def _get_asset_path(filename: str) -> Path:
    """Restituisce il percorso di un asset sia in sviluppo che dentro PyInstaller."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).resolve().parent.parent
    return base / "assets" / filename


def _load_app_icon() -> QIcon:
    for name in ("icon.ico", "icon.png"):
        p = _get_asset_path(name)
        if p.exists():
            return QIcon(str(p))
    return QIcon()


def _detect_engine_type(p1: Path, p2: Path) -> str:
    ext1 = p1.suffix.lower()
    ext2 = p2.suffix.lower()
    if ext1 == ".docx" and ext2 == ".docx":
        return "docx"
    if ext1 == ".pdf" and ext2 == ".pdf":
        return "pdf"
    if ext1 == ".xlsx" and ext2 == ".xlsx":
        return "xlsx"
    return "txt"


class GuideDialog(QDialog):
    """Finestra con informazioni autore e guida d'uso completa."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Guida d'uso — DocComparator")
        self.resize(740, 620)
        icon = _load_app_icon()
        if not icon.isNull():
            self.setWindowIcon(icon)

        layout = QVBoxLayout(self)
        browser = QTextBrowser()
        browser.setOpenExternalLinks(True)
        browser.setHtml(
            """
            <div style="font-family: 'Segoe UI', Arial, sans-serif; color: #1f2937; line-height: 1.5;">
              <div style="background: #eff6ff; border-left: 4px solid #1d4ed8; padding: 12px 16px; border-radius: 6px; margin-bottom: 16px;">
                <div style="font-size: 17px; font-weight: 700; color: #1e3a8a;">
                  Programma ideato da Luca Corallo - 2026
                </div>
                <div style="font-size: 13px; color: #374151; margin-top: 4px;">
                  DocComparator — Utility per il confronto documenti con Revisioni reali e Commenti
                </div>
              </div>

              <h2 style="color: #1d4ed8; font-size: 16px; margin-top: 12px;">A cosa serve</h2>
              <p>
                Capita spesso di modificare un documento (o ricevere una versione modificata) senza avere attivato
                prima le <b>Revisioni</b> di Word, oppure di voler confrontare velocemente due versioni di un file
                <b>Word (.docx)</b>, <b>PDF (.pdf)</b>, <b>Excel (.xlsx)</b> o <b>Testo (.txt, .md, .csv, .log)</b>.
                DocComparator confronta il file <i>Origine</i> con il file <i>Modificato</i> ed evidenzia ogni variazione.
              </p>

              <h2 style="color: #1d4ed8; font-size: 16px; margin-top: 14px;">Cosa si riesce ad ottenere</h2>
              <ul>
                <li>
                  <b>File Word (.docx) con Revisioni Word reali:</b> genera un 3° file oppure aggiorna direttamente il 2° file
                  (con backup automatico <code>.bak</code>) attivando la modalità <i>Track Changes</i>.
                  Aprendolo in Microsoft Word (scheda <b>Revisioni</b>), potrai vedere tutte le aggiunte e cancellazioni
                  e scegliere per ciascuna se <b>Accettarla</b> o <b>Rifiutarla</b> (ripristinando il testo precedente).
                </li>
                <li>
                  <b>Commenti automatici e personalizzati:</b> puoi inserire note automatiche con il testo precedente,
                  commenti specifici per singola riga direttamente dalla tabella e un commento generale sul documento.
                </li>
                <li>
                  <b>PDF annotato (.pdf):</b> evidenzia le righe aggiunte o modificate e inserisce note/commenti PDF
                  sulle variazioni (incluse le righe eliminate).
                </li>
                <li>
                  <b>Excel (.xlsx) annotato:</b> colora le celle aggiunte (verde), modificate (giallo) o rimosse (rosso)
                  e inserisce veri <b>Commenti Excel</b> con il valore precedente e quello nuovo.
                </li>
                <li>
                  <b>Conversione in Word con Revisioni e Report HTML:</b> anche confrontando due file TXT, PDF o Excel
                  puoi esportare un riepilogo in <b>Word (.docx) con Revisioni</b> oppure un <b>Report HTML</b> autonomo.
                </li>
              </ul>

              <h2 style="color: #1d4ed8; font-size: 16px; margin-top: 14px;">Modalità File Singolo (Versioning &amp; Snapshot)</h2>
              <p>
                Se hai <b>un solo file</b>, un normale file Word salvato localmente senza Revisioni non conserva al suo
                interno il testo precedente (a meno che non sia su OneDrive/SharePoint con Cronologia versioni).
                In modalità <b>File singolo</b>, DocComparator cerca automaticamente:
              </p>
              <ul>
                <li>Un backup <code>.bak</code> adiacente o uno <b>Snapshot locale</b> salvato in precedenza con il pulsante <i>Salva Snapshot base</i>;</li>
                <li>Eventuali <b>revisioni interne</b> (<code>w:ins</code> / <code>w:del</code>) già presenti nel file Word.</li>
              </ul>
              <p>
                Se non esiste ancora una versione precedente, puoi usare <b>Salva Snapshot base</b> prima di modificare il file
                oppure <b>Attiva Revisioni Word</b> per registrare tutte le modifiche future.
              </p>

              <h2 style="color: #1d4ed8; font-size: 16px; margin-top: 14px;">Come usarlo passo passo</h2>
              <ol>
                <li><b>Seleziona i file:</b> clicca su <i>Sfoglia...</i> per scegliere File 1 (Origine) e File 2 (Modificato),
                    oppure trascinali da Esplora Risorse. Puoi anche cliccare su <i>Aggiungi a 'Invia a' di Explorer</i>
                    per confrontare 2 file direttamente dal menu contestuale di Windows (Tasto destro &rarr; Invia a &rarr; DocComparator).</li>
                <li><b>Confronta:</b> clicca <i>Confronta File</i> per vedere l'elenco delle variazioni e il dettaglio parola per parola.</li>
                <li><b>Aggiungi commenti (opzionale):</b> scrivi eventuali note nella colonna <i>Commento personalizzato</i> o nel campo <i>Commento generale</i>.</li>
                <li><b>Scegli dove salvare:</b> crea un <i>3° file</i> (consigliato) oppure <i>Modifica direttamente il 2° file</i> (mantenendo il backup <code>.bak</code>).</li>
                <li><b>Applica ed apri:</b> clicca <i>Applica Revisioni / Salva Risultato</i> e poi <i>Apri file risultante</i> per rivedere tutto in Word, Excel, PDF o browser.</li>
              </ol>
            </div>
            """
        )
        layout.addWidget(browser)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        buttons.button(QDialogButtonBox.StandardButton.Close).setText("Chiudi")
        buttons.rejected.connect(self.reject)
        buttons.accepted.connect(self.accept)
        layout.addWidget(buttons)


class DropLineEdit(QLineEdit):
    """QLineEdit che accetta file trascinati direttamente da Esplora Risorse."""

    def __init__(self, placeholder: str = "", parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setPlaceholderText(placeholder)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        urls = event.mimeData().urls()
        if urls:
            local = urls[0].toLocalFile()
            if local:
                self.setText(local)
                event.acceptProposedAction()
                return
        super().dropEvent(event)


class MainWindow(QMainWindow):
    def __init__(self, initial_files: Optional[list[str]] = None) -> None:
        super().__init__()
        self.setWindowTitle("DocComparator — Confronto Documenti con Revisioni e Commenti")
        self.resize(1100, 780)
        icon = _load_app_icon()
        if not icon.isNull():
            self.setWindowIcon(icon)

        self.current_diff: Optional[DiffResult] = None
        self.last_output_path: Optional[Path] = None

        self._build_ui()

        if initial_files:
            if len(initial_files) == 1:
                self.radio_mode_single.setChecked(True)
                self.mod_edit.setText(initial_files[0])
                self._on_input_mode_changed()
                self.run_compare()
            elif len(initial_files) >= 2:
                self.src_edit.setText(initial_files[0])
                self.mod_edit.setText(initial_files[1])
                self.run_compare()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setSpacing(10)

        # --- Barra superiore con titolo e pulsante Guida d'uso ---
        top_bar = QHBoxLayout()
        title_lbl = QLabel("<b>DocComparator</b> — Confronto Word, PDF, TXT ed Excel con Revisioni e Commenti")
        title_lbl.setStyleSheet("font-size: 13px; color: #1e293b;")
        top_bar.addWidget(title_lbl)
        top_bar.addStretch(1)
        self.btn_guide = QPushButton("?  Guida d'uso")
        self.btn_guide.setStyleSheet(
            "font-weight: bold; padding: 5px 12px; background-color: #eff6ff; color: #1d4ed8; border: 1px solid #93c5fd; border-radius: 4px;"
        )
        self.btn_guide.clicked.connect(self._show_guide)
        top_bar.addWidget(self.btn_guide)
        root.addLayout(top_bar)

        # --- Sezione selezione file ---
        files_group = QGroupBox("1. Selezione file (puoi anche trascinarli qui da Explorer)")
        files_layout = QVBoxLayout(files_group)

        input_mode_row = QHBoxLayout()
        self.radio_mode_two = QRadioButton("Confronta 2 file (Origine + Modificato)")
        self.radio_mode_two.setChecked(True)
        self.radio_mode_single = QRadioButton("File singolo (Snapshot / .bak / Revisioni interne)")
        self.radio_mode_two.toggled.connect(self._on_input_mode_changed)
        input_mode_row.addWidget(self.radio_mode_two)
        input_mode_row.addWidget(self.radio_mode_single)
        input_mode_row.addStretch(1)
        files_layout.addLayout(input_mode_row)

        self.row1_widget = QWidget()
        row1 = QHBoxLayout(self.row1_widget)
        row1.setContentsMargins(0, 0, 0, 0)
        row1.addWidget(QLabel("File 1 (Origine):"))
        self.src_edit = DropLineEdit("Seleziona o trascina il file originale...")
        row1.addWidget(self.src_edit, 1)
        btn_src = QPushButton("Sfoglia...")
        btn_src.clicked.connect(lambda: self._browse_file(self.src_edit, "Seleziona file Origine"))
        row1.addWidget(btn_src)
        files_layout.addWidget(self.row1_widget)

        row2 = QHBoxLayout()
        self.lbl_mod_file = QLabel("File 2 (Modificato):")
        row2.addWidget(self.lbl_mod_file)
        self.mod_edit = DropLineEdit("Seleziona o trascina il file con le modifiche...")
        row2.addWidget(self.mod_edit, 1)
        btn_mod = QPushButton("Sfoglia...")
        btn_mod.clicked.connect(lambda: self._browse_file(self.mod_edit, "Seleziona file Modificato"))
        row2.addWidget(btn_mod)
        files_layout.addLayout(row2)

        actions_row = QHBoxLayout()
        self.btn_compare = QPushButton("Confronta File")
        self.btn_compare.setStyleSheet("font-weight: bold; padding: 6px 14px;")
        self.btn_compare.clicked.connect(self.run_compare)
        actions_row.addWidget(self.btn_compare)

        self.btn_swap = QPushButton("Scambia Origine <-> Modificato")
        self.btn_swap.clicked.connect(self._swap_files)
        actions_row.addWidget(self.btn_swap)

        self.btn_snapshot = QPushButton("Salva Snapshot base")
        self.btn_snapshot.setToolTip(
            "Salva una copia locale di riferimento di questo file per poterlo confrontare in futuro come file singolo"
        )
        self.btn_snapshot.clicked.connect(self._save_single_snapshot)
        actions_row.addWidget(self.btn_snapshot)

        self.btn_enable_tc = QPushButton("Attiva Revisioni Word")
        self.btn_enable_tc.setToolTip("Attiva Track Changes sul file .docx selezionato per tracciare le modifiche future")
        self.btn_enable_tc.clicked.connect(self._enable_track_changes_single)
        actions_row.addWidget(self.btn_enable_tc)

        self.chk_ignore_ws = QCheckBox("Ignora differenze di spazi")
        actions_row.addWidget(self.chk_ignore_ws)

        actions_row.addStretch(1)

        btn_sendto = QPushButton("Aggiungi a 'Invia a' di Explorer")
        btn_sendto.setToolTip(
            "Crea un collegamento in Explorer -> Tasto destro su 2 file -> Invia a -> DocComparator"
        )
        btn_sendto.clicked.connect(self._install_sendto_shortcut)
        actions_row.addWidget(btn_sendto)
        files_layout.addLayout(actions_row)

        root.addWidget(files_group)

        # --- Sezione anteprima differenze ---
        diff_group = QGroupBox("2. Variazioni rilevate (puoi aggiungere un commento specifico per ogni riga)")
        diff_layout = QVBoxLayout(diff_group)

        self.summary_label = QLabel("Nessun confronto eseguito.")
        diff_layout.addWidget(self.summary_label)

        splitter = QSplitter(Qt.Orientation.Vertical)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(
            ["Posizione", "Tipo", "Testo Origine", "Testo Modificato", "Commento personalizzato"]
        )
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.table.currentCellChanged.connect(self._on_row_selected)
        splitter.addWidget(self.table)

        self.preview_browser = QTextBrowser()
        self.preview_browser.setMinimumHeight(110)
        self.preview_browser.setPlaceholderText("Seleziona una variazione sopra per vedere il dettaglio parola per parola...")
        splitter.addWidget(self.preview_browser)
        splitter.setSizes([280, 130])

        diff_layout.addWidget(splitter)
        root.addWidget(diff_group, 1)

        # --- Sezione opzioni revisioni e salvataggio ---
        opts_group = QGroupBox("3. Opzioni Revisioni, Commenti e Salvataggio")
        opts_layout = QVBoxLayout(opts_group)

        mode_row = QHBoxLayout()
        self.radio_third = QRadioButton("Crea un 3° file (consigliato)")
        self.radio_third.setChecked(True)
        self.radio_modify_second = QRadioButton("Modifica direttamente il 2° file")
        self.chk_backup = QCheckBox("Crea backup (.bak) del 2° file")
        self.chk_backup.setChecked(True)
        mode_row.addWidget(self.radio_third)
        mode_row.addWidget(self.radio_modify_second)
        mode_row.addWidget(self.chk_backup)
        mode_row.addStretch(1)
        opts_layout.addLayout(mode_row)

        rev_row = QHBoxLayout()
        rev_row.addWidget(QLabel("Autore:"))
        self.author_edit = QLineEdit(getpass.getuser() or "DocComparator")
        self.author_edit.setMaximumWidth(180)
        rev_row.addWidget(self.author_edit)

        self.chk_track_changes = QCheckBox("Attiva Revisioni Word (Accetta/Rifiuta)")
        self.chk_track_changes.setChecked(True)
        rev_row.addWidget(self.chk_track_changes)

        self.chk_auto_comments = QCheckBox("Inserisci commenti automatici sulle modifiche")
        self.chk_auto_comments.setChecked(True)
        rev_row.addWidget(self.chk_auto_comments)
        rev_row.addStretch(1)
        opts_layout.addLayout(rev_row)

        note_row = QHBoxLayout()
        note_row.addWidget(QLabel("Commento generale (opzionale):"))
        self.global_comment_edit = QLineEdit()
        self.global_comment_edit.setPlaceholderText("Es. Verificare le modifiche al paragrafo 3...")
        note_row.addWidget(self.global_comment_edit, 1)
        opts_layout.addLayout(note_row)

        export_row = QHBoxLayout()
        self.btn_apply = QPushButton("Applica Revisioni / Salva Risultato")
        self.btn_apply.setStyleSheet("font-weight: bold; padding: 8px 16px; background-color: #1d4ed8; color: white;")
        self.btn_apply.clicked.connect(self.export_primary)
        export_row.addWidget(self.btn_apply)

        self.btn_export_docx = QPushButton("Esporta come Word (.docx) con Revisioni")
        self.btn_export_docx.clicked.connect(self.export_as_docx_revisions)
        export_row.addWidget(self.btn_export_docx)

        self.btn_export_html = QPushButton("Esporta Report HTML")
        self.btn_export_html.clicked.connect(self.export_html)
        export_row.addWidget(self.btn_export_html)

        self.btn_open_last = QPushButton("Apri file risultante")
        self.btn_open_last.setEnabled(False)
        self.btn_open_last.clicked.connect(self._open_last_output)
        export_row.addWidget(self.btn_open_last)

        opts_layout.addLayout(export_row)
        root.addWidget(opts_group)

    def _browse_file(self, target_edit: QLineEdit, title: str) -> None:
        start_dir = str(Path(target_edit.text()).parent) if target_edit.text() else ""
        path, _ = QFileDialog.getOpenFileName(self, title, start_dir, FILE_FILTER)
        if path:
            target_edit.setText(path)

    def _on_input_mode_changed(self) -> None:
        single = self.radio_mode_single.isChecked()
        self.row1_widget.setVisible(not single)
        self.btn_swap.setVisible(not single)
        self.lbl_mod_file.setText("File da analizzare:" if single else "File 2 (Modificato):")
        self.btn_compare.setText("Analizza File Singolo" if single else "Confronta File")

    def _save_single_snapshot(self) -> None:
        p = Path(self.mod_edit.text().strip())
        if not p.is_file():
            QMessageBox.warning(self, "File mancante", "Seleziona prima un file nel campo principale.")
            return
        try:
            snap = save_snapshot(p)
            QMessageBox.information(
                self,
                "Snapshot salvato",
                f"Copia di riferimento salvata in:\n{snap}\n\n"
                "Dopo aver modificato il file, ti basterà selezionare questo singolo file in modalità 'File singolo' per confrontarlo automaticamente!",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Errore Snapshot", f"Impossibile salvare lo snapshot:\n{exc}")

    def _enable_track_changes_single(self) -> None:
        p = Path(self.mod_edit.text().strip())
        if not p.is_file() or p.suffix.lower() != ".docx":
            QMessageBox.warning(self, "File non valido", "Seleziona un file Word (.docx) valido.")
            return
        opts = self._collect_options()
        custom_comments = self._collect_custom_comments()
        out_path: Optional[Path] = None
        if opts.output_mode == OutputMode.THIRD_FILE:
            out_path = self._ask_third_file_path(
                make_default_output_path(p, "_revisioni_attive", ".docx"),
                "Word (*.docx)",
            )
            if out_path is None:
                return
        try:
            saved = enable_docx_track_changes_only(p, out_path, opts, custom_comments)
            self.last_output_path = saved
            self.btn_open_last.setEnabled(True)
            QMessageBox.information(
                self,
                "Revisioni Word attivate",
                f"File salvato con Track Changes attivi:\n{saved}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Errore", f"Impossibile attivare le revisioni:\n{exc}")

    def _swap_files(self) -> None:
        a = self.src_edit.text()
        b = self.mod_edit.text()
        self.src_edit.setText(b)
        self.mod_edit.setText(a)

    def _collect_options(self) -> CompareOptions:
        return CompareOptions(
            author=self.author_edit.text().strip() or "DocComparator",
            enable_track_changes=self.chk_track_changes.isChecked(),
            add_auto_comments=self.chk_auto_comments.isChecked(),
            global_comment=self.global_comment_edit.text().strip(),
            output_mode=OutputMode.MODIFY_SECOND if self.radio_modify_second.isChecked() else OutputMode.THIRD_FILE,
            backup_second_file=self.chk_backup.isChecked(),
            ignore_whitespace=self.chk_ignore_ws.isChecked(),
        )

    def _collect_custom_comments(self) -> dict[str, str]:
        comments: dict[str, str] = {}
        for row in range(self.table.rowCount()):
            loc_item = self.table.item(row, 0)
            note_item = self.table.item(row, 4)
            if loc_item and note_item and note_item.text().strip():
                comments[loc_item.text()] = note_item.text().strip()
        return comments

    def run_compare(self) -> None:
        opts = self._collect_options()
        p2 = Path(self.mod_edit.text().strip())

        if self.radio_mode_single.isChecked():
            if not p2.is_file():
                QMessageBox.warning(self, "File mancante", "Seleziona il file da analizzare.")
                return
            prev = find_previous_version(p2)
            if prev is not None:
                p1 = prev
                self.src_edit.setText(str(p1))
                prefix_info = f"[Versione precedente trovata: {p1.name}]  "
            elif p2.suffix.lower() == ".docx":
                try:
                    res = inspect_embedded_docx_revisions(p2)
                except Exception as exc:
                    QMessageBox.critical(self, "Errore analisi", f"Impossibile analizzare il file:\n{exc}")
                    return
                self._populate_diff_table(res)
                if not res.has_changes:
                    self.preview_browser.setHtml(
                        "<div style='font-family:Segoe UI; font-size:13px; color:#334155;'>"
                        "<b>Nessuna versione precedente (.bak / snapshot) e nessuna revisione interna trovata.</b><br><br>"
                        "Un normale file <code>.docx</code> salvato in locale senza Revisioni non conserva il testo precedente al suo interno "
                        "(a meno che non si trovi su OneDrive/SharePoint con Cronologia versioni).<br><br>"
                        "Puoi comunque:<br>"
                        "• Cliccare <b>Salva Snapshot base</b> prima di modificarlo, così al prossimo controllo basterà questo singolo file;<br>"
                        "• Oppure cliccare <b>Attiva Revisioni Word</b> per attivare Track Changes per le modifiche future."
                        "</div>"
                    )
                return
            else:
                QMessageBox.information(
                    self,
                    "Nessuna versione precedente trovata",
                    "Per questo file non esiste ancora uno snapshot o un backup (.bak) locale.\n\n"
                    "Clicca 'Salva Snapshot base' prima di modificarlo, oppure usa la modalità a 2 file.",
                )
                return
        else:
            prefix_info = ""
            p1 = Path(self.src_edit.text().strip())
            if not p1.is_file() or not p2.is_file():
                QMessageBox.warning(self, "File mancanti", "Seleziona entrambi i file (Origine e Modificato).")
                return

        ftype = _detect_engine_type(p1, p2)

        try:
            if ftype == "docx":
                res = compare_docx(p1, p2, opts)
            elif ftype == "pdf":
                res = compare_pdf(p1, p2, opts)
            elif ftype == "xlsx":
                res = compare_xlsx(p1, p2, opts)
            else:
                res = compare_txt(p1, p2, opts)
        except Exception as exc:
            QMessageBox.critical(self, "Errore di confronto", f"Impossibile confrontare i file:\n{exc}")
            return

        if prefix_info:
            res.summary = prefix_info + res.summary
        self._populate_diff_table(res)

    def _populate_diff_table(self, res: DiffResult) -> None:
        self.current_diff = res
        stats = res.stats()
        self.summary_label.setText(
            f"{res.summary}  |  Aggiunte: {stats['insert']}  •  Eliminazioni: {stats['delete']}  •  Modifiche: {stats['replace']}"
        )

        self.table.setRowCount(0)
        for item in res.change_items:
            r = self.table.rowCount()
            self.table.insertRow(r)

            c_loc = QTableWidgetItem(item.location)
            c_loc.setFlags(c_loc.flags() & ~Qt.ItemFlag.ItemIsEditable)

            c_kind = QTableWidgetItem(item.kind.value.upper())
            c_kind.setFlags(c_kind.flags() & ~Qt.ItemFlag.ItemIsEditable)
            if item.kind == DiffKind.INSERT:
                c_kind.setBackground(QColor("#dcfce7"))
            elif item.kind == DiffKind.DELETE:
                c_kind.setBackground(QColor("#fee2e2"))
            else:
                c_kind.setBackground(QColor("#fef3c7"))

            c_old = QTableWidgetItem(item.old_text)
            c_old.setFlags(c_old.flags() & ~Qt.ItemFlag.ItemIsEditable)

            c_new = QTableWidgetItem(item.new_text)
            c_new.setFlags(c_new.flags() & ~Qt.ItemFlag.ItemIsEditable)

            c_note = QTableWidgetItem(item.custom_comment)

            self.table.setItem(r, 0, c_loc)
            self.table.setItem(r, 1, c_kind)
            self.table.setItem(r, 2, c_old)
            self.table.setItem(r, 3, c_new)
            self.table.setItem(r, 4, c_note)

        if self.table.rowCount() > 0:
            self.table.selectRow(0)
        else:
            self.preview_browser.setHtml("<i>Nessuna differenza rilevata.</i>")

    def _on_row_selected(self, row: int, _col: int, _prev_row: int, _prev_col: int) -> None:
        if row < 0 or self.current_diff is None:
            return
        changes = self.current_diff.change_items
        if row >= len(changes):
            return
        item = changes[row]
        parts = []
        for op in diff_words(item.old_text, item.new_text):
            if op.kind == DiffKind.EQUAL:
                parts.append(html.escape(op.new_text))
            elif op.kind == DiffKind.DELETE:
                parts.append(
                    f"<span style='background:#fecaca; text-decoration:line-through;'>{html.escape(op.old_text)}</span>"
                )
            elif op.kind == DiffKind.INSERT:
                parts.append(f"<span style='background:#bbf7d0;'>{html.escape(op.new_text)}</span>")
        self.preview_browser.setHtml(
            f"<div style='font-family:Segoe UI; font-size:13px;'>"
            f"<b>{html.escape(item.location)}</b><br><br>{''.join(parts)}</div>"
        )

    def _ask_third_file_path(self, default_path: Path, filter_str: str) -> Optional[Path]:
        path, _ = QFileDialog.getSaveFileName(self, "Salva file risultante", str(default_path), filter_str)
        return Path(path) if path else None

    def export_primary(self) -> None:
        if self.current_diff is None:
            self.run_compare()
            if self.current_diff is None:
                return

        res = self.current_diff
        opts = self._collect_options()
        custom_comments = self._collect_custom_comments()

        try:
            if res.file_type == "docx":
                out_path: Optional[Path] = None
                if opts.output_mode == OutputMode.THIRD_FILE:
                    out_path = self._ask_third_file_path(
                        make_default_output_path(res.modified_path, "_confronto", ".docx"),
                        "Word (*.docx)",
                    )
                    if out_path is None:
                        return
                if res.source_path == res.modified_path:
                    saved = enable_docx_track_changes_only(res.modified_path, out_path, opts, custom_comments)
                else:
                    saved = apply_docx_revisions(res.source_path, res.modified_path, out_path, opts, custom_comments)
            elif res.file_type == "pdf":
                out_path = None
                if opts.output_mode == OutputMode.THIRD_FILE:
                    out_path = self._ask_third_file_path(
                        make_default_output_path(res.modified_path, "_confronto", ".pdf"),
                        "PDF (*.pdf)",
                    )
                    if out_path is None:
                        return
                saved = export_annotated_pdf(res, out_path, opts, custom_comments)
            elif res.file_type == "xlsx":
                out_path = None
                if opts.output_mode == OutputMode.THIRD_FILE:
                    out_path = self._ask_third_file_path(
                        make_default_output_path(res.modified_path, "_confronto", ".xlsx"),
                        "Excel (*.xlsx)",
                    )
                    if out_path is None:
                        return
                saved = apply_xlsx_revisions(res, out_path, opts, custom_comments)
            else:
                out_path = self._ask_third_file_path(
                    make_default_output_path(res.modified_path, "_revisioni", ".docx"),
                    "Word (*.docx)",
                )
                if out_path is None:
                    return
                saved = create_docx_revisions_from_diff(res, out_path, opts, custom_comments)
        except Exception as exc:
            QMessageBox.critical(self, "Errore esportazione", f"Impossibile salvare il file:\n{exc}")
            return

        self.last_output_path = saved
        self.btn_open_last.setEnabled(True)
        QMessageBox.information(
            self,
            "Completato",
            f"File salvato con successo:\n{saved}\n\n"
            + (
                "Apri il file in Word (scheda Revisioni) per accettare o rifiutare ogni modifica e leggere i commenti."
                if saved.suffix.lower() == ".docx"
                else "Puoi aprirlo direttamente con il pulsante 'Apri file risultante'."
            ),
        )

    def export_as_docx_revisions(self) -> None:
        if self.current_diff is None:
            self.run_compare()
            if self.current_diff is None:
                return
        res = self.current_diff
        opts = self._collect_options()
        custom_comments = self._collect_custom_comments()

        out_path = self._ask_third_file_path(
            make_default_output_path(res.modified_path, "_revisioni", ".docx"),
            "Word (*.docx)",
        )
        if out_path is None:
            return
        try:
            if res.file_type == "docx":
                if res.source_path == res.modified_path:
                    saved = enable_docx_track_changes_only(res.modified_path, out_path, opts, custom_comments)
                else:
                    saved = apply_docx_revisions(res.source_path, res.modified_path, out_path, opts, custom_comments)
            else:
                saved = create_docx_revisions_from_diff(res, out_path, opts, custom_comments)
        except Exception as exc:
            QMessageBox.critical(self, "Errore esportazione Word", f"Impossibile creare il file Word:\n{exc}")
            return

        self.last_output_path = saved
        self.btn_open_last.setEnabled(True)
        QMessageBox.information(self, "Word con Revisioni", f"File Word salvato in:\n{saved}")

    def export_html(self) -> None:
        if self.current_diff is None:
            self.run_compare()
            if self.current_diff is None:
                return
        res = self.current_diff
        opts = self._collect_options()
        custom_comments = self._collect_custom_comments()

        out_path = self._ask_third_file_path(
            make_default_output_path(res.modified_path, "_report_diff", ".html"),
            "Report HTML (*.html)",
        )
        if out_path is None:
            return
        try:
            saved = export_html_report(res, out_path, opts, custom_comments)
        except Exception as exc:
            QMessageBox.critical(self, "Errore esportazione HTML", f"Impossibile salvare il report:\n{exc}")
            return

        self.last_output_path = saved
        self.btn_open_last.setEnabled(True)
        QMessageBox.information(self, "Report HTML", f"Report salvato in:\n{saved}")

    def _show_guide(self) -> None:
        dlg = GuideDialog(self)
        dlg.exec()

    def _open_last_output(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _install_sendto_shortcut(self) -> None:
        if os.name != "nt":
            QMessageBox.information(self, "Info", "Questa funzione è disponibile solo su Windows.")
            return
        sendto_dir = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Windows" / "SendTo"
        if not sendto_dir.exists():
            QMessageBox.warning(self, "Errore", f"Cartella SendTo non trovata:\n{sendto_dir}")
            return

        bat_path = sendto_dir / "DocComparator.bat"
        if getattr(sys, "frozen", False):
            bat_content = f'@echo off\nstart "" "{sys.executable}" %*\n'
        else:
            main_script = Path(__file__).resolve().parent.parent / "main.py"
            bat_content = f'@echo off\nstart "" "{sys.executable}" "{main_script}" %*\n'
        try:
            bat_path.write_text(bat_content, encoding="utf-8")
            QMessageBox.information(
                self,
                "Integrazione Explorer completata",
                f"Collegamento creato in:\n{bat_path}\n\n"
                "Ora in Esplora Risorse puoi selezionare 2 file, fare tasto destro -> Invia a -> DocComparator!",
            )
        except Exception as exc:
            QMessageBox.critical(self, "Errore", f"Impossibile creare il collegamento:\n{exc}")


def run_gui(initial_files: Optional[list[str]] = None) -> int:
    app = QApplication.instance() or QApplication(sys.argv)
    icon = _load_app_icon()
    if not icon.isNull():
        app.setWindowIcon(icon)
    win = MainWindow(initial_files=initial_files)
    win.show()
    return app.exec()
