# DocComparator

> **Programma ideato da Luca Corallo - 2026**

Utility desktop per Windows (realizzata in Python e PyQt6) per confrontare due versioni di un documento (**Origine** e **Modificato**), visualizzare tutte le variazioni parola per parola ed esportare il risultato con **Revisioni reali** e **Commenti**.

---

## Scarica l'eseguibile (Windows)

Non serve avere Python installato: puoi scaricare direttamente l'eseguibile standalone dalla pagina delle Release:

- **Ultima Release (`v1.1.0`):** [DocComparator v1.1.0](https://github.com/lucoradev77/DocComparation/releases/tag/v1.1.0)
- **Download diretto:** [DocComparator.exe](https://github.com/lucoradev77/DocComparation/releases/download/v1.1.0/DocComparator.exe)

---

## A cosa serve e cosa si ottiene

Capita spesso di modificare un documento (o ricevere una versione modificata) senza aver attivato prima le **Revisioni** in Microsoft Word, oppure di voler confrontare velocemente due file **Word**, **PDF**, **Excel** o **Testo**.

Con **DocComparator** puoi:

- **Word (`.docx`) con Revisioni reali (Track Changes) e Commenti:**
  - Genera un **3° file `.docx`** oppure **modifica direttamente il 2° file** (con backup automatico `.bak`).
  - Attiva `<w:trackRevisions/>` e codifica le aggiunte (`<w:ins>`) e le cancellazioni (`<w:del>` / `<w:delText>`) a livello di parola nei paragrafi e nelle tabelle.
  - Aprendo il file risultante in Microsoft Word (scheda **Revisioni**), puoi **Accettare** o **Rifiutare** ogni singola modifica per applicarla o ripristinare il testo precedente.
  - Inserisce **Commenti Word reali** (automatici con il testo precedente, personalizzati per riga o un commento generale sul documento).
- **PDF (`.pdf`):**
  - Confronta pagina per pagina ed esporta un **PDF annotato** con evidenziazioni e note/commenti PDF sulle modifiche (incluse le righe eliminate).
- **Excel (`.xlsx`):**
  - Confronta foglio per foglio e cella per cella, evidenziando le celle aggiunte (verde), modificate (giallo) e rimosse (rosso) e inserendo veri **Commenti Excel** con il valore precedente, il nuovo valore e le tue note.
- **Testo (`.txt`, `.md`, `.csv`, `.log`, ecc.):**
  - Confronta riga per riga e consente di esportare anche un file **Word `.docx` con Revisioni** oppure un **Report HTML** autonomo.
- **Modalità File Singolo (Snapshot / `.bak` / Revisioni interne):**
  - Se selezioni un solo file, DocComparator cerca automaticamente un backup `.bak` adiacente oppure uno **Snapshot locale** salvato in precedenza (`Salva Snapshot base`), oppure ispeziona eventuali revisioni Word (`w:ins`/`w:del`) già presenti nel `.docx`.
  - Permette anche di **attivare le Revisioni Word** (`<w:trackRevisions/>`) su un singolo `.docx` per tracciare le modifiche future.
- **Integrazione con Esplora Risorse ("Invia a"):**
  - Dal pulsante **"Aggiungi a 'Invia a' di Explorer"** puoi creare un collegamento nel menu contestuale di Windows: seleziona 2 file in Explorer → tasto destro → **Invia a** → **DocComparator**.
- **Guida d'uso integrata:**
  - Pulsante **`? Guida d'uso`** sempre accessibile nella barra superiore dell'app.

---

## Struttura del progetto

```text
DocComparation/
├── assets/
│   ├── icon.ico               # Icona applicazione ed eseguibile Windows
│   └── icon.png
├── doc_comparator/
│   ├── engines/
│   │   ├── docx_engine.py     # Confronto e Track Changes / Commenti OOXML (.docx)
│   │   ├── pdf_engine.py      # Confronto ed esportazione PDF annotato (.pdf)
│   │   ├── txt_engine.py      # Confronto file di testo (.txt, .md, .csv, ...)
│   │   └── xlsx_engine.py     # Confronto fogli e celle Excel (.xlsx)
│   ├── diff_utils.py          # Diffing parola per parola e sequenze
│   ├── gui.py                 # Interfaccia grafica PyQt6 + Guida d'uso
│   ├── html_report.py         # Generatore Report HTML autonomo
│   └── models.py              # Modelli dati condivisi
├── tests/
│   └── test_engines.py        # Test automatici pytest
├── main.py                    # Punto di ingresso dell'applicazione
└── pyproject.toml             # Dipendenze e configurazione progetto
```

---

## Esecuzione da sorgente (sviluppo)

Richiede **Python 3.11+**.

```powershell
# Installa le dipendenze
pip install PyQt6 python-docx lxml pymupdf openpyxl pytest

# Avvia l'applicazione
python main.py

# Oppure passa i due file direttamente da riga di comando
python main.py "origine.docx" "modificato.docx"
```

### Esecuzione dei test

```powershell
python -m pytest -v
```

### Compilazione dell'eseguibile `.exe`

```powershell
pip install pyinstaller
python -m PyInstaller --noconfirm --clean --onefile --windowed --icon=assets/icon.ico --add-data "assets;assets" --name DocComparator main.py
```

L'eseguibile verrà generato in `dist\DocComparator.exe`.
