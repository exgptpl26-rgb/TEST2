# STC VB Den OCR / PDF Stack

This project now supports dependency profiles so we can keep the production browser task lean, while still having strong OCR and PDF fallbacks when a document is hard to read or needs structure-aware extraction.

**Important:** PDF scan/OCR is a separate phase. The normal `scrape -> download -> reconcile` flow stays on the current browser/download logic and does not depend on these PDF packages.

**Optional:** install `marker-pdf` separately only when structured PDF -> Markdown recovery is needed.

```bat
.venv\Scripts\pip install marker-pdf
```

**Optional:** install `marker-pdf` separately only when structured PDF -> Markdown recovery is needed.

```bat
.venv\Scripts\pip install marker-pdf
```

---

## Quick start

```bat
:: ── CORE setup (Tesseract + Ghostscript + Python OCR packages) ─────────────
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: ── FULL setup (adds PaddleOCR open-source + marker-pdf) ──────────────────
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: ── PaddleOCR only (if core is already installed) ─────────────────────────
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: ── Check what is installed ────────────────────────────────────────────────
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: ── Run the batch scanner ─────────────────────────────────────────────────
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: ── Resume an interrupted scan ─────────────────────────────────────────────
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat

:: ── Use advanced (PaddleOCR) tier ──────────────────────────────────────────
set OCR_PROFILE=advanced
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat
```

---

## Batch scanner: `ocr_pdf_scan.py`

`ocr_pdf_scan.py` is the main OCR pipeline script. It is standalone — it does not affect the portal scrape/download/reconcile flow.

### What it does
- Scans a folder of PDFs recursively (or a single file)
- Tries extraction tiers from cheapest → most expensive (waterfall)
- Escalates to the next tier only if the current tier yields thin/no text
- Runs parallel workers (default 4, configurable with `--workers`)
- Supports resume via checkpoint (`--resume` flag)
- Outputs text, markdown, metadata, CSV report, and optional keyword groups
- Vietnamese language (`vie`) supported at all OCR tiers

### Output layout (`ocr_output/` by default)
```
ocr_output/
  text/           <stem>.txt      — extracted plain text
  md/             <stem>.md       — structured markdown (when available)
  meta/           <stem>.json     — per-file metadata (tier, pages, char count)
  report.csv                      — summary of all files
  groups.json                     — keyword grouping (with --group flag)
  checkpoint.json                 — resume state
```

### CLI reference
```
python ocr_pdf_scan.py --help

  --input / -i    Input PDF file or folder (required)
  --output / -o   Output dir (default: ./ocr_output)
  --tier          Starting tier: native | pdf | ocr | advanced  (default: native)
  --force-tier    Do not escalate — use exactly the given tier
  --workers / -w  Parallel worker processes (default: 4)
  --resume        Skip already-processed files (uses checkpoint.json)
  --group         Build keyword groups after extraction -> groups.json
  --min-chars     Char threshold for "has text" (default: 100)
  --verbose / -v  Enable DEBUG logging
```

---

## Recommended install profiles

| Profile  | Command                                            | Use case                                      |
|----------|----------------------------------------------------|-----------------------------------------------|
| `core`   | `setup.bat prepare`                                | Portal automation only, no PDF/OCR            |
| `pdf`    | `setup.bat prepare --profile pdf`                  | Born-digital PDFs — fast native extraction    |
| `ocr`    | `setup.bat prepare --profile ocr`                  | Scanned PDFs + OCR layer repair               |
| `advanced` | `setup.bat prepare --profile advanced --recreate-venv` | Hard Vietnamese scans / complex layouts |

---

## Parsing / OCR waterfall strategy

When the scan phase runs, tiers are tried in this order per file:

### Tier 0 — `native` (always available)
- `pypdf` — pure-Python extraction
- Zero extra dependencies; already in the core venv
- Best for: simple born-digital PDFs with embedded text

### Tier 1 — `pdf` profile
- `pymupdf4llm` — markdown-first extraction
- `PyMuPDF (fitz)` — fast native text + layout
- `pdfplumber` — table-aware extraction
- `markitdown[pdf]` — universal document → markdown converter
- Best for: structured born-digital PDFs; tables; headings

### Tier 2 — `ocr` profile
- `ocrmypdf` — adds a searchable OCR text layer to scanned PDFs, then re-parses with PyMuPDF
- `pytesseract` — direct image-based OCR on rendered page images (vie+eng)
- `docling` — structure-aware parser for mid-tier fallback
- Best for: scanned documents where tiers 0–1 return no text

### Tier 3 — `advanced` profile
- `marker-pdf` — highest-fidelity PDF → structured Markdown recovery
- `PaddleOCR` — noisy scans, mixed layouts, strong Vietnamese support
- Best for: worst-case scans that fail cheaper tiers

---

## Separation of phases

- **`core` phase** (daily portal task — unchanged):
  - Scrape portal
  - Download attachments
  - Reconcile/match records

- **`pdf/ocr/advanced` phase** (separate OCR scan, run ad-hoc):
  - Inspect downloaded files
  - Extract text / markdown / layout
  - Repair OCR layer when needed
  - Support later audit/validation/grouping without touching main download flow

---

## Windows notes

- The current `.venv` in this project is on Python 3.14, but the OCR ecosystem is safest on **Python 3.11** for wheel availability.
- If OCR profile install fails on the existing `.venv`, rebuild with:
  ```bat
  setup.bat prepare --profile ocr --recreate-venv
  setup.bat prepare --profile advanced --recreate-venv
  ```
- `setup.bat prepare` prefers Python 3.11 on fresh venv creation.

---

## External system dependencies

### Tesseract
- Install Tesseract OCR separately on Windows (https://github.com/UB-Mannheim/tesseract/wiki)
- Add Tesseract to PATH
- Download Vietnamese language data (`vie.traineddata`) and place in Tesseract `tessdata/` folder
- `pytesseract` is the Python bridge only; it does not bundle the engine

### OCRmyPDF
- Needs Tesseract + Ghostscript system binaries
- WSL or Linux is cleanest if heavy OCRmyPDF use is needed on Windows

### PaddleOCR

**Automatic install (recommended — handles GPU detection):**
```bat
launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat
```

**Manual CPU install:**
```bat
.venv\Scripts\pip install paddlepaddle
.venv\Scripts\pip install paddleocr
```

**Manual GPU install (NVIDIA — check CUDA version with `nvidia-smi` first):**
```bat
.venv\Scripts\pip install paddlepaddle-gpu
.venv\Scripts\pip install paddleocr
```

**Note:** `marker-pdf` downloads ML models (~1–2 GB) on first use. One-time download, cached after that.

---

**Optional:** install `marker-pdf` separately only when structured PDF -> Markdown recovery is needed.

```bat
.venv\Scripts\pip install marker-pdf
```

## Practical recommendation for this project

| Scenario                                    | Profile   | Command                                      |
|---------------------------------------------|-----------|----------------------------------------------|
| Daily portal task                           | `core`    | `setup.bat run`                              |
| Scan born-digital PDFs                      | `pdf`     | `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` |
| Scan mixed scanned + digital                | `ocr`     | `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` |
| Stubborn Vietnamese scans / hard layouts    | `advanced`| `launchers\TASK DAILY VB DEN - CONTROL CENTER.08.06.26.bat` |
| Group files after scan                      | any       | Add `--group` flag                           |
| Resume interrupted scan                     | any       | Add `--resume` flag                          |
