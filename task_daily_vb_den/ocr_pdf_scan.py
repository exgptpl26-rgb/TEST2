# -*- coding: utf-8 -*-
"""OCR / PDF batch scanner for STC VB Den.

Standalone script — does NOT touch the portal scrape/download/reconcile flow.
Run after downloads are complete to extract text and group PDF files.

Smart routing
-------------
Each PDF is probed first to detect its type, then the best library is selected:

  PDF type          Best library(ies)            Why
  ──────────────    ──────────────────────────   ─────────────────────────────
  Digital text      pymupdf4llm → PyMuPDF        Fast, structure-aware, popular
  Tables/forms      pdfplumber                   Best table extraction (PyPI #1)
  Mixed layout      markitdown → pymupdf4llm     Handles headings + tables + text
  Simple scan       pytesseract (vie+eng)        Lightweight, proven
  Complex scan      PaddleOCR                    Open-source, strong Vietnamese
  Layout-heavy doc  marker-pdf                   Highest-fidelity PDF→Markdown
  Encrypted/broken  pypdf fallback               Always available, no deps

Priority order (by GitHub stars / PyPI downloads as of 2025):
  1. PyMuPDF (fitz)   — 5k+ stars, fastest native extraction
  2. pdfplumber       — 6k+ stars, best for tables
  3. pymupdf4llm      — growing fast, LLM-optimised markdown
  4. pytesseract      — 5k+ stars, standard OCR bridge
  5. PaddleOCR        — 45k+ stars, best open-source Vietnamese OCR
  6. marker-pdf       — 19k+ stars, best PDF→Markdown quality
  7. ocrmypdf         — 13k+ stars, best for adding searchable text layer
  8. markitdown       — Microsoft, broad format support
  9. pypdf            — 8k+ stars, always available as final fallback
 10. docling          — IBM, strong structured extraction

Usage
-----
  .venv/Scripts/python.exe ocr_pdf_scan.py --input VBSTC_PORTAL/VBDEN26
  .venv/Scripts/python.exe ocr_pdf_scan.py --input ./pdfs --group
  .venv/Scripts/python.exe ocr_pdf_scan.py --input ./pdfs --resume
  .venv/Scripts/python.exe ocr_pdf_scan.py --input ./pdfs --workers 8
  .venv/Scripts/python.exe ocr_pdf_scan.py --input ./pdfs --mode advanced
  .venv/Scripts/python.exe ocr_pdf_scan.py --input file.pdf --verbose
"""

from __future__ import annotations

import argparse
import csv
import importlib.util
import io
import json
import logging
import os
import re
import shutil
import sys
import tempfile
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import asdict, dataclass
from pathlib import Path

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("ocr_pdf_scan")

# ---------------------------------------------------------------------------
# Load system config written by setup_ocr_system.py
# ---------------------------------------------------------------------------
_OCR_SYS_CFG = Path(__file__).absolute().parent / "ocr_system_config.json"


def _apply_system_config() -> None:
    if not _OCR_SYS_CFG.exists():
        return
    try:
        cfg = json.loads(_OCR_SYS_CFG.read_text(encoding="utf-8"))
        tess_cmd = cfg.get("tesseract_cmd", "")
        tessdata_prefix = cfg.get("tessdata_prefix", "")
        if tess_cmd and Path(tess_cmd).exists():
            os.environ.setdefault("TESSDATA_PREFIX", tessdata_prefix)
            os.environ["PATH"] = str(Path(tess_cmd).parent) + os.pathsep + os.environ.get("PATH", "")
            try:
                import pytesseract as _pt  # noqa
                _pt.pytesseract.tesseract_cmd = tess_cmd
            except ImportError:
                pass
    except Exception:
        pass


_apply_system_config()

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
MIN_TEXT_CHARS = 80          # fewer chars → treat page as empty / scanned
TABLE_DENSITY_THRESHOLD = 3  # avg tables per page above this = table-heavy PDF

# ---------------------------------------------------------------------------
# Availability probes (lazy, cached)
# ---------------------------------------------------------------------------
_AVAIL: dict[str, bool] = {}


def _has(module: str) -> bool:
    if module not in _AVAIL:
        _AVAIL[module] = importlib.util.find_spec(module) is not None
    return _AVAIL[module]


def _has_tesseract_binary() -> bool:
    return shutil.which("tesseract") is not None


def _has_ghostscript() -> bool:
    return any(shutil.which(x) for x in ("gswin64c", "gswin32c", "gs"))


# ---------------------------------------------------------------------------
# PDF type probe — decide what kind of PDF this is before choosing a library
# ---------------------------------------------------------------------------

@dataclass
class PdfProfile:
    pages: int = 0
    digital_pages: int = 0       # pages with embedded text
    scanned_pages: int = 0       # pages with little/no text (likely image)
    table_count: int = 0         # total detected tables
    avg_text_per_page: float = 0.0
    has_tables: bool = False
    is_scanned: bool = False      # majority of pages are images
    is_mixed: bool = False        # mix of digital + scanned pages
    is_digital: bool = False      # mostly embedded text
    is_encrypted: bool = False
    is_form: bool = False
    sample_text: str = ""         # first 500 chars of text found


def probe_pdf(pdf_path: Path) -> PdfProfile:
    """Quick structural probe using pdfplumber (preferred) or PyMuPDF."""
    prof = PdfProfile()
    try:
        # Try pdfplumber first — best for detecting tables
        if _has("pdfplumber"):
            import pdfplumber  # noqa
            with pdfplumber.open(str(pdf_path)) as pdf:
                prof.pages = len(pdf.pages)
                text_chars: list[int] = []
                for page in pdf.pages:
                    t = page.extract_text() or ""
                    text_chars.append(len(t.strip()))
                    tables = page.extract_tables() or []
                    prof.table_count += len(tables)
                    if not prof.sample_text and t.strip():
                        prof.sample_text = t.strip()[:500]
                if text_chars:
                    prof.avg_text_per_page = sum(text_chars) / len(text_chars)
                    prof.digital_pages = sum(1 for c in text_chars if c >= MIN_TEXT_CHARS)
                    prof.scanned_pages = prof.pages - prof.digital_pages

        elif _has("fitz"):
            import fitz  # noqa
            doc = fitz.open(str(pdf_path))
            prof.pages = len(doc)
            text_chars = []
            for page in doc:
                t = page.get_text("text") or ""
                text_chars.append(len(t.strip()))
                if not prof.sample_text and t.strip():
                    prof.sample_text = t.strip()[:500]
            doc.close()
            if text_chars:
                prof.avg_text_per_page = sum(text_chars) / len(text_chars)
                prof.digital_pages = sum(1 for c in text_chars if c >= MIN_TEXT_CHARS)
                prof.scanned_pages = prof.pages - prof.digital_pages

        elif _has("pypdf"):
            import pypdf  # noqa
            with open(pdf_path, "rb") as fh:
                reader = pypdf.PdfReader(fh)
                prof.pages = len(reader.pages)
                prof.is_encrypted = reader.is_encrypted
                text_chars = []
                for page in reader.pages:
                    t = page.extract_text() or ""
                    text_chars.append(len(t.strip()))
                    if not prof.sample_text and t.strip():
                        prof.sample_text = t.strip()[:500]
                if text_chars:
                    prof.avg_text_per_page = sum(text_chars) / len(text_chars)
                    prof.digital_pages = sum(1 for c in text_chars if c >= MIN_TEXT_CHARS)
                    prof.scanned_pages = prof.pages - prof.digital_pages

    except Exception:
        pass

    # Classify type
    if prof.pages > 0:
        scanned_ratio = prof.scanned_pages / prof.pages
        prof.is_scanned  = scanned_ratio >= 0.70
        prof.is_digital  = scanned_ratio <= 0.20
        prof.is_mixed    = not prof.is_scanned and not prof.is_digital
        prof.has_tables  = (prof.table_count / max(prof.pages, 1)) >= TABLE_DENSITY_THRESHOLD or prof.table_count >= 3

    return prof


# ---------------------------------------------------------------------------
# Extraction strategy — choose best library per PDF type
# ---------------------------------------------------------------------------

def _select_strategy(prof: PdfProfile, mode: str) -> list[str]:
    """
    Return ordered list of extraction methods to try for this PDF.
    mode: 'auto' | 'fast' | 'ocr' | 'advanced'
    """
    if mode == "advanced":
        # Force full stack including PaddleOCR + marker-pdf
        return ["marker", "paddleocr", "pymupdf4llm", "pdfplumber", "ocrmypdf", "pytesseract", "fitz", "pypdf"]

    if mode == "fast":
        # Only native/PDF tier — no OCR
        return ["pymupdf4llm", "pdfplumber", "fitz", "markitdown", "pypdf"]

    if mode == "ocr":
        # Force OCR path even for digital PDFs
        return ["ocrmypdf", "pytesseract", "paddleocr", "fitz", "pypdf"]

    # ── mode == 'auto' ─── smart selection ────────────────────────────────
    if prof.is_encrypted:
        return ["pypdf"]  # only option for encrypted

    if prof.is_digital and prof.has_tables:
        # Digital + tables: pdfplumber is king here
        return ["pdfplumber", "pymupdf4llm", "fitz", "markitdown", "pypdf"]

    if prof.is_digital and not prof.has_tables:
        # Clean digital text: pymupdf4llm gives best structured markdown
        return ["pymupdf4llm", "fitz", "markitdown", "pdfplumber", "pypdf"]

    if prof.is_mixed:
        # Mixed: try digital first, escalate to OCR for the scanned pages
        return ["pymupdf4llm", "pdfplumber", "ocrmypdf", "pytesseract", "paddleocr", "pypdf"]

    if prof.is_scanned:
        # Scanned — go straight to OCR, try best quality first
        if _has("paddleocr"):
            # PaddleOCR is best for Vietnamese scans (45k stars, very strong)
            return ["paddleocr", "ocrmypdf", "pytesseract", "marker", "pypdf"]
        elif _has_tesseract_binary():
            return ["ocrmypdf", "pytesseract", "paddleocr", "marker", "pypdf"]
        else:
            return ["marker", "paddleocr", "pytesseract", "pypdf"]

    # Unknown / fallback
    return ["pymupdf4llm", "pdfplumber", "fitz", "ocrmypdf", "pytesseract", "paddleocr", "pypdf"]


# ---------------------------------------------------------------------------
# Individual extraction functions
# ---------------------------------------------------------------------------

def _ext_pypdf(pdf_path: Path) -> tuple[str, str]:
    import pypdf  # noqa
    parts = []
    with open(pdf_path, "rb") as fh:
        reader = pypdf.PdfReader(fh)
        for page in reader.pages:
            parts.append(page.extract_text() or "")
    return "\n".join(parts), ""


def _ext_fitz(pdf_path: Path) -> tuple[str, str]:
    import fitz  # noqa
    doc = fitz.open(str(pdf_path))
    parts = [page.get_text("text") for page in doc]
    doc.close()
    return "\n".join(parts), ""


def _ext_pdfplumber(pdf_path: Path) -> tuple[str, str]:
    """pdfplumber: best for tables — extracts text AND table data as markdown."""
    import pdfplumber  # noqa
    text_parts, md_parts = [], []
    with pdfplumber.open(str(pdf_path)) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text() or ""
            text_parts.append(page_text)

            # Also extract tables as markdown
            tables = page.extract_tables() or []
            for table in tables:
                if not table:
                    continue
                # Convert table rows to markdown
                rows = []
                for i, row in enumerate(table):
                    cells = [str(c or "").replace("|", "\\|").replace("\n", " ") for c in row]
                    rows.append("| " + " | ".join(cells) + " |")
                    if i == 0:
                        rows.append("|" + "|".join(["---"] * len(row)) + "|")
                md_parts.append("\n".join(rows))

    text = "\n".join(text_parts)
    md = "\n\n".join(md_parts) if md_parts else ""
    return text, md


def _ext_pymupdf4llm(pdf_path: Path) -> tuple[str, str]:
    import pymupdf4llm  # noqa
    md = pymupdf4llm.to_markdown(str(pdf_path))
    return md, md


def _ext_markitdown(pdf_path: Path) -> tuple[str, str]:
    from markitdown import MarkItDown  # noqa
    converter = MarkItDown()
    result = converter.convert(str(pdf_path))
    md = result.text_content if result else ""
    return md, md


def _ext_ocrmypdf(pdf_path: Path, tmp_dir: Path) -> tuple[str, str]:
    import ocrmypdf  # noqa
    out_pdf = tmp_dir / (pdf_path.stem + "_ocr.pdf")
    ocrmypdf.ocr(
        str(pdf_path), str(out_pdf),
        language=["vie", "eng"],
        skip_text=True,
        progress_bar=False,
    )
    # Re-parse with pdfplumber (best for post-OCR tables) or fitz
    if _has("pdfplumber"):
        return _ext_pdfplumber(out_pdf)
    elif _has("fitz"):
        return _ext_fitz(out_pdf)
    else:
        return _ext_pypdf(out_pdf)


def _ext_pytesseract(pdf_path: Path, tmp_dir: Path) -> tuple[str, str]:
    import fitz  # noqa
    import pytesseract  # noqa
    from PIL import Image  # noqa
    doc = fitz.open(str(pdf_path))
    parts = []
    for page in doc:
        pix = page.get_pixmap(dpi=200)
        # Use BytesIO to avoid disk I/O — faster for large PDFs
        img_bytes = pix.tobytes("png")
        img = Image.open(io.BytesIO(img_bytes))
        t = pytesseract.image_to_string(img, lang="vie+eng")
        parts.append(t)
        img.close()
    doc.close()
    return "\n".join(parts), ""


def _ext_paddleocr(pdf_path: Path, tmp_dir: Path) -> tuple[str, str]:
    """PaddleOCR — 45k GitHub stars, best open-source Vietnamese OCR."""
    from paddleocr import PaddleOCR  # noqa
    import fitz  # noqa
    import numpy as np  # noqa
    from PIL import Image  # noqa

    # Initialise once (suppress verbose logs)
    ocr_engine = PaddleOCR(
        use_angle_cls=True,
        lang="ch",          # 'ch' model supports Vietnamese + Chinese + English
        show_log=False,
        use_gpu=False,      # auto-detect; set True if GPU available
    )

    doc = fitz.open(str(pdf_path))
    parts = []
    for page in doc:
        pix = page.get_pixmap(dpi=200)
        img_bytes = pix.tobytes("png")
        img = Image.open(io.BytesIO(img_bytes))
        img_array = np.array(img)
        result = ocr_engine.ocr(img_array, cls=True)
        page_text = ""
        if result and result[0]:
            page_text = "\n".join(
                line[1][0]
                for block in result
                for line in (block or [])
                if line and len(line) > 1
            )
        parts.append(page_text)
    doc.close()
    return "\n".join(parts), ""


def _ext_marker(pdf_path: Path) -> tuple[str, str]:
    """marker-pdf — 19k stars, highest-fidelity PDF→Markdown."""
    from marker.converters.pdf import PdfConverter  # noqa
    from marker.models import create_model_dict  # noqa
    from marker.output import text_from_rendered  # noqa
    converter = PdfConverter(artifact_dict=create_model_dict())
    rendered = converter(str(pdf_path))
    md, _, _ = text_from_rendered(rendered)
    return md, md


# ---------------------------------------------------------------------------
# Dispatcher
# ---------------------------------------------------------------------------
_EXTRACTORS = {
    "pypdf":       lambda p, t: _ext_pypdf(p),
    "fitz":        lambda p, t: _ext_fitz(p),
    "pdfplumber":  lambda p, t: _ext_pdfplumber(p),
    "pymupdf4llm": lambda p, t: _ext_pymupdf4llm(p),
    "markitdown":  lambda p, t: _ext_markitdown(p),
    "ocrmypdf":    lambda p, t: _ext_ocrmypdf(p, t),
    "pytesseract": lambda p, t: _ext_pytesseract(p, t),
    "paddleocr":   lambda p, t: _ext_paddleocr(p, t),
    "marker":      lambda p, t: _ext_marker(p),
}

# Which extractors need which libraries to be present
_REQUIRES: dict[str, list[str]] = {
    "pypdf":       ["pypdf"],
    "fitz":        ["fitz"],
    "pdfplumber":  ["pdfplumber"],
    "pymupdf4llm": ["pymupdf4llm"],
    "markitdown":  ["markitdown"],
    "ocrmypdf":    ["ocrmypdf", "fitz"],
    "pytesseract": ["pytesseract", "fitz"],
    "paddleocr":   ["paddleocr", "fitz"],
    "marker":      ["marker"],
}


def _extractor_available(name: str) -> bool:
    if name in ("ocrmypdf", "pytesseract") and not _has_tesseract_binary():
        return False
    return all(_has(lib) for lib in _REQUIRES.get(name, []))


# ---------------------------------------------------------------------------
# Per-file processor
# ---------------------------------------------------------------------------

@dataclass
class FileResult:
    path: str
    stem: str
    pages: int = 0
    pdf_type: str = ""           # digital / scanned / mixed / unknown
    has_tables: bool = False
    strategy_used: str = ""      # extractor that succeeded
    strategy_tried: str = ""     # all extractors tried (comma-separated)
    char_count: int = 0
    has_text: bool = False
    has_markdown: bool = False
    elapsed_sec: float = 0.0
    error: str = ""
    skipped: bool = False


def _process_single(
    pdf_path_str: str,
    output_dir_str: str,
    mode: str,
) -> FileResult:
    pdf_path = Path(pdf_path_str)
    output_dir = Path(output_dir_str)
    text_dir = output_dir / "text"
    md_dir   = output_dir / "md"
    meta_dir = output_dir / "meta"
    for d in (text_dir, md_dir, meta_dir):
        d.mkdir(parents=True, exist_ok=True)

    stem   = pdf_path.stem
    result = FileResult(path=pdf_path_str, stem=stem)
    t0     = time.monotonic()

    try:
        # 1. Probe the PDF
        prof = probe_pdf(pdf_path)
        result.pages      = prof.pages
        result.has_tables = prof.has_tables
        result.pdf_type   = (
            "scanned"  if prof.is_scanned  else
            "mixed"    if prof.is_mixed    else
            "digital"  if prof.is_digital  else
            "unknown"
        )

        # 2. Select strategy
        strategy = _select_strategy(prof, mode)
        tried, text, md, used = [], "", "", ""
        tmp_dir = Path(tempfile.mkdtemp(prefix="ocr_scan_"))

        try:
            for extractor in strategy:
                if not _extractor_available(extractor):
                    continue
                tried.append(extractor)
                try:
                    t, m = _EXTRACTORS[extractor](pdf_path, tmp_dir)
                    if t and len(t.strip()) >= MIN_TEXT_CHARS:
                        text, md, used = t, m, extractor
                        break
                    elif t and len(t.strip()) > len(text.strip()):
                        # Keep best so far even if thin
                        text, md, used = t, m, extractor
                except Exception as exc:
                    log.debug("Extractor %s failed for %s: %s", extractor, pdf_path.name, exc)
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

        result.strategy_tried = ",".join(tried)
        result.strategy_used  = used or "none"

        # 3. Write outputs
        (text_dir / f"{stem}.txt").write_text(text or "", encoding="utf-8")
        if md:
            (md_dir / f"{stem}.md").write_text(md, encoding="utf-8")

        result.char_count  = len((text or "").strip())
        result.has_text    = result.char_count >= MIN_TEXT_CHARS
        result.has_markdown= bool(md)

        meta = {
            "path": pdf_path_str, "stem": stem, "pages": prof.pages,
            "pdf_type": result.pdf_type,
            "has_tables": prof.has_tables,
            "table_count": prof.table_count,
            "avg_text_per_page": round(prof.avg_text_per_page, 1),
            "digital_pages": prof.digital_pages, "scanned_pages": prof.scanned_pages,
            "strategy_used": result.strategy_used,
            "strategy_tried": result.strategy_tried,
            "char_count": result.char_count,
            "has_text": result.has_text,
            "has_markdown": result.has_markdown,
        }
        (meta_dir / f"{stem}.json").write_text(
            json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    except Exception as exc:
        result.error = str(exc)
        log.error("Error processing %s: %s", pdf_path.name, exc)

    result.elapsed_sec = round(time.monotonic() - t0, 2)
    return result


# ---------------------------------------------------------------------------
# Checkpoint
# ---------------------------------------------------------------------------

def _load_checkpoint(output_dir: Path) -> set[str]:
    cp = output_dir / "checkpoint.json"
    if cp.exists():
        try:
            return set(json.loads(cp.read_text(encoding="utf-8")).get("done", []))
        except Exception:
            pass
    return set()


def _save_checkpoint(output_dir: Path, done: set[str]) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    (output_dir / "checkpoint.json").write_text(
        json.dumps({"done": sorted(done)}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


# ---------------------------------------------------------------------------
# Grouping
# ---------------------------------------------------------------------------
_STOPWORDS = {
    "và","của","trong","là","về","các","có","được","để","với","cho","theo",
    "từ","tại","khi","đã","sẽ","một","này","những","không","như","trên",
    "bởi","vì","nên","thì","mà","hay","the","of","and","to","in","a","is",
    "for","on","with","that","this","are","was","were","be","have","has",
}


def _top_keywords(text: str, n: int = 8) -> list[str]:
    words = re.findall(r"\b[\w\-]{3,}\b", text.lower())
    freq: dict[str, int] = {}
    for w in words:
        if w not in _STOPWORDS and not w.isdigit():
            freq[w] = freq.get(w, 0) + 1
    return [w for w, _ in sorted(freq.items(), key=lambda x: -x[1])[:n]]


def _build_groups(results: list[FileResult], output_dir: Path) -> dict[str, list[str]]:
    text_dir = output_dir / "text"
    kw_map: dict[str, list[str]] = {}
    for r in results:
        if not r.has_text:
            continue
        txt = text_dir / f"{r.stem}.txt"
        if not txt.exists():
            continue
        for kw in _top_keywords(txt.read_text(encoding="utf-8", errors="replace"), n=5):
            kw_map.setdefault(kw, []).append(r.stem)
    groups = {kw: stems for kw, stems in kw_map.items() if len(stems) >= 2}
    return dict(sorted(groups.items(), key=lambda x: -len(x[1])))


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------

def _write_report(results: list[FileResult], output_dir: Path) -> None:
    report_path = output_dir / "report.csv"
    fields = list(FileResult.__dataclass_fields__.keys())
    with open(report_path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields)
        writer.writeheader()
        for r in results:
            writer.writerow(asdict(r))
    log.info("Report: %s", report_path)


# ---------------------------------------------------------------------------
# Scanner
# ---------------------------------------------------------------------------

def scan(
    input_path: Path,
    output_dir: Path,
    *,
    workers: int = 4,
    mode: str = "auto",
    resume: bool = False,
    do_group: bool = False,
) -> list[FileResult]:
    output_dir.mkdir(parents=True, exist_ok=True)

    pdf_files = [input_path] if input_path.is_file() else sorted(input_path.rglob("*.pdf"))
    if not pdf_files:
        log.warning("No PDF files found in: %s", input_path)
        return []

    log.info("Found %d PDFs | mode=%s", len(pdf_files), mode)

    done_stems: set[str] = _load_checkpoint(output_dir) if resume else set()
    if done_stems:
        log.info("Resuming: %d already done", len(done_stems))

    pending = [p for p in pdf_files if p.stem not in done_stems]
    results: list[FileResult] = [
        FileResult(path=str(p), stem=p.stem, skipped=True)
        for p in pdf_files if p.stem in done_stems
    ]

    if not pending:
        log.info("Nothing new to process.")
        _write_report(results, output_dir)
        return results

    # Probe available libraries
    avail = [name for name in _EXTRACTORS if _extractor_available(name)]
    log.info("Available extractors: %s", ", ".join(avail))

    effective_workers = min(workers, len(pending))
    if effective_workers <= 1:
        for pdf_path in pending:
            r = _process_single(str(pdf_path), str(output_dir), mode)
            done_stems.add(r.stem)
            _save_checkpoint(output_dir, done_stems)
            _log_result(r)
            results.append(r)
    else:
        log.info("Workers: %d", effective_workers)
        with ProcessPoolExecutor(max_workers=effective_workers) as pool:
            futures = {
                pool.submit(_process_single, str(p), str(output_dir), mode): p
                for p in pending
            }
            for future in as_completed(futures):
                try:
                    r = future.result()
                except Exception as exc:
                    p = futures[future]
                    r = FileResult(path=str(p), stem=p.stem, error=str(exc))
                done_stems.add(r.stem)
                _save_checkpoint(output_dir, done_stems)
                _log_result(r)
                results.append(r)

    _write_report(results, output_dir)

    # Summary
    processed = [r for r in results if not r.skipped]
    ok = sum(1 for r in processed if r.has_text)
    errors = sum(1 for r in processed if r.error)
    by_type: dict[str, int] = {}
    by_strat: dict[str, int] = {}
    for r in processed:
        by_type[r.pdf_type] = by_type.get(r.pdf_type, 0) + 1
        if r.strategy_used:
            by_strat[r.strategy_used] = by_strat.get(r.strategy_used, 0) + 1

    log.info(
        "Done: %d/%d with text | %d errors | types: %s | extractors: %s",
        ok, len(processed), errors,
        " ".join(f"{k}={v}" for k, v in sorted(by_type.items())),
        " ".join(f"{k}={v}" for k, v in sorted(by_strat.items())),
    )

    if do_group:
        log.info("Building keyword groups ...")
        groups = _build_groups(results, output_dir)
        groups_path = output_dir / "groups.json"
        groups_path.write_text(json.dumps(groups, ensure_ascii=False, indent=2), encoding="utf-8")
        log.info("Groups: %s (%d groups)", groups_path, len(groups))

    return results


def _log_result(r: FileResult) -> None:
    status = "FAIL" if r.error else ("OK  " if r.has_text else "THIN")
    log.info(
        "  %s  %-40s  type=%-8s  extractor=%-12s  chars=%-6d  pages=%d  (%.1fs)",
        status, r.stem[:40], r.pdf_type, r.strategy_used,
        r.char_count, r.pages, r.elapsed_sec,
    )
    if r.error:
        log.error("       -> %s", r.error)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main() -> int:
    global MIN_TEXT_CHARS
    p = argparse.ArgumentParser(
        description="STC VB Den - smart OCR / PDF scanner",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("--input",   "-i", required=True, help="PDF file or folder.")
    p.add_argument("--output",  "-o", default="ocr_output", help="Output directory (default: ./ocr_output).")
    p.add_argument("--mode",    "-m",
                   choices=["auto", "fast", "ocr", "advanced"],
                   default="auto",
                   help="auto=smart routing | fast=no OCR | ocr=force OCR | advanced=PaddleOCR+marker")
    p.add_argument("--workers", "-w", type=int, default=4, help="Parallel workers (default: 4).")
    p.add_argument("--resume",        action="store_true", help="Skip already-processed files.")
    p.add_argument("--group",         action="store_true", help="Build keyword groups after scan.")
    p.add_argument("--min-chars",     type=int, default=MIN_TEXT_CHARS)
    p.add_argument("--verbose", "-v", action="store_true", help="DEBUG logging.")
    args = p.parse_args()

    MIN_TEXT_CHARS = args.min_chars

    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)

    input_path = Path(args.input).expanduser()
    if not input_path.exists():
        log.error("Input not found: %s", input_path)
        return 1

    output_dir = Path(args.output).expanduser()
    log.info("=== STC VB Den OCR Scanner ===")
    log.info("Input  : %s", input_path)
    log.info("Output : %s", output_dir)
    log.info("Mode   : %s", args.mode)
    log.info("Workers: %d", args.workers)

    avail = [n for n in _EXTRACTORS if _extractor_available(n)]
    missing = [n for n in _EXTRACTORS if not _extractor_available(n)]
    log.info("Extractors ready   : %s", ", ".join(avail) if avail else "(none)")
    if missing:
        log.info("Extractors missing : %s", ", ".join(missing))

    try:
        scan(
            input_path=input_path,
            output_dir=output_dir,
            workers=args.workers,
            mode=args.mode,
            resume=args.resume,
            do_group=args.group,
        )
    except KeyboardInterrupt:
        log.warning("Interrupted. Partial results saved to %s", output_dir)
        return 130

    return 0


if __name__ == "__main__":
    sys.exit(main())
