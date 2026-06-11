import argparse
import csv
import hashlib
import json
import os
import re
import shutil
import unicodedata
import warnings
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from agency_normalization import agency_abbr_for_rules as shared_agency_abbr_for_rules
from agency_normalization import agency_match_key as shared_agency_match_key
from agency_normalization import canonical_agency_from_document_text as shared_canonical_agency_from_document_text
from agency_normalization import canonical_agency_from_signer_hint as shared_canonical_agency_from_signer_hint
from agency_normalization import canonical_agency_from_symbol as shared_canonical_agency_from_symbol
from agency_normalization import canonical_agency_name as shared_canonical_agency_name
from agency_normalization import detect_known_agency as shared_detect_known_agency
from agency_normalization import plain_ascii_text as shared_plain_ascii_text
from agency_normalization import preferred_agency_folder_name as shared_preferred_agency_folder_name
from agency_normalization import resolve_agency_name as shared_resolve_agency_name
from agency_normalization import looks_like_private_party_name as shared_looks_like_private_party_name

RECORD_KEY_RE = re.compile(r"^(?P<symbol>.+?)_(?P<so_den>\d+)_(?P<day>\d{2}\.\d{2})(?:_|$)")
SHORT_RECORD_KEY_RE = re.compile(r"^(?P<symbol>.+?)_(?P<so_den>\d+)(?:_|$)")
TARGET_DIR_RECORD_KEY_RE = re.compile(
    r"^(?P<symbol>.+?)_(?:(?:.+?)_)?(?P<so_den>\d+)_(?P<day>\d{2}\.\d{2})(?:_|$)"
)
TARGET_DIR_SHORT_RECORD_KEY_RE = re.compile(
    r"^(?P<symbol>.+?)_(?:(?:.+?)_)?(?P<so_den>\d+)(?:_\d{2}\.\d{2})?(?:_|$)"
)
RUNTIME_RULES_FILES = ("runtime_rules.txt", "runtime_rules.jsonc")
DEFAULT_SHORT_PATH_RULES = {
    "agency_folder_max_len": 80,
    "compact_folder_max_len": 36,
    "compact_file_max_len": 24,
    "compact_symbol_max_len": 26,
    "ultra_compact_root_name": "__short",
}
DEFAULT_DOWNLOAD_NAMING_RULES = {
    "folder_template": "{Symbol}_{SoDen}_{DayMonth}",
    "file_template": "{Symbol}_{FileTitle}",
    "folder_max_len": 70,
    "file_max_len": 220,
    "trimmed_title_max_words": 5,
    "trimmed_title_max_len": 35,
    "file_title_max_words": 16,
    "file_title_max_len": 140,
    "symbol_max_len": 80,
    "so_den_max_len": 12,
    "agency_file_max_len": 100,
}
UNRELIABLE_AGENCY_FOLDER_NAMES = {
    "UNKNOWN",
    "SHORT",
    "__SHORT",
    "CAN XAC MINH CO QUAN BAN HANH",
}


def safe_int(value: object, default: int) -> int:
    try:
        return int(value)
    except Exception:
        return default


def strip_jsonc_comments(text: str) -> str:
    text = re.sub(r"/\*.*?\*/", "", text, flags=re.DOTALL)
    lines = []
    for line in text.splitlines():
        in_string = False
        escaped = False
        cut_at = None
        for idx, ch in enumerate(line):
            if escaped:
                escaped = False
                continue
            if ch == "\\":
                escaped = True
                continue
            if ch == '"':
                in_string = not in_string
                continue
            if not in_string and line[idx : idx + 2] == "//":
                cut_at = idx
                break
        lines.append(line[:cut_at] if cut_at is not None else line)
    return "\n".join(lines)


def load_runtime_rules() -> dict:
    script_dir = Path(__file__).resolve().parent
    for filename in RUNTIME_RULES_FILES:
        path = script_dir / filename
        if not path.exists():
            continue
        try:
            payload = json.loads(strip_jsonc_comments(path.read_text(encoding="utf-8")))
            return payload if isinstance(payload, dict) else {}
        except Exception:
            continue
    return {}


def download_naming_rules() -> dict:
    rules = dict(DEFAULT_DOWNLOAD_NAMING_RULES)
    loaded = load_runtime_rules().get("download_naming", {})
    if isinstance(loaded, dict):
        rules.update(loaded)
    return rules


class RuleFormatDict(dict):
    def __missing__(self, key: str) -> str:
        return ""


def safe_filename(raw: str, max_len: int = 120) -> str:
    if raw is None:
        return ""
    text = unicodedata.normalize("NFKC", str(raw)).replace("đ", "d").replace("Đ", "D")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", text)
    text = "".join(
        ch for ch in text if ch.isalnum() or ch.isspace() or ch in {"-", "_", ".", "(", ")", ","}
    )
    text = re.sub(r"\s+", " ", text).strip()
    text = text.strip(" ._-")
    return text[:max_len]


def short_name_piece(raw: str, max_words: int = 5, max_len: int = 35) -> str:
    text = safe_filename(raw, max_len=max_len * 3)
    if not text:
        return ""
    parts = text.split()
    if len(parts) > max_words:
        text = " ".join(parts[:max_words])
    return text[:max_len].strip(" ._-")


def safe_symbol_component(raw: str, max_len: int = 80) -> str:
    text = unicodedata.normalize("NFKC", str(raw or "")).strip()
    text = text.replace("/", "-").replace("\\", "-").replace(":", "-")
    text = re.sub(r"\s+", " ", text)
    text = safe_filename(text, max_len=max_len)
    return text


def compose_name(*parts: str, max_len: int, sep: str = "_") -> str:
    text = sep.join(str(part).strip(" _.-") for part in parts if str(part or "").strip(" _.-"))
    text = re.sub(rf"{re.escape(sep)}+", sep, text).strip(" _.-")
    return text[:max_len].strip(" _.-")


def record_day_month(record_id: str) -> str:
    parts = str(record_id or "").split(".")
    if len(parts) >= 5 and parts[-1].upper() == "VBDEN":
        month = parts[1]
        day = parts[2]
        if month.isdigit() and day.isdigit():
            return f"{int(day):02d}.{int(month):02d}"
    return ""


def normalize_day_month(day_text: str, month_text: str) -> str:
    if not (str(day_text).isdigit() and str(month_text).isdigit()):
        return ""
    day = int(day_text)
    month = int(month_text)
    if not (1 <= day <= 31 and 1 <= month <= 12):
        return ""
    return f"{day:02d}.{month:02d}"


def record_day_month_from_data(data: dict) -> str:
    for key in ("ngay_den_col", "ngay_den", "row_ngay_den", "Ngày đến", "ngày đến"):
        value = str(data.get(key, "") or "")
        match = re.search(r"(?<!\d)(\d{1,2})[./-](\d{1,2})(?:[./-]\d{2,4})?(?!\d)", value)
        if match:
            day_month = normalize_day_month(match.group(1), match.group(2))
            if day_month:
                return day_month
    for key in ("file_path", "bundle_file_path"):
        value = str(data.get(key, "") or "")
        if not value:
            continue
        path_value = Path(value)
        for part in (path_value.parent.name, path_value.name):
            match = RECORD_KEY_RE.match(part)
            if match:
                day_text, month_text = match.group("day").split(".")
                day_month = normalize_day_month(day_text, month_text)
                if day_month:
                    return day_month
    for key in ("saved_filename", "file_path", "bundle_saved_filename", "bundle_file_path"):
        matches = re.findall(r"(?<!\d)(\d{2})\.(\d{2})(?!\d)", str(data.get(key, "") or ""))
        valid_matches = [normalize_day_month(day_text, month_text) for day_text, month_text in matches]
        valid_matches = [item for item in valid_matches if item]
        if valid_matches:
            return valid_matches[-1]
    return record_day_month(data.get("record_id", ""))


def render_name_template(template: object, tokens: dict, *, max_len: int, fallback: str) -> str:
    raw_template = str(template or "").strip() or fallback
    try:
        rendered = raw_template.format_map(RuleFormatDict(tokens))
    except Exception:
        rendered = raw_template
    rendered = re.sub(r"\s+", " ", rendered).strip()
    rendered = re.sub(r"[_-]{2,}", "_", rendered)
    rendered = rendered.strip(" ._-")
    rendered = safe_filename(rendered, max_len=max_len)
    return rendered or fallback


def build_naming_tokens(data: dict, rules: dict | None = None) -> dict:
    rules = rules or download_naming_rules()
    title_max_words = max(1, safe_int(rules.get("trimmed_title_max_words"), 5))
    title_max_len = max(8, safe_int(rules.get("trimmed_title_max_len"), 35))
    file_title_max_words = max(1, safe_int(rules.get("file_title_max_words"), 16))
    file_title_max_len = max(8, safe_int(rules.get("file_title_max_len"), 140))
    symbol_max_len = max(8, safe_int(rules.get("symbol_max_len"), 80))
    so_den_max_len = max(4, safe_int(rules.get("so_den_max_len"), 12))
    agency_max_len = max(20, safe_int(rules.get("agency_file_max_len"), 100))

    resolved_symbol = data.get("so_ky_hieu", "")
    agency = agency_folder_display_name(
        shared_resolve_agency_name(data.get("agency", ""), resolved_symbol),
        resolved_symbol,
    )
    if not agency or agency == "UNKNOWN":
        agency = (
            canonical_agency_from_symbol(resolved_symbol)
            or canonical_agency_name(data.get("agency", ""))
            or str(data.get("agency", "") or "").strip()
        )

    return {
        "RecordID": safe_filename(data.get("record_id", ""), max_len=60),
        "SoDen": safe_filename(data.get("so_den", ""), max_len=so_den_max_len),
        "Symbol": safe_symbol_component(resolved_symbol, max_len=symbol_max_len),
        "TrimmedTitle": short_name_piece(
            data.get("trich_yeu", ""),
            max_words=title_max_words,
            max_len=title_max_len,
        ),
        "FileTitle": short_name_piece(
            data.get("trich_yeu", ""),
            max_words=file_title_max_words,
            max_len=file_title_max_len,
        ),
        "Agency": safe_filename(agency, max_len=agency_max_len),
        "AgencyAbbr": safe_filename(agency_abbr_for_rules(agency), max_len=40),
        "DayMonth": record_day_month_from_data(data),
    }


def build_full_folder_name(data: dict) -> str:
    rules = download_naming_rules()
    folder_max_len = max(12, safe_int(rules.get("folder_max_len"), 70))
    tokens = build_naming_tokens(data, rules)
    fallback = compose_name(
        tokens.get("Symbol", ""),
        tokens.get("SoDen", ""),
        tokens.get("DayMonth", ""),
        max_len=folder_max_len,
    )
    return render_name_template(
        rules.get("folder_template"),
        tokens,
        max_len=folder_max_len,
        fallback=fallback or "document",
    )


def build_full_file_name(data: dict, suffix: str) -> str:
    rules = download_naming_rules()
    file_max_len = max(8, safe_int(rules.get("file_max_len"), 220))
    tokens = build_naming_tokens(data, rules)
    fallback = compose_name(
        tokens.get("Symbol", ""),
        tokens.get("FileTitle", ""),
        max_len=file_max_len,
    )
    base = render_name_template(
        rules.get("file_template"),
        tokens,
        max_len=file_max_len,
        fallback=fallback or "document",
    )
    return f"{base}{suffix}"


def path_safe_file_name(folder: Path, base_name: str, suffix: str, limit: int = 240) -> str:
    suffix = suffix or ".pdf"
    base = safe_filename(Path(base_name).stem, max_len=220)
    budget = max(8, min(220, limit - len(str(folder.resolve())) - 1 - len(suffix) - 8))
    if len(base) <= budget:
        return f"{base or 'document'}{suffix}"
    sep = "_" if "_" in base else "-"
    parts = [part.strip(" ._-") for part in base.split(sep) if part.strip(" ._-")]
    if sep == "_" and len(parts) >= 3:
        prefix = parts[0]
        agency = parts[-1]
        title = sep.join(parts[1:-1]).strip(" ._-")
        available = budget - len(prefix) - 2
        if available >= 12:
            agency_budget = min(len(agency), max(4, available // 3)) if agency else 0
            agency_piece = safe_filename(agency, max_len=agency_budget).strip(" ._-") if agency_budget else ""
            title_budget = max(8, available - (len(agency_piece) + (1 if agency_piece else 0)))
            title_piece = safe_filename(title, max_len=title_budget).strip(" ._-")
            candidate = sep.join(piece for piece in (prefix, title_piece, agency_piece) if piece)
            if len(candidate) <= budget:
                return f"{candidate}{suffix}"
        if available >= 8:
            title_piece = safe_filename(title, max_len=available).strip(" ._-")
            candidate = sep.join(piece for piece in (prefix, title_piece) if piece)
            if len(candidate) <= budget:
                return f"{candidate}{suffix}"
    if sep == "_" and len(parts) >= 2:
        prefix = parts[0]
        title = sep.join(parts[1:]).strip(" ._-")
        available = budget - len(prefix) - 1
        if available >= 8:
            title_piece = safe_filename(title, max_len=available).strip(" ._-")
            candidate = sep.join(piece for piece in (prefix, title_piece) if piece)
            if len(candidate) <= budget:
                return f"{candidate}{suffix}"
    if len(parts) >= 3:
        prefix = parts[0]
        tail = sep.join(parts[-2:])
        middle = sep.join(parts[1:-2])
        middle_budget = budget - len(prefix) - len(tail) - 2
        if middle_budget >= 8:
            middle = safe_filename(middle, max_len=middle_budget).strip(" ._-")
            return f"{prefix}{sep}{middle}{sep}{tail}".strip(" ._-")[:budget] + suffix
        tail_budget = max(4, budget - len(prefix) - 1)
        tail = safe_filename(tail, max_len=tail_budget).strip(" ._-")
        return f"{prefix}{sep}{tail}".strip(" ._-")[:budget] + suffix
    return f"{base[:budget].strip(' ._-') or 'document'}{suffix}"


def agency_abbr_for_rules(name: object) -> str:
    return shared_agency_abbr_for_rules(name)


def plain_ascii_text(raw: object) -> str:
    return shared_plain_ascii_text(raw)


def agency_match_key(raw: object) -> str:
    return shared_agency_match_key(raw)


def detect_known_agency(raw: object) -> str:
    return shared_detect_known_agency(raw)


def canonical_agency_name(raw: object) -> str:
    return shared_canonical_agency_name(raw)


def canonical_agency_from_document_text(raw: object) -> str:
    return shared_canonical_agency_from_document_text(raw)


def canonical_agency_from_signer_hint(raw: object) -> str:
    return shared_canonical_agency_from_signer_hint(raw)


def canonical_agency_from_symbol(raw: object) -> str:
    return shared_canonical_agency_from_symbol(raw)


def shorten_probe_text(raw: object, limit: int = 140) -> str:
    text = re.sub(r"\s+", " ", plain_ascii_text(raw)).strip()
    if len(text) <= limit:
        return text
    return f"{text[:limit].rstrip()}..."


def agency_folder_display_name(name: object, symbol: object = "") -> str:
    preferred = shared_preferred_agency_folder_name(name, symbol)
    if preferred:
        return preferred
    canonical = canonical_agency_name(name)
    return canonical or "UNKNOWN"


def is_reliable_agency_evidence(raw: object) -> bool:
    text = str(raw or "").strip()
    if not text:
        return False
    upper = plain_ascii_text(text).upper()
    if text.startswith("__") or upper in UNRELIABLE_AGENCY_FOLDER_NAMES:
        return False
    if shared_detect_known_agency(text):
        return True
    if shared_looks_like_private_party_name(text):
        return True
    tokens = re.findall(r"[A-Za-z]+", plain_ascii_text(text))
    return len(tokens) >= 2


def normalize_reliable_agency_evidence(raw: object, symbol: object = "") -> str:
    text = str(raw or "").strip()
    if not is_reliable_agency_evidence(text):
        return ""
    if shared_detect_known_agency(text):
        return agency_folder_display_name(shared_resolve_agency_name(text, symbol), symbol)
    return agency_folder_display_name(text, symbol)


def top_level_dir_name(file_path: Path, root: Path) -> str:
    try:
        return file_path.relative_to(root).parts[0]
    except Exception:
        parent = file_path.parent.parent
        return parent.name if parent != root else ""


def _open_pdf_reader(path: Path):
    last_error: Exception | None = None
    for module_name in ("pypdf", "PyPDF2"):
        try:
            if module_name == "pypdf":
                from pypdf import PdfReader
            else:
                from PyPDF2 import PdfReader
            return PdfReader(str(path))
        except Exception as exc:
            last_error = exc
    if last_error:
        raise last_error
    raise RuntimeError("No PDF reader backend is available.")


def probe_pdf_text(path: Path) -> str:
    text = ""
    try:
        reader = _open_pdf_reader(path)
        pages = reader.pages[: min(2, len(reader.pages))]
        text = " ".join((page.extract_text() or "") for page in pages)
    except Exception:
        text = ""

    normalized = re.sub(r"\s+", " ", text).strip()
    if len(plain_ascii_text(normalized)) >= 80:
        return normalized

    try:
        import fitz  # type: ignore

        with fitz.open(str(path)) as doc:
            fitz_text: list[str] = []
            for index in range(min(2, doc.page_count)):
                fitz_text.append(doc.load_page(index).get_text("text") or "")
        fitz_normalized = re.sub(r"\s+", " ", " ".join(fitz_text)).strip()
        if len(plain_ascii_text(fitz_normalized)) > len(plain_ascii_text(normalized)):
            return fitz_normalized
    except Exception:
        pass

    return normalized


def probe_pdf_signature_subjects(path: Path) -> list[str]:
    try:
        from cryptography.hazmat.primitives.serialization import pkcs7
    except Exception:
        return []
    try:
        reader = _open_pdf_reader(path)
        fields = reader.get_fields() or {}
    except Exception:
        return []
    subjects: list[str] = []
    for field in fields.values():
        if not isinstance(field, dict):
            continue
        if str(field.get("/FT", "")) != "/Sig":
            continue
        value = field.get("/V")
        raw = value.get("/Contents") if hasattr(value, "get") else None
        if not raw and hasattr(field, "get"):
            raw = field.get("/Contents")
        if not raw:
            continue
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                certs = pkcs7.load_der_pkcs7_certificates(bytes(raw))
        except Exception:
            continue
        for cert in certs:
            try:
                subjects.append(cert.subject.rfc4514_string())
            except Exception:
                continue
    return subjects


def probe_docx_text(path: Path) -> str:
    try:
        from docx import Document

        doc = Document(str(path))
        texts: list[str] = []
        for paragraph in doc.paragraphs[:40]:
            value = str(paragraph.text or "").strip()
            if value:
                texts.append(value)
        return re.sub(r"\s+", " ", " ".join(texts)).strip()
    except Exception:
        return ""


def add_agency_evidence(
    evidence: list[dict],
    *,
    source: str,
    agency: str,
    strength: int,
    detail: str,
) -> None:
    agency = agency_folder_display_name(agency)
    if not agency or agency == "UNKNOWN":
        return
    normalized_detail = shorten_probe_text(detail)
    for item in evidence:
        if item["source"] == source and item["agency"] == agency and item["detail"] == normalized_detail:
            if strength > item["strength"]:
                item["strength"] = strength
            return
    evidence.append(
        {
            "source": source,
            "agency": agency,
            "strength": int(strength),
            "detail": normalized_detail,
        }
    )


def infer_agency_for_record(data: dict, file_path: Path, root: Path) -> dict:
    evidence: list[dict] = []
    current_agency_folder = top_level_dir_name(file_path, root)

    manifest_raw_agency = str(data.get("agency", "") or "")
    if is_reliable_agency_evidence(manifest_raw_agency):
        add_agency_evidence(
            evidence,
            source="manifest_agency",
            agency=normalize_reliable_agency_evidence(manifest_raw_agency, data.get("so_ky_hieu", "")),
            strength=3,
            detail=manifest_raw_agency,
        )
    add_agency_evidence(
        evidence,
        source="symbol",
        agency=canonical_agency_from_symbol(data.get("so_ky_hieu", "")),
        strength=6,
        detail=str(data.get("so_ky_hieu", "") or ""),
    )
    add_agency_evidence(
        evidence,
        source="saved_filename",
        agency=canonical_agency_from_symbol(data.get("saved_filename", "")),
        strength=4,
        detail=str(data.get("saved_filename", "") or ""),
    )
    if is_reliable_agency_evidence(current_agency_folder):
        add_agency_evidence(
            evidence,
            source="current_folder",
            agency=normalize_reliable_agency_evidence(current_agency_folder, data.get("so_ky_hieu", "")),
            strength=2,
            detail=current_agency_folder,
        )
    add_agency_evidence(
        evidence,
        source="parent_path",
        agency=detect_known_agency(str(file_path.parent.parent)),
        strength=1,
        detail=str(file_path.parent.parent),
    )

    suffix = file_path.suffix.lower()
    if suffix == ".pdf":
        text_probe = probe_pdf_text(file_path)
        signer_hint = canonical_agency_from_signer_hint(text_probe)
        add_agency_evidence(
            evidence,
            source="pdf_signer_hint",
            agency=signer_hint,
            strength=11,
            detail=text_probe,
        )
        add_agency_evidence(
            evidence,
            source="pdf_text",
            agency=canonical_agency_from_document_text(text_probe),
            strength=6,
            detail=text_probe,
        )
        for subject in probe_pdf_signature_subjects(file_path):
            add_agency_evidence(
                evidence,
                source="pdf_signature",
                agency=detect_known_agency(subject) or canonical_agency_from_symbol(subject),
                strength=4,
                detail=subject,
            )
    elif suffix == ".docx":
        docx_text = probe_docx_text(file_path)
        add_agency_evidence(
            evidence,
            source="docx_text",
            agency=canonical_agency_from_document_text(docx_text),
            strength=6,
            detail=docx_text,
        )

    scores: dict[str, int] = defaultdict(int)
    grouped: dict[str, list[dict]] = defaultdict(list)
    for item in evidence:
        scores[item["agency"]] += int(item["strength"])
        grouped[item["agency"]].append(item)

    ordered = sorted(scores.items(), key=lambda pair: (-pair[1], -len(grouped[pair[0]]), pair[0]))
    manifest_agency = "UNKNOWN"
    if is_reliable_agency_evidence(manifest_raw_agency):
        manifest_agency = normalize_reliable_agency_evidence(manifest_raw_agency, data.get("so_ky_hieu", ""))
    current_folder_agency = "UNKNOWN"
    if is_reliable_agency_evidence(current_agency_folder):
        current_folder_agency = normalize_reliable_agency_evidence(current_agency_folder, data.get("so_ky_hieu", ""))
    fallback_agency = manifest_agency if manifest_agency != "UNKNOWN" else current_folder_agency
    best_agency = ordered[0][0] if ordered else fallback_agency
    best_score = ordered[0][1] if ordered else 0
    second_score = ordered[1][1] if len(ordered) > 1 else 0

    non_path_sources = {
        item["source"]
        for item in grouped.get(best_agency, [])
        if item["source"] not in {"manifest_agency", "current_folder", "parent_path"}
    }
    document_support_sources = {
        item["source"]
        for item in grouped.get(best_agency, [])
        if item["source"] in {"pdf_signer_hint", "pdf_text", "docx_text", "pdf_signature"}
    }
    document_support_score = sum(
        int(item["strength"])
        for item in grouped.get(best_agency, [])
        if item["source"] in {"pdf_signer_hint", "pdf_text", "docx_text", "pdf_signature"}
    )
    document_override = bool(
        (
            "pdf_signer_hint" in document_support_sources
            and document_support_score >= 10
            and bool(shared_detect_known_agency(best_agency))
        )
        or (
            {"pdf_text", "docx_text"} & document_support_sources
            and "pdf_signature" in document_support_sources
            and document_support_score >= 10
        )
    )
    conflicting = [
        item
        for item in evidence
        if item["agency"] != best_agency and item["source"] not in {"current_folder", "parent_path"}
    ]
    override_manifest = bool(
        manifest_agency and manifest_agency != "UNKNOWN" and best_agency and best_agency != manifest_agency
    )

    confident = False
    if best_agency:
        if not override_manifest:
            confident = best_score >= 3
        else:
            confident = (
                len(non_path_sources) >= 2
                and best_score >= 7
                and second_score <= max(2, best_score - 3)
            )
            if {"pdf_text", "docx_text"} & non_path_sources and {"symbol", "saved_filename"} & non_path_sources:
                confident = True
            if document_override:
                confident = True
            if (
                "pdf_signer_hint" in non_path_sources
                and bool(shared_detect_known_agency(best_agency))
                and best_score >= 10
            ):
                confident = True
            if conflicting and second_score >= max(3, best_score - 2) and not document_override:
                confident = False

    selected_agency = best_agency or fallback_agency or "UNKNOWN"
    if not confident and override_manifest and fallback_agency:
        selected_agency = fallback_agency

    return {
        "selected_agency": selected_agency,
        "best_agency": best_agency,
        "best_score": best_score,
        "second_score": second_score,
        "move_allowed": confident or not override_manifest,
        "ambiguous": bool(override_manifest and not confident),
        "manifest_agency": manifest_agency,
        "current_folder_agency": current_folder_agency,
        "scores": dict(ordered),
        "evidence": evidence,
    }


def infer_agency_from_hash_peers(
    file_path: Path,
    digest: str,
    files_by_hash: dict[str, list[Path]],
    root: Path,
) -> dict:
    peer_evidence: list[dict] = []
    for peer in files_by_hash.get(digest, []):
        try:
            if peer.resolve() == file_path.resolve():
                continue
        except Exception:
            if str(peer) == str(file_path):
                continue
        agency_folder = top_level_dir_name(peer, root)
        if not is_reliable_agency_evidence(agency_folder):
            continue
        agency = normalize_reliable_agency_evidence(agency_folder, "")
        if not agency or agency == "UNKNOWN":
            continue
        peer_evidence.append({"agency": agency, "path": str(peer)})
    if not peer_evidence:
        return {"selected_agency": "", "evidence": []}
    agencies = sorted({item["agency"] for item in peer_evidence})
    if len(agencies) != 1:
        return {"selected_agency": "", "evidence": peer_evidence}
    return {"selected_agency": agencies[0], "evidence": peer_evidence}


def build_compact_target(root: Path, data: dict, suffix: str) -> dict:
    naming_rules = load_runtime_rules().get("download_naming", {})
    short_rules = dict(DEFAULT_SHORT_PATH_RULES)
    if isinstance(naming_rules, dict):
        short_rules.update(naming_rules)
    agency_max_len = max(8, safe_int(short_rules.get("agency_folder_max_len"), 24))
    compact_folder_max_len = max(12, safe_int(short_rules.get("compact_folder_max_len"), 36))
    compact_file_max_len = max(8, safe_int(short_rules.get("compact_file_max_len"), 24))
    compact_symbol_max_len = max(8, safe_int(short_rules.get("compact_symbol_max_len"), 26))
    ultra_compact_root_name = (
        safe_filename(short_rules.get("ultra_compact_root_name", "__short"), max_len=24) or "__short"
    )

    symbol = safe_symbol_component(data.get("so_ky_hieu", ""), max_len=compact_symbol_max_len)
    so_den = safe_filename(data.get("so_den", ""), max_len=12)
    day_month = record_day_month_from_data(data)
    agency_abbr = agency_abbr_for_rules(data.get("agency", ""))

    agency = agency_folder_display_name(data.get("agency", ""))
    agency_folder = safe_filename(agency or "UNKNOWN", max_len=agency_max_len)
    compact_root = root / (agency_folder or "UNKNOWN")

    folder_variants = [
        compose_name(symbol, so_den, day_month, max_len=compact_folder_max_len),
        compose_name(symbol, so_den, max_len=max(16, compact_folder_max_len - 6)),
        compose_name(symbol, so_den, max_len=18),
        symbol,
        so_den,
        "document",
    ]
    file_variants = [
        compose_name(symbol, agency_abbr, day_month, max_len=compact_file_max_len, sep="-"),
        compose_name(symbol, agency_abbr, max_len=max(12, compact_file_max_len - 6), sep="-"),
        compose_name(symbol, day_month, max_len=max(10, compact_file_max_len - 8), sep="-"),
        symbol,
        agency_abbr,
        "document",
    ]

    compact_folder = "document"
    compact_file = "document"
    compact_target_dir = compact_root / compact_folder
    compact_target_file = compact_target_dir / f"{compact_file}{suffix}"
    for folder_candidate in folder_variants:
        folder_value = folder_candidate or "document"
        for file_candidate in file_variants:
            file_value = file_candidate or "document"
            candidate_dir = compact_root / folder_value
            candidate_file = candidate_dir / f"{file_value}{suffix}"
            compact_folder = folder_value
            compact_file = file_value
            compact_target_dir = candidate_dir
            compact_target_file = candidate_file
            if len(str(candidate_file)) < 245:
                break
        if len(str(compact_target_file)) < 245:
            break

    ultra_compact_symbol = safe_symbol_component(data.get("so_ky_hieu", ""), max_len=18)
    ultra_compact_base = compose_name(ultra_compact_symbol, so_den, day_month, max_len=22) or compact_file
    ultra_compact_dir = root / ultra_compact_root_name
    ultra_compact_file = ultra_compact_dir / f"{ultra_compact_base}{suffix}"

    return {
        "compact_target_dir": compact_target_dir,
        "compact_target_file": compact_target_file,
        "ultra_compact_dir": ultra_compact_dir,
        "ultra_compact_file": ultra_compact_file,
    }


def build_record_key(data: dict) -> str:
    symbol = safe_symbol_component(data.get("so_ky_hieu", ""), max_len=120)
    so_den = safe_filename(data.get("so_den", ""), max_len=16)
    day_month = record_day_month_from_data(data)
    if not (symbol and so_den and day_month):
        return ""
    return f"{symbol}_{so_den}_{day_month}"


def build_short_record_key(data: dict) -> str:
    symbol = safe_symbol_component(data.get("so_ky_hieu", ""), max_len=120)
    so_den = safe_filename(data.get("so_den", ""), max_len=16)
    if not (symbol and so_den):
        return ""
    return f"{symbol}_{so_den}"


def extract_record_key_from_name(name: str) -> str:
    text = Path(str(name or "")).name
    match = TARGET_DIR_RECORD_KEY_RE.match(text)
    if not match:
        match = RECORD_KEY_RE.match(text)
    if not match:
        return ""
    symbol = safe_symbol_component(match.group("symbol"), max_len=120)
    so_den = safe_filename(match.group("so_den"), max_len=16)
    day_month = match.group("day")
    if not (symbol and so_den and day_month):
        return ""
    return f"{symbol}_{so_den}_{day_month}"


def extract_short_record_key_from_name(name: str) -> str:
    text = Path(str(name or "")).name
    match = TARGET_DIR_SHORT_RECORD_KEY_RE.match(text)
    if not match:
        match = SHORT_RECORD_KEY_RE.match(text)
    if not match:
        return ""
    symbol = safe_symbol_component(match.group("symbol"), max_len=120)
    so_den = safe_filename(match.group("so_den"), max_len=16)
    if not (symbol and so_den):
        return ""
    return f"{symbol}_{so_den}"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem = path.stem
    suffix = path.suffix
    parent = path.parent
    index = 1
    while True:
        candidate = parent / f"{stem}_({index}){suffix}"
        if not candidate.exists():
            return candidate
        index += 1


def cleanup_empty_dirs(start_dir: Path, stop_dir: Path) -> None:
    current = start_dir
    stop_dir = stop_dir.resolve()
    while True:
        if current.resolve() == stop_dir:
            return
        try:
            current.rmdir()
        except Exception:
            return
        current = current.parent


def same_fs_path(left: Path, right: Path) -> bool:
    try:
        return os.path.normcase(str(left.resolve())) == os.path.normcase(str(right.resolve()))
    except Exception:
        return os.path.normcase(str(left)) == os.path.normcase(str(right))


def unique_temp_dir(path: Path) -> Path:
    candidate = path
    index = 1
    while candidate.exists():
        candidate = path.parent / f"{path.name}_{index}"
        index += 1
    return candidate


def prune_empty_tree(path: Path) -> bool:
    if not path.exists() or not path.is_dir():
        return False
    descendants = sorted(
        (item for item in path.rglob("*") if item.is_dir()),
        key=lambda item: len(item.parts),
        reverse=True,
    )
    removed_any = False
    for candidate in descendants + [path]:
        try:
            next(candidate.iterdir())
        except StopIteration:
            try:
                candidate.rmdir()
                removed_any = True
            except Exception:
                pass
        except Exception:
            continue
    if path.exists():
        try:
            has_files = any(item.is_file() for item in path.rglob("*"))
        except Exception:
            has_files = True
        if not has_files:
            try:
                shutil.rmtree(path)
                removed_any = True
            except Exception:
                pass
    return removed_any


def preferred_duplicate_keeper(paths: list[Path]) -> Path:
    def score(path: Path) -> tuple[int, int, int, str]:
        name = path.name
        penalty = 0
        if re.search(r"_\(\d+\)", name):
            penalty += 10
        if re.search(r"_(?:0\d|[2-9]\d?)_", name):
            penalty += 4
        if "(" in name or ")" in name:
            penalty += 2
        return (penalty, len(name), len(str(path)), name.lower())

    return sorted(paths, key=score)[0]


def cleanup_same_folder_duplicates(
    root: Path,
    *,
    apply: bool,
    report_rows: list[dict],
    summary: defaultdict,
) -> None:
    for folder in sorted(
        (
            item
            for item in root.rglob("*")
            if item.is_dir() and not is_ignored_layout_path(item, root)
        ),
        key=lambda item: str(item).lower(),
    ):
        files = [item for item in folder.iterdir() if item.is_file() and item.name != "_download_manifest.json"]
        if len(files) < 2:
            continue
        by_hash: dict[str, list[Path]] = defaultdict(list)
        for file_path in files:
            by_hash[sha256(file_path)].append(file_path)
        for digest, items in by_hash.items():
            if len(items) < 2:
                continue
            keeper = preferred_duplicate_keeper(items)
            for duplicate in items:
                if duplicate == keeper:
                    continue
                row_status = "same_folder_duplicate_cleanup_needed"
                if apply:
                    duplicate.unlink()
                    row_status = "same_folder_duplicate_removed"
                summary[row_status] += 1
                report_rows.append(
                    {
                        "status": row_status,
                        "manifest_path": str(folder / "_download_manifest.json"),
                        "file_path": str(duplicate),
                        "record_id": "",
                        "so_ky_hieu": "",
                        "target_dir": str(folder),
                        "target_file": str(keeper),
                        "sha256": digest,
                    }
                )
        if apply:
            prune_empty_tree(folder)


def find_same_hash_in_dir(target_dir: Path, digest: str, exclude: Path | None = None) -> list[Path]:
    if not target_dir.exists() or not target_dir.is_dir():
        return []
    matches: list[Path] = []
    for candidate in target_dir.iterdir():
        if not candidate.is_file() or candidate.name == "_download_manifest.json":
            continue
        if exclude is not None and candidate.resolve() == exclude.resolve():
            continue
        try:
            if sha256(candidate) == digest:
                matches.append(candidate)
        except Exception:
            continue
    return matches


def source_folder_has_non_manifest_files(folder: Path, excluded: set[Path] | None = None) -> bool:
    excluded = {path.resolve() for path in (excluded or set())}
    for item in folder.iterdir():
        if not item.is_file() or item.name == "_download_manifest.json":
            continue
        if item.resolve() in excluded:
            continue
        return True
    return False


def merge_top_level_directory(
    source_dir: Path,
    target_dir: Path,
    *,
    root: Path,
    apply: bool,
    report_rows: list[dict],
    summary: defaultdict,
) -> None:
    for child in sorted(source_dir.iterdir(), key=lambda item: (not item.is_dir(), item.name.lower())):
        destination = target_dir / child.name
        if child.is_dir():
            if destination.exists() and destination.is_dir():
                merge_top_level_directory(
                    child,
                    destination,
                    root=root,
                    apply=apply,
                    report_rows=report_rows,
                    summary=summary,
                )
                continue
            final_path = destination if not destination.exists() else unique_path(destination)
            row_status = "top_alias_dir_move_needed"
            if apply:
                target_dir.mkdir(parents=True, exist_ok=True)
                shutil.move(str(child), str(final_path))
                row_status = "top_alias_dir_moved"
            summary[row_status] += 1
            report_rows.append(
                {
                    "status": row_status,
                    "manifest_path": "",
                    "file_path": str(child),
                    "record_id": "",
                    "so_ky_hieu": "",
                    "target_dir": str(final_path.parent),
                    "target_file": str(final_path),
                }
            )
            continue

        if not destination.exists():
            row_status = "top_alias_file_move_needed"
            if apply:
                target_dir.mkdir(parents=True, exist_ok=True)
                shutil.move(str(child), str(destination))
                row_status = "top_alias_file_moved"
            summary[row_status] += 1
            report_rows.append(
                {
                    "status": row_status,
                    "manifest_path": "",
                    "file_path": str(child),
                    "record_id": "",
                    "so_ky_hieu": "",
                    "target_dir": str(target_dir),
                    "target_file": str(destination),
                }
            )
            continue

        if destination.is_file() and sha256(child) == sha256(destination):
            row_status = "top_alias_file_duplicate"
            if apply:
                child.unlink()
            summary[row_status] += 1
            report_rows.append(
                {
                    "status": row_status,
                    "manifest_path": "",
                    "file_path": str(child),
                    "record_id": "",
                    "so_ky_hieu": "",
                    "target_dir": str(target_dir),
                    "target_file": str(destination),
                }
            )
            continue

        renamed_destination = unique_path(destination)
        row_status = "top_alias_file_conflict_rename_needed"
        if apply:
            target_dir.mkdir(parents=True, exist_ok=True)
            shutil.move(str(child), str(renamed_destination))
            row_status = "top_alias_file_conflict_renamed"
        summary[row_status] += 1
        report_rows.append(
            {
                "status": row_status,
                "manifest_path": "",
                "file_path": str(child),
                "record_id": "",
                "so_ky_hieu": "",
                "target_dir": str(target_dir),
                "target_file": str(renamed_destination),
            }
        )

    if apply:
        cleanup_empty_dirs(source_dir, root)
        prune_empty_tree(source_dir)


def normalize_top_level_agency_dirs(
    root: Path,
    *,
    apply: bool,
    report_rows: list[dict],
    summary: defaultdict,
) -> None:
    for source_dir in sorted((item for item in root.iterdir() if item.is_dir()), key=lambda item: item.name.lower()):
        if source_dir.name.startswith("__"):
            continue
        hint_symbol = ""
        first_manifest = next(iter(sorted(source_dir.rglob("_download_manifest.json"))), None)
        if first_manifest is not None:
            hint_symbol = str(load_json(first_manifest).get("so_ky_hieu", "") or "")
        canonical_name = (
            safe_filename(normalize_reliable_agency_evidence(source_dir.name, hint_symbol), max_len=80)
            or source_dir.name
        )
        if canonical_name == source_dir.name:
            continue
        target_dir = root / canonical_name
        if source_dir.name != canonical_name and same_fs_path(source_dir, target_dir):
            row_status = "top_alias_folder_case_rename_needed"
            if not apply:
                summary[row_status] += 1
                report_rows.append(
                    {
                        "status": row_status,
                        "manifest_path": "",
                        "file_path": str(source_dir),
                        "record_id": "",
                        "so_ky_hieu": "",
                        "target_dir": str(target_dir),
                        "target_file": "",
                    }
                )
                continue

            temp_dir = unique_temp_dir(root / f"__case_rename__{canonical_name}")
            shutil.move(str(source_dir), str(temp_dir))
            shutil.move(str(temp_dir), str(target_dir))
            summary["top_alias_folder_case_renamed"] += 1
            report_rows.append(
                {
                    "status": "top_alias_folder_case_renamed",
                    "manifest_path": "",
                    "file_path": str(source_dir),
                    "record_id": "",
                    "so_ky_hieu": "",
                    "target_dir": str(target_dir),
                    "target_file": "",
                }
            )
            continue
        row_status = "top_alias_folder_merge_needed"
        if not apply:
            summary[row_status] += 1
            report_rows.append(
                {
                    "status": row_status,
                    "manifest_path": "",
                    "file_path": str(source_dir),
                    "record_id": "",
                    "so_ky_hieu": "",
                    "target_dir": str(target_dir),
                    "target_file": "",
                }
            )
            continue

        if not target_dir.exists():
            shutil.move(str(source_dir), str(target_dir))
            prune_empty_tree(source_dir)
            summary["top_alias_folder_renamed"] += 1
            report_rows.append(
                {
                    "status": "top_alias_folder_renamed",
                    "manifest_path": "",
                    "file_path": str(source_dir),
                    "record_id": "",
                    "so_ky_hieu": "",
                    "target_dir": str(target_dir),
                    "target_file": "",
                }
            )
            continue

        merge_top_level_directory(
            source_dir,
            target_dir,
            root=root,
            apply=True,
            report_rows=report_rows,
            summary=summary,
        )
        if prune_empty_tree(source_dir):
            summary["top_alias_empty_removed"] += 1
        summary["top_alias_folder_merged"] += 1
        report_rows.append(
            {
                "status": "top_alias_folder_merged",
                "manifest_path": "",
                "file_path": str(source_dir),
                "record_id": "",
                "so_ky_hieu": "",
                "target_dir": str(target_dir),
                "target_file": "",
            }
        )


def load_json(path: Path) -> dict:
    for encoding in ("utf-8", "utf-8-sig"):
        try:
            return json.loads(path.read_text(encoding=encoding))
        except Exception:
            continue
    return {}


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def is_ignored_layout_path(path: Path, root: Path) -> bool:
    try:
        rel_parts = path.resolve().relative_to(root.resolve()).parts
    except Exception:
        try:
            rel_parts = path.relative_to(root).parts
        except Exception:
            rel_parts = path.parts
    for part in rel_parts:
        if part.startswith("__quarantine_") or part.startswith("__case_rename__"):
            return True
    return False


def build_target_dir(root: Path, data: dict) -> Path:
    agency = safe_filename(
        agency_folder_display_name(data.get("agency", ""), data.get("so_ky_hieu", "")),
        max_len=80,
    ) or "UNKNOWN"
    folder_name = build_full_folder_name(data)
    return root / agency / folder_name


def collect_hash_conflicts(root: Path) -> tuple[dict[str, list[Path]], set[str]]:
    files_by_hash: dict[str, list[Path]] = defaultdict(list)
    for path in root.rglob("*"):
        if is_ignored_layout_path(path, root):
            continue
        if not path.is_file() or path.name == "_download_manifest.json":
            continue
        files_by_hash[sha256(path)].append(path)
    conflicts = {digest for digest, items in files_by_hash.items() if len(items) > 1}
    return files_by_hash, conflicts


def attachment_name_key(name: object) -> str:
    return Path(str(name or "")).name.casefold().strip()


def index_manifest_dirs(manifests: list[Path]) -> tuple[dict[str, list[Path]], dict[str, list[Path]], dict[str, list[Path]]]:
    by_key: dict[str, list[Path]] = defaultdict(list)
    by_short_key: dict[str, list[Path]] = defaultdict(list)
    by_attachment_name: dict[str, list[Path]] = defaultdict(list)
    for manifest_path in manifests:
        data = load_json(manifest_path)
        key = build_record_key(data)
        if key:
            by_key[key].append(manifest_path.parent)
        short_key = build_short_record_key(data)
        if short_key:
            by_short_key[short_key].append(manifest_path.parent)
        names = []
        saved_filename = str(data.get("saved_filename", "") or "").strip()
        if saved_filename:
            names.append(saved_filename)
        all_files = data.get("all_files", [])
        if isinstance(all_files, list):
            names.extend(str(item or "").strip() for item in all_files if str(item or "").strip())
        for name in names:
            by_attachment_name[attachment_name_key(name)].append(manifest_path.parent)
    return by_key, by_short_key, by_attachment_name


def attachment_files_for_dir(directory: Path) -> list[Path]:
    return sorted(path for path in directory.iterdir() if path.is_file() and path.name != "_download_manifest.json")


def move_attachment_files(source_dir: Path, target_dir: Path) -> list[Path]:
    moved: list[Path] = []
    for path in attachment_files_for_dir(source_dir):
        destination = unique_path(target_dir / path.name)
        shutil.move(str(path), str(destination))
        moved.append(destination)
    return moved


STALE_CONFLICT_AUDIT_STATUSES = {
    "Skipped (Existing artifact detected)",
    "Missing physical file",
}


def quarantine_manifest_dir(source_dir: Path, quarantine_root: Path) -> Path:
    quarantine_root.mkdir(parents=True, exist_ok=True)
    target_dir = unique_temp_dir(quarantine_root / source_dir.name)
    shutil.move(str(source_dir), str(target_dir))
    return target_dir


def manifest_resolved_agency_name(data: dict) -> str:
    return agency_folder_display_name(
        data.get("resolved_agency", "") or data.get("folder_agency", ""),
        data.get("so_ky_hieu", ""),
    )


def is_stale_conflict_audit_status(raw: object) -> bool:
    return str(raw or "").strip() in STALE_CONFLICT_AUDIT_STATUSES


def should_quarantine_manifest_agency_mismatch(data: dict, current_agency: str) -> bool:
    resolved_agency = manifest_resolved_agency_name(data)
    if not resolved_agency or resolved_agency == "UNKNOWN":
        return False
    if not current_agency or current_agency == "UNKNOWN":
        return False
    if resolved_agency == current_agency:
        return False
    return bool(
        is_stale_conflict_audit_status(data.get("audit_status", ""))
        or shared_looks_like_private_party_name(current_agency)
    )


def peer_matches_agency(peer_payloads: list[dict], expected_agency: str) -> bool:
    expected = str(expected_agency or "").strip()
    if not expected or expected == "UNKNOWN":
        return False
    for payload in peer_payloads:
        for raw_agency in (
            payload.get("resolved_agency", "") or payload.get("folder_agency", ""),
            payload.get("agency", ""),
        ):
            peer_agency = agency_folder_display_name(raw_agency, payload.get("so_ky_hieu", ""))
            if peer_agency and peer_agency != "UNKNOWN" and peer_agency == expected:
                return True
    return False


def refresh_manifest_payload(payload: dict, directory: Path, primary_file: Path, digest: str) -> None:
    payload["saved_filename"] = primary_file.name
    payload["file_path"] = str(primary_file)
    payload["file_sha256"] = digest
    current_files = attachment_files_for_dir(directory)
    payload["all_files"] = [path.name for path in current_files]
    payload["attachment_count"] = len(current_files)
    payload["download_path_formula"] = f'=HYPERLINK("{primary_file}", "Open File")'


def resolve_manifest_file_candidate(manifest_path: Path, data: dict, missing_file_path: Path) -> Path | None:
    directory = manifest_path.parent
    candidates: list[Path] = []
    saved_filename = str(data.get("saved_filename", "") or "").strip()
    if saved_filename:
        candidates.append(directory / saved_filename)
    if missing_file_path.name:
        candidates.append(directory / missing_file_path.name)
    attachment_files = attachment_files_for_dir(directory)
    if len(attachment_files) == 1:
        candidates.append(attachment_files[0])

    seen: set[str] = set()
    for candidate in candidates:
        candidate_text = str(candidate.resolve()) if candidate.exists() else str(candidate)
        if candidate_text in seen:
            continue
        seen.add(candidate_text)
        if candidate.exists() and candidate.is_file():
            return candidate
    return None


def consolidate_orphan_dirs(
    root: Path,
    manifest_dirs_by_key: dict[str, list[Path]],
    manifest_dirs_by_short_key: dict[str, list[Path]],
    manifest_dirs_by_attachment_name: dict[str, list[Path]],
    apply: bool,
    report_rows: list[dict],
    summary: defaultdict,
) -> None:
    orphan_dirs = sorted(
        path
        for path in root.rglob("*")
        if path.is_dir()
        and path != root
        and not is_ignored_layout_path(path, root)
        and not (path / "_download_manifest.json").exists()
        and attachment_files_for_dir(path)
    )

    for orphan_dir in orphan_dirs:
        files = attachment_files_for_dir(orphan_dir)
        keys = {extract_record_key_from_name(path.name) for path in files}
        keys.discard("")
        row = {
            "status": "",
            "record_id": "",
            "so_ky_hieu": "",
            "manifest_path": "",
            "file_path": "; ".join(str(path) for path in files),
            "target_dir": "",
            "target_file": "",
            "sha256": "",
        }

        short_keys = {extract_short_record_key_from_name(path.name) for path in files}
        short_keys.discard("")

        folder_key = extract_record_key_from_name(orphan_dir.name)
        folder_short_key = extract_short_record_key_from_name(orphan_dir.name)
        if len(keys) != 1 and folder_key:
            keys = {folder_key}
        if len(short_keys) != 1 and folder_short_key:
            short_keys = {folder_short_key}

        candidate_dirs: list[Path] = []
        if len(keys) == 1:
            candidate_dirs = manifest_dirs_by_key.get(next(iter(keys)), [])
        if not candidate_dirs and len(short_keys) == 1:
            candidate_dirs = manifest_dirs_by_short_key.get(next(iter(short_keys)), [])
        if not candidate_dirs:
            attachment_hits: dict[str, tuple[Path, int]] = {}
            for file_name_key in {attachment_name_key(path.name) for path in files}:
                for candidate in manifest_dirs_by_attachment_name.get(file_name_key, []):
                    resolved = str(candidate.resolve())
                    existing = attachment_hits.get(resolved)
                    if existing is None:
                        attachment_hits[resolved] = (candidate, 1)
                    else:
                        attachment_hits[resolved] = (existing[0], existing[1] + 1)
            if attachment_hits:
                max_hits = max(item[1] for item in attachment_hits.values())
                if max_hits == len(files):
                    candidate_dirs = [item[0] for item in attachment_hits.values() if item[1] == max_hits]
        if not candidate_dirs and len(keys) != 1 and len(short_keys) != 1:
            row["status"] = "orphan_dir_multi_key"
            summary["orphan_dir_multi_key"] += 1
            report_rows.append(row)
            continue

        unique_candidates = []
        seen = set()
        for candidate in candidate_dirs:
            resolved = str(candidate.resolve())
            if resolved in seen:
                continue
            seen.add(resolved)
            unique_candidates.append(candidate)

        if not unique_candidates:
            row["status"] = "orphan_dir_no_match"
            summary["orphan_dir_no_match"] += 1
            report_rows.append(row)
            continue

        if len(unique_candidates) > 1:
            row["status"] = "orphan_dir_ambiguous"
            row["target_dir"] = "; ".join(str(path) for path in unique_candidates)
            summary["orphan_dir_ambiguous"] += 1
            report_rows.append(row)
            continue

        target_dir = unique_candidates[0]
        if orphan_dir.resolve() == target_dir.resolve():
            continue

        moved_targets: list[str] = []
        for src in files:
            dest = unique_path(target_dir / src.name)
            moved_targets.append(str(dest))
            if apply:
                target_dir.mkdir(parents=True, exist_ok=True)
                shutil.move(str(src), str(dest))

        if apply:
            cleanup_empty_dirs(orphan_dir, root)
            row["status"] = "orphan_dir_moved"
            summary["orphan_dir_moved"] += 1
        else:
            row["status"] = "orphan_dir_move_needed"
            summary["orphan_dir_move_needed"] += 1

        row["target_dir"] = str(target_dir)
        row["target_file"] = "; ".join(moved_targets)
        report_rows.append(row)


def repair(
    root: Path,
    apply: bool,
    normalize_top_folders: bool = False,
    cleanup_redundant_duplicates: bool = False,
) -> dict:
    root = root.resolve()
    report_rows: list[dict] = []
    summary = defaultdict(int)
    redownload_queue_rows: list[dict] = []
    shortpath_queue_rows: list[dict] = []

    if normalize_top_folders:
        normalize_top_level_agency_dirs(
            root,
            apply=apply,
            report_rows=report_rows,
            summary=summary,
        )
    if cleanup_redundant_duplicates:
        cleanup_same_folder_duplicates(
            root,
            apply=apply,
            report_rows=report_rows,
            summary=summary,
        )

    manifests = sorted(
        path for path in root.rglob("_download_manifest.json") if not is_ignored_layout_path(path, root)
    )
    files_by_hash, conflict_hashes = collect_hash_conflicts(root)
    manifest_dirs_by_key, manifest_dirs_by_short_key, manifest_dirs_by_attachment_name = index_manifest_dirs(manifests)

    for manifest_path in manifests:
        data = load_json(manifest_path)
        file_path_text = str(data.get("file_path", "") or "").strip()
        if not file_path_text:
            summary["manifest_only"] += 1
            report_rows.append(
                {
                    "status": "manifest_only",
                    "manifest_path": str(manifest_path),
                    "file_path": "",
                    "record_id": data.get("record_id", ""),
                    "so_ky_hieu": data.get("so_ky_hieu", ""),
                }
            )
            continue
        file_path = Path(file_path_text)
        if not file_path.exists() or not file_path.is_file():
            recovered = resolve_manifest_file_candidate(manifest_path, data, file_path)
            if recovered is not None:
                file_path = recovered
                data = dict(data)
                data["file_path"] = str(file_path)
                data["saved_filename"] = file_path.name
            else:
                summary["missing_file"] += 1
                report_rows.append(
                    {
                        "status": "missing_file",
                        "manifest_path": str(manifest_path),
                        "file_path": str(file_path),
                        "record_id": data.get("record_id", ""),
                        "so_ky_hieu": data.get("so_ky_hieu", ""),
                    }
                )
                continue

        try:
            file_path = file_path.resolve()
        except Exception:
            file_path = Path(os.path.abspath(str(file_path)))

        digest = sha256(file_path)
        current_dir = file_path.parent
        current_top_folder = top_level_dir_name(file_path, root)
        record_agency = agency_folder_display_name(
            data.get("agency", "") or current_top_folder,
            data.get("so_ky_hieu", ""),
        )
        manifest_resolved_agency = manifest_resolved_agency_name(data)
        audit_status = str(data.get("audit_status", "") or "").strip()
        agency_inference = infer_agency_for_record(data, file_path, root)
        peer_agency_hint = infer_agency_from_hash_peers(file_path, digest, files_by_hash, root)
        if (
            peer_agency_hint.get("selected_agency")
            and agency_inference.get("selected_agency") in {"", "UNKNOWN"}
        ):
            selected_from_peer = peer_agency_hint["selected_agency"]
            agency_inference["selected_agency"] = selected_from_peer
            agency_inference["best_agency"] = selected_from_peer
            agency_inference["best_score"] = max(int(agency_inference.get("best_score", 0) or 0), 5)
            agency_inference["second_score"] = int(agency_inference.get("second_score", 0) or 0)
            scores = dict(agency_inference.get("scores", {}))
            scores[selected_from_peer] = max(int(scores.get(selected_from_peer, 0) or 0), 5)
            agency_inference["scores"] = scores
            for item in peer_agency_hint.get("evidence", []):
                add_agency_evidence(
                    agency_inference.setdefault("evidence", []),
                    source="hash_peer",
                    agency=selected_from_peer,
                    strength=5,
                    detail=item.get("path", ""),
                )
            agency_inference["move_allowed"] = True
            agency_inference["ambiguous"] = False
        effective_data = dict(data)
        if agency_inference.get("selected_agency"):
            effective_data["agency"] = agency_inference["selected_agency"]

        target_dir = build_target_dir(root, effective_data)
        target_name = path_safe_file_name(
            target_dir,
            build_full_file_name(effective_data, file_path.suffix),
            file_path.suffix,
        )
        target_file = target_dir / target_name
        target_manifest = target_dir / "_download_manifest.json"
        compact_target = build_compact_target(root, effective_data, file_path.suffix)

        row = {
            "record_id": data.get("record_id", ""),
            "so_ky_hieu": data.get("so_ky_hieu", ""),
            "so_den": data.get("so_den", ""),
            "agency": data.get("agency", ""),
            "agency_selected": agency_inference.get("selected_agency", ""),
            "agency_best": agency_inference.get("best_agency", ""),
            "agency_scores": json.dumps(agency_inference.get("scores", {}), ensure_ascii=False),
            "agency_evidence": json.dumps(agency_inference.get("evidence", []), ensure_ascii=False),
            "status": "",
            "manifest_path": str(manifest_path),
            "file_path": str(file_path),
            "target_dir": str(target_dir),
            "target_file": str(target_file),
            "sha256": digest,
            "manifest_resolved_agency": manifest_resolved_agency,
            "audit_status": audit_status,
            "quarantine_reason": "",
        }
        payload = dict(effective_data)
        payload["saved_filename"] = file_path.name
        payload["file_path"] = str(file_path)
        payload["file_sha256"] = digest
        manifest_refresh_needed = any(
            [
                str(data.get("file_path", "") or "") != str(file_path),
                str(data.get("saved_filename", "") or "") != file_path.name,
                str(data.get("agency", "") or "") != str(effective_data.get("agency", "") or ""),
            ]
        )

        selected_agency = str(agency_inference.get("selected_agency", "") or "")
        manifest_agency = str(agency_inference.get("manifest_agency", "") or "")
        current_folder_agency = str(agency_inference.get("current_folder_agency", "") or "")
        allow_selected_agency_rehome = bool(
            agency_inference.get("ambiguous")
            and selected_agency
            and selected_agency != "UNKNOWN"
            and (
                not is_reliable_agency_evidence(current_top_folder)
                or (
                    selected_agency == manifest_agency
                    and selected_agency != current_folder_agency
                    and shared_looks_like_private_party_name(selected_agency)
                )
            )
        )

        if agency_inference.get("ambiguous") and not allow_selected_agency_rehome:
            row["status"] = "agency_ambiguous"
            row["quarantine_reason"] = "agency_ambiguous"
            redownload_queue_rows.append(
                {
                    "priority": "high",
                    "reason": "agency_ambiguous",
                    "record_id": data.get("record_id", ""),
                    "so_den": data.get("so_den", ""),
                    "so_ky_hieu": data.get("so_ky_hieu", ""),
                    "agency": record_agency,
                    "manifest_path": str(manifest_path),
                    "current_file_path": str(file_path),
                    "conflict_sha256": digest,
                    "conflicting_paths": "",
                    "search_key": build_short_record_key(data),
                    "manifest_resolved_agency": manifest_resolved_agency,
                    "audit_status": audit_status,
                    "quarantine_reason": "agency_ambiguous",
                }
            )
            if apply and is_stale_conflict_audit_status(audit_status):
                quarantine_root = (
                    root
                    / "__quarantine_agency_ambiguous"
                    / safe_filename(record_agency, max_len=80)
                )
                original_parent = current_dir.parent
                quarantined_dir = quarantine_manifest_dir(current_dir, quarantine_root)
                row["status"] = "agency_ambiguous_quarantined"
                row["target_dir"] = str(quarantined_dir)
                row["target_file"] = str(quarantined_dir / file_path.name)
                summary["agency_ambiguous_quarantined"] += 1
                cleanup_empty_dirs(original_parent, root)
            else:
                summary["agency_ambiguous"] += 1
            report_rows.append(row)
            continue

        if should_quarantine_manifest_agency_mismatch(data, record_agency):
            row["status"] = "manifest_resolved_agency_mismatch"
            row["quarantine_reason"] = "manifest_resolved_agency_mismatch"
            redownload_queue_rows.append(
                {
                    "priority": "high",
                    "reason": "manifest_resolved_agency_mismatch",
                    "record_id": data.get("record_id", ""),
                    "so_den": data.get("so_den", ""),
                    "so_ky_hieu": data.get("so_ky_hieu", ""),
                    "agency": record_agency,
                    "manifest_path": str(manifest_path),
                    "current_file_path": str(file_path),
                    "conflict_sha256": digest,
                    "conflicting_paths": "",
                    "search_key": build_short_record_key(data),
                    "manifest_resolved_agency": manifest_resolved_agency,
                    "audit_status": audit_status,
                    "quarantine_reason": "manifest_resolved_agency_mismatch",
                }
            )
            if apply:
                quarantine_root = (
                    root
                    / "__quarantine_manifest_resolved_agency_mismatch"
                    / safe_filename(record_agency, max_len=80)
                )
                original_parent = current_dir.parent
                quarantined_dir = quarantine_manifest_dir(current_dir, quarantine_root)
                row["status"] = "manifest_resolved_agency_quarantined"
                row["target_dir"] = str(quarantined_dir)
                row["target_file"] = str(quarantined_dir / file_path.name)
                summary["manifest_resolved_agency_quarantined"] += 1
                cleanup_empty_dirs(original_parent, root)
            else:
                summary["manifest_resolved_agency_mismatch"] += 1
            report_rows.append(row)
            continue

        target_dir_same_hash_files = find_same_hash_in_dir(target_dir, digest, exclude=file_path)
        if target_dir_same_hash_files:
            row["target_file"] = str(target_file)
            row["status"] = "target_dir_same_hash_duplicate_cleanup_needed"
            if apply:
                keeper = preferred_duplicate_keeper(target_dir_same_hash_files)
                final_keeper = keeper
                if target_file.exists():
                    try:
                        if sha256(target_file) == digest:
                            final_keeper = target_file
                    except Exception:
                        pass
                else:
                    shutil.move(str(keeper), str(target_file))
                    final_keeper = target_file

                seen_duplicates: set[str] = set()
                for duplicate in [file_path, *target_dir_same_hash_files]:
                    duplicate_resolved = str(duplicate.resolve())
                    if duplicate_resolved == str(final_keeper.resolve()) or duplicate_resolved in seen_duplicates:
                        continue
                    seen_duplicates.add(duplicate_resolved)
                    if duplicate.exists():
                        try:
                            duplicate.unlink()
                        except Exception:
                            pass

                if current_dir.resolve() != target_dir.resolve():
                    move_attachment_files(current_dir, target_dir)

                keeper_payload = dict(effective_data)
                refresh_manifest_payload(keeper_payload, target_dir, final_keeper, digest)
                write_json(target_manifest, keeper_payload)
                if manifest_path.exists() and manifest_path.resolve() != target_manifest.resolve():
                    try:
                        manifest_path.unlink()
                    except Exception:
                        pass
                cleanup_empty_dirs(current_dir, root)
                cleanup_empty_dirs(target_dir, root)
                row["target_file"] = str(final_keeper)
                row["status"] = "target_dir_same_hash_duplicate_removed"
                summary["target_dir_same_hash_duplicate_removed"] += 1
            else:
                summary["target_dir_same_hash_duplicate_cleanup_needed"] += 1
            report_rows.append(row)
            continue

        if digest in conflict_hashes:
            current_identity = (
                str(data.get("so_den", "") or "").strip(),
                str(data.get("so_ky_hieu", "") or "").strip(),
            )
            current_agency = agency_folder_display_name(
                data.get("agency", "") or current_top_folder,
                data.get("so_ky_hieu", ""),
            )
            peer_paths: list[str] = []
            peer_payloads: list[dict] = []
            cross_record_conflict = False
            for peer in files_by_hash.get(digest, []):
                try:
                    if peer.resolve() == file_path.resolve():
                        continue
                except Exception:
                    if str(peer) == str(file_path):
                        continue
                peer_manifest = load_json(peer.parent / "_download_manifest.json")
                peer_identity = (
                    str(peer_manifest.get("so_den", "") or "").strip(),
                    str(peer_manifest.get("so_ky_hieu", "") or "").strip(),
                )
                peer_agency = agency_folder_display_name(
                    peer_manifest.get("agency", ""),
                    peer_manifest.get("so_ky_hieu", ""),
                )
                peer_payloads.append(peer_manifest)
                peer_paths.append(str(peer))
                if peer_identity != current_identity or peer_agency != current_agency:
                    cross_record_conflict = True

            if cross_record_conflict:
                row["status"] = "same_hash_cross_record_conflict"
                summary["same_hash_cross_record_conflict"] += 1
                quarantine_reason = ""
                if (
                    selected_agency
                    and current_agency
                    and selected_agency != current_agency
                    and not agency_inference.get("ambiguous")
                ):
                    quarantine_reason = "selected_agency_cross_record_conflict"
                elif is_stale_conflict_audit_status(audit_status):
                    quarantine_reason = "stale_artifact_cross_record_conflict"
                elif (
                    manifest_resolved_agency
                    and current_agency
                    and manifest_resolved_agency != current_agency
                    and peer_matches_agency(peer_payloads, manifest_resolved_agency)
                ):
                    quarantine_reason = "manifest_resolved_agency_cross_record_conflict"
                else:
                    current_symbol_agency = agency_folder_display_name(
                        canonical_agency_from_symbol(data.get("so_ky_hieu", "")),
                        data.get("so_ky_hieu", ""),
                    )
                    if current_symbol_agency and current_symbol_agency != "UNKNOWN":
                        for peer_payload in peer_payloads:
                            peer_symbol_agency = agency_folder_display_name(
                                canonical_agency_from_symbol(peer_payload.get("so_ky_hieu", "")),
                                peer_payload.get("so_ky_hieu", ""),
                            )
                            if (
                                peer_symbol_agency
                                and peer_symbol_agency != "UNKNOWN"
                                and peer_symbol_agency != current_symbol_agency
                            ):
                                quarantine_reason = "symbol_agency_cross_record_conflict"
                                break
                    elif current_agency and current_agency != "UNKNOWN":
                        for peer_payload in peer_payloads:
                            peer_symbol_agency = agency_folder_display_name(
                                canonical_agency_from_symbol(peer_payload.get("so_ky_hieu", "")),
                                peer_payload.get("so_ky_hieu", ""),
                            )
                            if (
                                peer_symbol_agency
                                and peer_symbol_agency != "UNKNOWN"
                                and peer_symbol_agency != current_agency
                            ):
                                quarantine_reason = "peer_symbol_agency_cross_record_conflict"
                                break
                row["quarantine_reason"] = quarantine_reason
                redownload_queue_rows.append(
                    {
                        "priority": "high",
                        "reason": "same_hash_cross_record_conflict",
                        "record_id": data.get("record_id", ""),
                        "so_den": data.get("so_den", ""),
                        "so_ky_hieu": data.get("so_ky_hieu", ""),
                        "agency": current_agency,
                        "manifest_path": str(manifest_path),
                        "current_file_path": str(file_path),
                        "conflict_sha256": digest,
                        "conflicting_paths": json.dumps(peer_paths, ensure_ascii=False),
                        "search_key": build_short_record_key(data),
                        "manifest_resolved_agency": manifest_resolved_agency,
                        "audit_status": audit_status,
                        "quarantine_reason": quarantine_reason,
                    }
                )
                if apply and quarantine_reason:
                    quarantine_root = (
                        root
                        / "__quarantine_cross_record_conflict"
                        / safe_filename(current_agency, max_len=80)
                    )
                    original_parent = current_dir.parent
                    quarantined_dir = quarantine_manifest_dir(current_dir, quarantine_root)
                    row["status"] = "same_hash_cross_record_quarantined"
                    row["target_dir"] = str(quarantined_dir)
                    row["target_file"] = str(quarantined_dir / file_path.name)
                    summary["same_hash_cross_record_quarantined"] += 1
                    summary[f"same_hash_cross_record_quarantine__{quarantine_reason}"] += 1
                    cleanup_empty_dirs(original_parent, root)
                report_rows.append(row)
                continue

            summary["same_hash_elsewhere_nonblocking"] += 1

        compact_target_file = compact_target["compact_target_file"]
        compact_target_manifest = compact_target_file.parent / "_download_manifest.json"
        ultra_compact_file = compact_target["ultra_compact_file"]
        ultra_compact_manifest = ultra_compact_file.parent / "_download_manifest.json"

        compact_matches_current = (
            current_dir == compact_target_file.parent and file_path.name == compact_target_file.name
        )
        ultra_compact_matches_current = (
            current_dir == ultra_compact_file.parent and file_path.name == ultra_compact_file.name
        )
        prefer_full_target_over_ultra_compact = bool(
            ultra_compact_matches_current
            and is_reliable_agency_evidence(agency_inference.get("selected_agency", ""))
            and len(str(compact_target_file)) < 245
        )

        if compact_matches_current or (ultra_compact_matches_current and not prefer_full_target_over_ultra_compact):
            expected_manifest = compact_target_manifest if compact_matches_current else ultra_compact_manifest
            if manifest_path.resolve() != expected_manifest.resolve() and expected_manifest.exists():
                row["status"] = "stale_manifest_move_needed"
                if apply:
                    try:
                        manifest_path.unlink()
                    except Exception:
                        pass
                    cleanup_empty_dirs(manifest_path.parent, root)
                    row["status"] = "stale_manifest_removed"
                    summary["stale_manifest_removed"] += 1
                else:
                    summary["stale_manifest_move_needed"] += 1
                report_rows.append(row)
                continue

            row["status"] = "already_compact_canonical"
            if apply and manifest_refresh_needed:
                write_json(expected_manifest, payload)
                row["status"] = "already_compact_canonical_manifest_refreshed"
                summary["already_compact_canonical_manifest_refreshed"] += 1
            else:
                summary["already_compact_canonical"] += 1
            report_rows.append(row)
            continue

        if (
            current_dir == target_dir
            and file_path.name == target_name
            and manifest_path.resolve() != target_manifest.resolve()
            and target_manifest.exists()
        ):
            row["status"] = "stale_manifest_move_needed"
            if apply:
                try:
                    manifest_path.unlink()
                except Exception:
                    pass
                cleanup_empty_dirs(manifest_path.parent, root)
                row["status"] = "stale_manifest_removed"
                summary["stale_manifest_removed"] += 1
            else:
                summary["stale_manifest_move_needed"] += 1
            report_rows.append(row)
            continue

        if current_dir == target_dir and manifest_path == target_manifest and file_path.name == target_name:
            row["status"] = "already_canonical"
            if apply and manifest_refresh_needed:
                refresh_manifest_payload(payload, target_dir, file_path, digest)
                write_json(target_manifest, payload)
                row["status"] = "already_canonical_manifest_refreshed"
                summary["already_canonical_manifest_refreshed"] += 1
            else:
                summary["already_canonical"] += 1
            report_rows.append(row)
            continue

        if len(str(target_file)) >= 245:
            row["status"] = "target_too_long"
            summary["target_too_long"] += 1
            compact_target_file = compact_target["compact_target_file"]
            ultra_compact_file = compact_target["ultra_compact_file"]
            recommendation = "compact_path"
            recommended_path = compact_target_file
            if len(str(compact_target_file)) >= 245:
                recommendation = "ultra_compact_path"
                recommended_path = ultra_compact_file
            shortpath_queue_rows.append(
                {
                    "priority": "medium",
                    "reason": "target_too_long",
                    "record_id": data.get("record_id", ""),
                    "so_den": data.get("so_den", ""),
                    "so_ky_hieu": data.get("so_ky_hieu", ""),
                    "agency": effective_data.get("agency", ""),
                    "manifest_path": str(manifest_path),
                    "current_file_path": str(file_path),
                    "current_abs_len": len(str(file_path.resolve())),
                    "canonical_target_file": str(target_file),
                    "canonical_abs_len": len(str(target_file)),
                    "recommended_mode": recommendation,
                    "recommended_target_file": str(recommended_path),
                    "recommended_abs_len": len(str(recommended_path)),
                }
            )
            if apply and len(str(recommended_path)) < 245:
                final_target = unique_path(recommended_path) if file_path.resolve() != recommended_path.resolve() else recommended_path
                row["target_file"] = str(final_target)
                final_target.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(file_path), str(final_target))
                if current_dir.resolve() != final_target.parent.resolve():
                    move_attachment_files(current_dir, final_target.parent)
                refresh_manifest_payload(payload, final_target.parent, final_target, digest)
                short_target_manifest = final_target.parent / "_download_manifest.json"
                write_json(short_target_manifest, payload)
                if manifest_path.exists() and manifest_path.resolve() != short_target_manifest.resolve():
                    try:
                        manifest_path.unlink()
                    except Exception:
                        pass
                cleanup_empty_dirs(current_dir, root)
                row["status"] = "shortpath_moved"
                summary["shortpath_moved"] += 1
            report_rows.append(row)
            continue

        final_target = unique_path(target_file) if file_path.resolve() != target_file.resolve() else target_file
        row["target_file"] = str(final_target)
        row_status = "rename_needed" if current_dir.resolve() == final_target.parent.resolve() else "move_needed"
        row["status"] = row_status

        if apply:
            final_target.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(file_path), str(final_target))
            if current_dir.resolve() != final_target.parent.resolve():
                move_attachment_files(current_dir, final_target.parent)
            refresh_manifest_payload(payload, final_target.parent, final_target, digest)
            write_json(target_manifest, payload)
            if manifest_path.exists() and manifest_path.resolve() != target_manifest.resolve():
                try:
                    manifest_path.unlink()
                except Exception:
                    pass
            cleanup_empty_dirs(current_dir, root)
            row["status"] = "renamed" if row_status == "rename_needed" else "moved"
            summary[row["status"]] += 1
        else:
            summary[row_status] += 1
        report_rows.append(row)

    consolidate_orphan_dirs(
        root,
        manifest_dirs_by_key,
        manifest_dirs_by_short_key,
        manifest_dirs_by_attachment_name,
        apply,
        report_rows,
        summary,
    )

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report_dir = root.parent.parent.parent / "logs"
    report_dir.mkdir(parents=True, exist_ok=True)
    csv_path = report_dir / f"download_layout_repair_{stamp}.csv"
    json_path = report_dir / f"download_layout_repair_{stamp}.json"

    with csv_path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "status",
                "record_id",
                "so_den",
                "so_ky_hieu",
                "agency",
                "agency_selected",
                "agency_best",
                "agency_scores",
                "agency_evidence",
                "manifest_path",
                "file_path",
                "target_dir",
                "target_file",
                "sha256",
                "manifest_resolved_agency",
                "audit_status",
                "quarantine_reason",
            ],
        )
        writer.writeheader()
        writer.writerows(report_rows)

    json_path.write_text(
        json.dumps(
            {
                "root": str(root),
                "apply": apply,
                "summary": dict(summary),
                "report_csv": str(csv_path),
                "redownload_queue_count": len(redownload_queue_rows),
                "shortpath_queue_count": len(shortpath_queue_rows),
                "rows": report_rows[:5000],
                "conflict_groups": {
                    digest: [str(path) for path in items]
                    for digest, items in files_by_hash.items()
                    if len(items) > 1
                },
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    redownload_csv = report_dir / f"download_redownload_queue_{stamp}.csv"
    redownload_json = report_dir / f"download_redownload_queue_{stamp}.json"
    with redownload_csv.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "priority",
                "reason",
                "record_id",
                "so_den",
                "so_ky_hieu",
                "agency",
                "manifest_path",
                "current_file_path",
                "conflict_sha256",
                "conflicting_paths",
                "search_key",
                "manifest_resolved_agency",
                "audit_status",
                "quarantine_reason",
            ],
        )
        writer.writeheader()
        writer.writerows(redownload_queue_rows)
    redownload_json.write_text(json.dumps(redownload_queue_rows, ensure_ascii=False, indent=2), encoding="utf-8")

    shortpath_csv = report_dir / f"download_shortpath_queue_{stamp}.csv"
    shortpath_json = report_dir / f"download_shortpath_queue_{stamp}.json"
    with shortpath_csv.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "priority",
                "reason",
                "record_id",
                "so_den",
                "so_ky_hieu",
                "agency",
                "manifest_path",
                "current_file_path",
                "current_abs_len",
                "canonical_target_file",
                "canonical_abs_len",
                "recommended_mode",
                "recommended_target_file",
                "recommended_abs_len",
            ],
        )
        writer.writeheader()
        writer.writerows(shortpath_queue_rows)
    shortpath_json.write_text(json.dumps(shortpath_queue_rows, ensure_ascii=False, indent=2), encoding="utf-8")

    return {
        "summary": dict(summary),
        "csv": str(csv_path),
        "json": str(json_path),
        "conflict_groups": len(conflict_hashes),
        "redownload_csv": str(redownload_csv),
        "shortpath_csv": str(shortpath_csv),
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", required=True)
    parser.add_argument("--apply", action="store_true")
    parser.add_argument("--normalize-top-folders", action="store_true")
    parser.add_argument("--cleanup-redundant-duplicates", action="store_true")
    args = parser.parse_args()

    result = repair(
        Path(args.root),
        apply=args.apply,
        normalize_top_folders=args.normalize_top_folders,
        cleanup_redundant_duplicates=args.cleanup_redundant_duplicates,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
