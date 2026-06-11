import re
import unicodedata


def plain_ascii_text(raw: object) -> str:
    text = unicodedata.normalize("NFKC", str(raw or ""))
    text = text.replace("đ", "d").replace("Đ", "D")
    text = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in text if not unicodedata.combining(ch))


def compact_agency_key(raw: object) -> str:
    return re.sub(r"[^A-Z0-9]+", "", plain_ascii_text(raw).upper())


def agency_match_key(raw: object) -> str:
    text = plain_ascii_text(raw).upper()
    for pattern in (
        r"\bTP\.?\s*HCM\b",
        r"\bTPHCM\b",
        r"\bTPHC\b",
        r"\bTHCM\b",
        r"\bHCMC\b",
        r"\bTP\s+HO\s+CHI\s+MINH\b",
    ):
        text = re.sub(pattern, " THANH PHO HO CHI MINH ", text)
    return re.sub(r"[^A-Z0-9]+", "", text)


def detect_known_agency(raw: object) -> str:
    compact = compact_agency_key(raw)
    expanded = agency_match_key(raw)
    if not compact and not expanded:
        return ""

    toa_an_match = re.search(r"(?:TOAANNHANDAN|TAND)(?:KHUVUC|KV)(\d{1,2})", expanded)
    if not toa_an_match:
        toa_an_match = re.search(r"(?:TANDKV|TAKV)(\d{1,2})", compact)
    if toa_an_match and ("THANHPHOHOCHIMINH" in expanded or "TPHCM" in compact or "THCM" in compact):
        return f"Toa an nhan dan Khu vuc {int(toa_an_match.group(1))} - Thanh pho Ho Chi Minh"

    tax_match = re.search(r"(?:THUECOSO|TCS)(\d{1,3})", compact or expanded)
    if tax_match:
        return f"Thue co so {int(tax_match.group(1))} - Thue Thanh pho Ho Chi Minh"

    thads_kv_match = re.search(r"(?:THIHANHANDANSU|THADS)(?:KHUVUC|KV)(\d{1,2})", expanded)
    if not thads_kv_match:
        thads_kv_match = re.search(r"THADSKV(\d{1,2})", compact)
    if thads_kv_match and ("THANHPHOHOCHIMINH" in expanded or "TPHCM" in compact):
        return f"Thi hanh an dan su Khu vuc {int(thads_kv_match.group(1))} - Thanh pho Ho Chi Minh"

    generic_kv_match = re.search(r"(?:KHUVUC|KV)(\d{1,2})", expanded)
    if not generic_kv_match:
        generic_kv_match = re.search(r"KV(\d{1,2})", compact)
    if (
        generic_kv_match
        and ("THANHPHOHOCHIMINH" in expanded or "TPHCM" in compact)
        and "TAND" not in compact
        and "TAKV" not in compact
        and "THADS" not in compact
    ):
        return f"Khu vuc {int(generic_kv_match.group(1))} - Thanh pho Ho Chi Minh"

    if compact.startswith("CCQLTT") or (
        "CHICUCQUANLYTHITRUONG" in expanded and ("SOCONGTHUONG" in expanded or "SCT" in compact)
    ):
        return "Chi cuc Quan ly thi truong - So Cong Thuong Thanh pho Ho Chi Minh"

    if compact.startswith("SCT") or "SOCONGTHUONG" in expanded:
        return "So Cong Thuong Thanh pho Ho Chi Minh"

    if compact.startswith("STC") or "SOTAICHINH" in expanded:
        return "So Tai Chinh Thanh pho Ho Chi Minh"

    if "SOGIAODUCVADAOTAO" in expanded or compact.startswith("SGDDT"):
        return "So Giao duc va Dao tao Thanh pho Ho Chi Minh"

    if compact.startswith("TTPHCM") or "THUETHANHPHOHOCHIMINH" in expanded:
        return "Thue Thanh pho Ho Chi Minh"

    if compact.startswith("THADSTPHCM") or (
        ("THADS" in compact or "THIHANHANDANSU" in expanded) and "THANHPHOHOCHIMINH" in expanded
    ):
        return "Thi hanh an dan su Thanh pho Ho Chi Minh"

    if compact.startswith("UBND") and ("TPHCM" in compact or "THANHPHOHOCHIMINH" in expanded):
        return "Uy ban nhan dan Thanh pho Ho Chi Minh"
    if "UYBANNHANDAN" in expanded and "THANHPHOHOCHIMINH" in expanded:
        return "Uy ban nhan dan Thanh pho Ho Chi Minh"

    return ""


def canonical_agency_name(raw: object) -> str:
    text = str(raw or "").strip()
    return detect_known_agency(text) or text


def _title_case_ascii_phrase(raw: object) -> str:
    text = re.sub(r"\s+", " ", plain_ascii_text(raw)).strip()
    if not text:
        return ""

    def repl(match: re.Match[str]) -> str:
        word = match.group(0)
        return word[:1].upper() + word[1:].lower()

    return re.sub(r"[A-Za-z]+", repl, text)


def preferred_agency_folder_name(raw: object, symbol: object = "") -> str:
    raw_text = str(raw or "").strip()
    if not raw_text:
        return ""

    resolved = resolve_agency_name(raw_text, symbol) or canonical_agency_name(raw_text) or raw_text
    resolved = str(resolved or "").strip()
    if not resolved:
        return raw_text

    if detect_known_agency(resolved):
        return resolved

    if looks_like_private_party_name(raw_text) or looks_like_private_party_name(resolved):
        pretty = _title_case_ascii_phrase(resolved)
        return pretty or resolved

    ascii_text = re.sub(r"\s+", " ", plain_ascii_text(resolved)).strip()
    alpha_only = re.sub(r"[^A-Za-z]+", "", ascii_text)
    if ascii_text and alpha_only and alpha_only == alpha_only.upper():
        pretty = _title_case_ascii_phrase(ascii_text)
        return pretty or resolved

    return resolved


def canonical_agency_from_document_text(raw: object) -> str:
    text = plain_ascii_text(raw)
    if not text:
        return ""
    collapsed = re.sub(r"\s+", " ", text).strip()
    upper = collapsed.upper()
    header = upper[:900]
    footer = upper[-900:]
    signer_first = canonical_agency_from_signer_hint(upper)
    if signer_first:
        return signer_first
    header = re.sub(r"KINH\s*GUI\s*:.*?(?=CANCU|QUYETDINH|THIHANH|CONGHOA|UBND|$)", " ", header)
    for segment in (footer, header):
        signer_hint = canonical_agency_from_signer_hint(segment)
        if signer_hint:
            return signer_hint
        agency = detect_known_agency(segment)
        if agency:
            return agency
    return ""


def canonical_agency_from_signer_hint(raw: object) -> str:
    text = plain_ascii_text(raw)
    if not text:
        return ""
    upper = re.sub(r"\s+", " ", text).upper()

    for pattern in (
        r"(?:NGUOI\s*KY|KY\s*BOI|CO\s*QUAN)\s*[:\-]?\s*([A-Z0-9\s\.\-_/]{8,180})",
        r"(?:SIGNED\s*BY|SIGNER|ORG(?:ANIZATION)?)\s*[:\-]?\s*([A-Z0-9\s\.\-_/]{8,180})",
    ):
        for match in re.finditer(pattern, upper):
            candidate = re.sub(r"\s+", " ", match.group(1)).strip(" .:-")
            if not candidate:
                continue
            agency = detect_known_agency(candidate)
            if agency:
                return agency

    tax_mail = re.search(r"\bHC[_\-\s]?Q(\d{1,3})\.HCM@GDT\.GOV\.VN\b", upper)
    if tax_mail:
        return f"Thue co so {int(tax_mail.group(1))} - Thue Thanh pho Ho Chi Minh"

    if re.search(r"\bVPCUCTHUE1\.HCM@GDT\.GOV\.VN\b", upper):
        return "Thue Thanh pho Ho Chi Minh"

    return ""


def canonical_agency_from_symbol(raw: object) -> str:
    compact = compact_agency_key(raw)
    if not compact:
        return ""
    toa_an_match = re.search(r"(?:TANDKV|TAKV)(\d{1,2})", compact)
    if toa_an_match:
        return f"Toa an nhan dan Khu vuc {int(toa_an_match.group(1))} - Thanh pho Ho Chi Minh"
    thads_kv_match = re.search(r"THADSKV(\d{1,2})", compact)
    if thads_kv_match:
        return f"Thi hanh an dan su Khu vuc {int(thads_kv_match.group(1))} - Thanh pho Ho Chi Minh"
    tax_match = re.search(r"TCS(\d{1,3})", compact)
    if tax_match:
        return f"Thue co so {int(tax_match.group(1))} - Thue Thanh pho Ho Chi Minh"
    if compact.startswith("TTPHCM"):
        return "Thue Thanh pho Ho Chi Minh"
    if compact.startswith("UBND"):
        return "Uy ban nhan dan Thanh pho Ho Chi Minh"
    if compact.startswith("STC") or "TBSTC" in compact or "STCHCSN" in compact:
        return "So Tai Chinh Thanh pho Ho Chi Minh"
    if compact.startswith("SCT") or "SOCONGTHUONG" in compact:
        return "So Cong Thuong Thanh pho Ho Chi Minh"
    return detect_known_agency(raw)


_PRIVATE_PARTY_PATTERNS = (
    r"\bCONG\s+TY\b",
    r"\bCTY\b",
    r"\bTNHH\b",
    r"\bCO\s+PHAN\b",
    r"\bDOANH\s+NGHIEP\b",
    r"\bCHI\s+NHANH\b",
    r"\bHO\s+KINH\s+DOANH\b",
    r"\bHOP\s+TAC\s+XA\b",
)


def looks_like_private_party_name(raw: object) -> bool:
    text = str(raw or "").strip()
    if not text:
        return False
    if detect_known_agency(text):
        return False
    ascii_text = plain_ascii_text(text)
    upper = re.sub(r"\s+", " ", ascii_text).strip().upper()
    compact = compact_agency_key(text)
    if any(re.search(pattern, upper) for pattern in _PRIVATE_PARTY_PATTERNS):
        return True
    if compact.startswith("CONGTY") or any(fragment in compact for fragment in ("TNHH", "COPHAN", "TM", "DV")):
        if compact.startswith(("CT", "CONGTY")) or "CONGTY" in compact:
            return True
    if re.search(r"\b(ONG|BA|ANH|CHI|CO|MR|MRS|MS)\b", upper):
        return True
    tokens = [token.lower() for token in re.findall(r"[A-Za-z]+", ascii_text)]
    if 2 <= len(tokens) <= 5 and not re.search(r"\d", ascii_text):
        token_set = set(tokens)
        strong_agency_tokens = {
            "so",
            "cuc",
            "chi",
            "quan",
            "ly",
            "truong",
            "toa",
            "an",
            "nhan",
            "dan",
            "khu",
            "vuc",
            "thue",
            "giao",
            "duc",
            "dao",
            "tao",
            "uy",
            "ban",
            "tai",
            "chinh",
            "cong",
            "thuong",
            "hanh",
            "vien",
        }
        strong_hits = len(token_set & strong_agency_tokens)
        location_hint = "pho" in token_set and ("thanh" in token_set or "tp" in token_set)
        if strong_hits < 2 and not location_hint:
            return True
    return False


def _khu_vuc_number(raw: object) -> int | None:
    expanded = agency_match_key(raw)
    match = re.search(r"KHUVUC(\d{1,2})", expanded)
    if match:
        return int(match.group(1))
    compact = compact_agency_key(raw)
    match = re.search(r"KV(\d{1,2})", compact)
    if match and ("TPHCM" in compact or "THCM" in compact or "THANHPHOHOCHIMINH" in expanded):
        return int(match.group(1))
    return None


def resolve_agency_name(raw_agency: object, symbol: object = "") -> str:
    raw_text = str(raw_agency or "").strip()
    known_canonical = detect_known_agency(raw_text)
    canonical = known_canonical or raw_text
    symbol_name = canonical_agency_from_symbol(symbol)
    if canonical.startswith("Khu vuc "):
        number = _khu_vuc_number(canonical) or _khu_vuc_number(raw_text)
        symbol_key = compact_agency_key(symbol)
        if number is not None:
            if "THADS" in symbol_key:
                return f"Thi hanh an dan su Khu vuc {number} - Thanh pho Ho Chi Minh"
            if "TAKV" in symbol_key or "TANDKV" in symbol_key or "TOAAN" in symbol_key:
                return f"Toa an nhan dan Khu vuc {number} - Thanh pho Ho Chi Minh"
    if symbol_name and (not known_canonical or looks_like_private_party_name(raw_text)):
        return symbol_name
    if known_canonical:
        return known_canonical
    if raw_text and not looks_like_private_party_name(raw_text):
        return raw_text
    return symbol_name


def agency_abbr_for_rules(name: object) -> str:
    canonical = canonical_agency_name(name)
    compact = compact_agency_key(canonical or name)
    if not compact:
        return "UNKNOWN"

    tax_match = re.search(r"(?:THUECOSO|TCS)(\d{1,3})", compact)
    if tax_match:
        return f"TCS{tax_match.group(1)}"

    toa_an_match = re.search(r"TOAANNHANDANKHUVUC(\d{1,2})", compact)
    if not toa_an_match:
        toa_an_match = re.search(r"(?:TANDKV|TAKV)(\d{1,2})", compact)
    if toa_an_match:
        return f"TANDKV{toa_an_match.group(1)}TPHCM"

    thads_kv_match = re.search(r"THIHANHANDANSUKHUVUC(\d{1,2})", compact)
    if not thads_kv_match:
        thads_kv_match = re.search(r"THADSKV(\d{1,2})", compact)
    if thads_kv_match:
        return f"THADSKV{thads_kv_match.group(1)}TPHCM"

    kv_match = re.search(r"KHUVUC(\d{1,2})", compact)
    if kv_match and compact.startswith("KHUVUC"):
        return f"KV{kv_match.group(1)}TPHCM"

    if compact.startswith("CHICUCQUANLYTHITRUONGSOCONGTHUONG"):
        return "CCQLTTSCTTPHCM"
    if compact.startswith("SOCONGTHUONG"):
        return "SCT"
    if compact.startswith("SOTAICHINH"):
        return "STC"
    if compact.startswith("THUETHANHPHOHOCHIMINH"):
        return "TTPHCM"
    if compact.startswith("THIHANHANDANSUTHANHPHOHOCHIMINH"):
        return "THADSTPHCM"
    if compact.startswith("UYBANNHANDANTHANHPHOHOCHIMINH"):
        return "UBNDTPHCM"
    if compact.startswith("SOGIAODUCVADAOTAOTHANHPHOHOCHIMINH"):
        return "SGDDTTPHCM"

    if looks_like_private_party_name(name):
        return "UNKNOWN"

    tokens = re.findall(r"[A-Za-z0-9]+", plain_ascii_text(canonical or name))
    pieces: list[str] = []
    for token in tokens:
        if token.isdigit():
            pieces.append(token)
        else:
            pieces.append(token.upper()[:1])
    return "".join(pieces) or "UNKNOWN"
