from __future__ import annotations

import re
import unicodedata


_PERSIAN_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")
_LATIN_RE = re.compile(r"[A-Za-z]")
_DIGIT_RE = re.compile(r"\d")


def normalize_text(text: str) -> str:
    """
    Normalize PDF-extracted text:
    - convert Mathematical Alphanumeric Symbols to plain ASCII letters/digits
    - NFKC normalize
    """
    if not text:
        return ""
    out = []
    for ch in text:
        code = ord(ch)
        # Mathematical Alphanumeric Symbols block
        if 0x1D400 <= code <= 0x1D7FF:
            mapped = unicodedata.normalize("NFKC", ch)
            out.append(mapped)
        else:
            out.append(ch)
    return unicodedata.normalize("NFKC", "".join(out))


def detect_script(text: str) -> str:
    """
    Detect dominant script of a text span.
    Returns: "fa" (Persian/Arabic), "en" (Latin), or "other".
    """
    text = normalize_text(text)
    if not text or not text.strip():
        return "other"

    fa = len(_PERSIAN_RE.findall(text))
    en = len(_LATIN_RE.findall(text))

    if fa == 0 and en == 0:
        return "other"
    if fa > 0 and en == 0:
        return "fa"
    if en > 0 and fa == 0:
        return "en"
    if fa >= en:
        return "fa"
    return "en"


def resolve_font(text: str, pdf_font_name: str | None = None, bold: bool = False) -> str:
    """
    Choose Word font by language:
    - Persian/Arabic -> B Nazanin
    - English/Latin  -> Arial
    """
    script = detect_script(text)
    if script == "fa":
        return "B Nazanin"
    if script == "en":
        return "Arial"
    if _DIGIT_RE.search(normalize_text(text) or ""):
        return "Arial"
    if pdf_font_name:
        name = pdf_font_name.split("+")[-1].lower()
        if "nazanin" in name or "lotus" in name or "mitra" in name or "traffic" in name:
            return "B Nazanin"
        if "arial" in name:
            return "Arial"
    return "Arial"


def reading_order(text: str) -> str:
    """Return 'rtl' for Persian/Arabic, otherwise 'ltr'."""
    return "rtl" if detect_script(text) == "fa" else "ltr"


def is_bold_font(pdf_font_name: str | None) -> bool:
    if not pdf_font_name:
        return False
    lowered = pdf_font_name.lower()
    return "bold" in lowered or "black" in lowered
