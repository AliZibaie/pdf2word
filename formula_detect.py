from __future__ import annotations

import re

from text_style import normalize_text


_MATH_CHARS = set("∑∫√≤≥≠≈±×÷∂∞πθλμσ∈∉∀∃⊂⊃∪∩∧∨⇒⇔→←↔°∠∥⊥αβγδΔ∇")
_LATEX_RE = re.compile(
    r"(\\(frac|sum|int|sqrt|lim|sin|cos|tan|log|ln|cdot|times|leq|geq|neq|infty|partial|alpha|beta|gamma|delta|theta|lambda|mu|sigma)\b)"
)
_SIMPLE_EQ = re.compile(
    r"^\s*[A-Za-zΑ-ωθλμσπΔ∇][A-Za-z0-9Α-ωθλμσπΔ∇]*\s*=\s*.+$"
)
_POWER_OR_INDEX = re.compile(r"[A-Za-z]\s*(\^|_)\s*\{?[\w\+\-]+\}?")
_FRACTIONISH = re.compile(r"\b[A-Za-z0-9\(\)]+\s*/\s*[A-Za-z0-9\(\)]+\b")


def is_formula(text: str) -> bool:
    """Heuristic detector for mathematical expressions in extracted PDF text."""
    raw = normalize_text(text or "").strip()
    if not raw or len(raw) < 2:
        return False

    lowered = raw.lower()
    if "@" in raw or "http" in lowered or "www." in lowered or ".com" in lowered or ".ir" in lowered:
        return False
    if re.fullmatch(r"[\d\s\-\+\(\)]+", raw):
        return False
    # Phone-like / contact-like content
    if re.search(r"\d{7,}", raw):
        return False

    score = 0
    math_char_count = sum(1 for ch in raw if ch in _MATH_CHARS)
    if math_char_count:
        score += 2 + min(3, math_char_count)

    if _LATEX_RE.search(raw):
        score += 4
    if _SIMPLE_EQ.search(raw) and any(ch.isalpha() for ch in raw):
        score += 3
    if _POWER_OR_INDEX.search(raw):
        score += 2
    if _FRACTIONISH.search(raw) and any(ch.isalpha() for ch in raw) and not re.search(r"[A-Za-z]{3,}\s*/\s*[A-Za-z]{3,}", raw):
        # Avoid treating plain words like PHP/Laravel as fractions.
        score += 2
    ops = sum(1 for ch in raw if ch in "=^_*/+-<>")
    letters = sum(1 for ch in raw if ch.isalpha())
    if letters and ops / max(1, letters) >= 0.35 and ops >= 2:
        score += 2

    return score >= 4


def to_unicode_math(text: str) -> str:
    t = normalize_text(text or "").strip()
    replacements = {
        "×": "*",
        "÷": "/",
        "·": "*",
        "−": "-",
        "–": "-",
        "—": "-",
    }
    for a, b in replacements.items():
        t = t.replace(a, b)
    return t


def insert_word_equation(word_range, text: str) -> bool:
    """Convert a Word Range into an editable OMath equation."""
    try:
        formula = to_unicode_math(text)
        word_range.Text = formula
        parent_doc = word_range.Document
        parent_doc.OMaths.Add(word_range)
        count = parent_doc.OMaths.Count
        if count >= 1:
            parent_doc.OMaths(count).BuildUp()
            return True
    except Exception:
        try:
            word_range.Text = normalize_text(text)
        except Exception:
            pass
        return False
    return False
