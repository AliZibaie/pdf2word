from __future__ import annotations

import re
import zipfile
from io import BytesIO
from pathlib import Path


_ANCHOR_ATTR_RE = re.compile(r"(<wp:anchor\b[^>]*>)", flags=re.IGNORECASE)
_BEHIND_DOC_RE = re.compile(r'\bbehindDoc\s*=\s*"[^"]*"', flags=re.IGNORECASE)
_LOCKED_RE = re.compile(r'\blocked\s*=\s*"[^"]*"', flags=re.IGNORECASE)
_REL_HEIGHT_RE = re.compile(r'\brelativeHeight\s*=\s*"[^"]*"', flags=re.IGNORECASE)
_BACKGROUND_RE = re.compile(r"<w:background\b[^>]*/?>", flags=re.IGNORECASE)
_EXTENT_RE = re.compile(r'<wp:extent[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', flags=re.IGNORECASE)


def _make_anchor_editable(anchor_tag: str, force_in_front: bool) -> str:
    """Make floating pictures selectable/unlocked. Z-order depends on force_in_front."""
    tag = anchor_tag

    behind_value = "0" if force_in_front else "1"
    if _BEHIND_DOC_RE.search(tag):
        tag = _BEHIND_DOC_RE.sub(f'behindDoc="{behind_value}"', tag)
    else:
        tag = tag[:-1] + f' behindDoc="{behind_value}">'

    if _LOCKED_RE.search(tag):
        tag = _LOCKED_RE.sub('locked="0"', tag)
    else:
        tag = tag[:-1] + ' locked="0">'

    # Keep unlocked and selectable. relativeHeight only forced when bringing in front.
    if force_in_front:
        if _REL_HEIGHT_RE.search(tag):
            tag = _REL_HEIGHT_RE.sub('relativeHeight="251658240"', tag)
        else:
            tag = tag[:-1] + ' relativeHeight="251658240">'

    return tag


def _rewrite_document_xml(xml_text: str, force_in_front: bool) -> str:
    xml_text = _BACKGROUND_RE.sub("", xml_text)

    def repl(match: re.Match[str]) -> str:
        return _make_anchor_editable(match.group(1), force_in_front=force_in_front)

    return _ANCHOR_ATTR_RE.sub(repl, xml_text)


def make_media_editable(docx_path: Path, force_in_front: bool = False) -> None:
    """
    Post-process a DOCX so embedded pictures/shapes remain editable objects.

    For designed PDFs with full-page artwork, keep images behind text (force_in_front=False)
    so overlays stay readable, while unlocking them for selection/edit.
    """
    source = Path(docx_path)
    if not source.exists():
        raise FileNotFoundError(f"DOCX not found: {source}")

    rewritten = BytesIO()
    with zipfile.ZipFile(source, "r") as zin, zipfile.ZipFile(rewritten, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            name = info.filename.replace("\\", "/")

            if name.startswith("word/") and name.endswith(".xml"):
                try:
                    text = data.decode("utf-8")
                except UnicodeDecodeError:
                    zout.writestr(info, data)
                    continue
                text = _rewrite_document_xml(text, force_in_front=force_in_front)
                data = text.encode("utf-8")

            zout.writestr(info, data)

    source.write_bytes(rewritten.getvalue())
