"""
pdf_engine.py
=============
Core PDF logic — independent of any UI.

Responsibilities:
  - Render PDF pages to images (for the preview canvas)
  - Detect existing highlight annotations in a PDF
  - Extract text from arbitrary rectangles on a page
  - Apply a saved template to a PDF and return field values

A "template" is a list of fields. Each field has:
  name        : column name in Excel (e.g. "Heat")
  page        : page index (0-based)
  rect        : [x0, y0, x1, y1] in PDF coordinates (points)
  regex       : optional regex applied to the extracted text — group 1 wins
  strip_chars : optional characters to strip from the final value
"""

from __future__ import annotations

import os
import json
import re
import logging
from dataclasses import dataclass, asdict, field
from typing import Optional

import fitz  # PyMuPDF

logger = logging.getLogger(__name__)


# ----------------------------------------------------------------------
# Template data model
# ----------------------------------------------------------------------

@dataclass
class TemplateField:
    name: str
    page: int
    rect: list                       # [x0, y0, x1, y1] in PDF points
    regex: str = ""                  # optional capture pattern
    strip_chars: str = ""            # optional chars to strip

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: dict) -> "TemplateField":
        return cls(
            name=d["name"],
            page=int(d["page"]),
            rect=[float(x) for x in d["rect"]],
            regex=d.get("regex", ""),
            strip_chars=d.get("strip_chars", ""),
        )


@dataclass
class Template:
    name: str = "Untitled"
    fields: list = field(default_factory=list)   # list[TemplateField]

    def to_dict(self) -> dict:
        return {"name": self.name, "fields": [f.to_dict() for f in self.fields]}

    @classmethod
    def from_dict(cls, d: dict) -> "Template":
        return cls(
            name=d.get("name", "Untitled"),
            fields=[TemplateField.from_dict(f) for f in d.get("fields", [])],
        )

    def save(self, path: str) -> None:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.to_dict(), f, indent=2, ensure_ascii=False)

    @classmethod
    def load(cls, path: str) -> "Template":
        with open(path, "r", encoding="utf-8") as f:
            return cls.from_dict(json.load(f))


# ----------------------------------------------------------------------
# PDF helpers
# ----------------------------------------------------------------------

def open_pdf(path: str) -> fitz.Document:
    return fitz.open(path)


def render_page(doc: fitz.Document, page_index: int, zoom: float = 2.0) -> bytes:
    """Render a PDF page to PNG bytes at the given zoom (1.0 = 72 DPI)."""
    page = doc[page_index]
    matrix = fitz.Matrix(zoom, zoom)
    pix = page.get_pixmap(matrix=matrix, alpha=False)
    return pix.tobytes("png")


def page_size(doc: fitz.Document, page_index: int) -> tuple[float, float]:
    """Return (width, height) of a page in PDF points."""
    r = doc[page_index].rect
    return float(r.width), float(r.height)


def extract_rect_text(doc: fitz.Document, page_index: int, rect: list) -> str:
    """
    Extract text from a rectangle (PDF coordinates).

    Uses word-level extraction with a "center-inside" test: a word is
    included if its center point falls inside the rectangle. This is more
    reliable than the default clip behaviour, which can include any word
    whose bounding box merely touches the rectangle (causing partial-text
    captures on tight boxes) or miss words slightly outside the edges.
    """
    page = doc[page_index]
    fitz_rect = fitz.Rect(*rect)

    # word-level extraction: each entry is (x0, y0, x1, y1, "word", block, line, word_no)
    words = page.get_text("words") or []

    selected = []
    for w in words:
        x0, y0, x1, y1, text = w[0], w[1], w[2], w[3], w[4]
        cx = (x0 + x1) / 2
        cy = (y0 + y1) / 2
        if fitz_rect.contains(fitz.Point(cx, cy)):
            # keep position so we can sort reading order
            selected.append((y0, x0, text))

    if not selected:
        # fall back to the old clip-based extraction in case the rect was
        # drawn around something that isn't word-level text
        text = page.get_text("text", clip=fitz_rect) or ""
        return re.sub(r"\s+", " ", text).strip()

    # sort top-to-bottom, then left-to-right (reading order)
    selected.sort(key=lambda t: (round(t[0], 1), t[1]))
    joined = " ".join(t[2] for t in selected)
    return re.sub(r"\s+", " ", joined).strip()


# ----------------------------------------------------------------------
# Highlight annotation auto-detection
# ----------------------------------------------------------------------

def find_highlight_annotations(doc: fitz.Document) -> list[dict]:
    """
    Walk every page, return all highlight-type annotations.
    Each entry: {page, rect:[x0,y0,x1,y1], text}
    Handles 'Highlight', 'Square', and similar markup annots.
    """
    accepted_types = {"Highlight", "Square", "Rectangle", "Underline", "Squiggly", "StrikeOut"}
    results = []

    for page_index in range(len(doc)):
        page = doc[page_index]
        for annot in page.annots() or []:
            try:
                annot_type = annot.type[1] if annot.type else ""
            except Exception:
                annot_type = ""

            if annot_type not in accepted_types:
                continue

            # Highlight annotations have quad-points (one per highlighted line).
            # If we can read them, use the union; otherwise fall back to .rect.
            r = annot.rect
            try:
                vertices = annot.vertices
                if vertices:
                    xs = [v[0] for v in vertices]
                    ys = [v[1] for v in vertices]
                    r = fitz.Rect(min(xs), min(ys), max(xs), max(ys))
            except Exception:
                pass

            text = page.get_text("text", clip=r) or ""
            text = re.sub(r"\s+", " ", text).strip()

            results.append({
                "page": page_index,
                "rect": [float(r.x0), float(r.y0), float(r.x1), float(r.y1)],
                "text": text,
                "annot_type": annot_type,
            })

    return results


# ----------------------------------------------------------------------
# Auto-suggest regex + strip rules from extracted text
# ----------------------------------------------------------------------

def auto_suggest_rules(raw_text: str) -> dict:
    """
    Inspect the raw text captured from a rectangle and guess sensible
    regex + strip_chars rules.

    Returns: {"regex": "...", "strip_chars": "...", "reason": "..."}

    Design rule: when a label is present, capture EVERYTHING after the
    label (not just the last token). A field can be multi-word
    ("Acciaieria Bertoli Safau S.p.A.") — capturing only the last token
    was a bug in the first version.

    Heuristics (in priority order):

    1. "LABEL: value" or "LABEL = value"  -> capture everything after : or =
    2. "LABEL value..." (known keyword)   -> capture everything after the label
    3. Pure single token                  -> no rules needed
    4. Pure numeric / very-numeric        -> capture the first number
    5. Anything else                      -> just trim whitespace + trailing punctuation
    """
    if not raw_text:
        return {"regex": "", "strip_chars": "", "reason": "empty"}

    text = raw_text.strip()

    # Heuristic 1: explicit separator (':' or '=')
    # Capture EVERYTHING after the separator, not just one token.
    m = re.match(r'^[A-Za-z][A-Za-z0-9 ./_()#°-]{0,40}\s*[:=]\s*(.+)$', text)
    if m:
        return {
            "regex": r'[:=]\s*(.+?)\s*$',
            "strip_chars": " ,.;",
            "reason": "label + value detected — captures everything after ':' or '='",
        }

    # Heuristic 2: known label keyword followed by a value.
    # We DON'T want to capture just the last word — the value can be
    # multi-word ("Acciaieria Bertoli Safau S.p.A.").
    # Approach: if the FIRST word matches a known label, capture the rest.
    known_labels = {
        'HEAT', 'MATERIAL', 'MAT', 'MAT.', 'SUPPLIER', 'ORDER',
        'DRAWING', 'S.N.', 'S.N', 'SN', 'SERIAL', 'BATCH', 'LOT',
        'CERT', 'REV', 'DATE', 'REF', 'PART', 'JOB', 'WFM',
        'REDUCTION', 'CUSTOMER', 'CLIENT', 'PROJECT', 'GRADE',
        'TYPE', 'SIZE', 'NO', 'NO.', 'NR', 'NR.', 'N°',
    }
    tokens = text.split()
    if len(tokens) >= 2 and tokens[0].upper().rstrip(':=.,') in known_labels:
        first = re.escape(tokens[0])
        return {
            "regex": rf'^{first}\s+(.+?)\s*$',
            "strip_chars": " ,.;",
            "reason": f"label '{tokens[0]}' detected — captures everything after it",
        }

    # Heuristic 3: a clean single token (no spaces). No rules needed.
    if re.match(r'^[A-Za-z0-9._/-]+$', text):
        return {"regex": "", "strip_chars": "", "reason": "clean single value — no rules needed"}

    # Heuristic 4: numeric extraction — only when the text is MOSTLY a number.
    # We require the number to make up more than half the text length, to
    # avoid stripping multi-word values like "0,42 0,75 0,28" down to "0,42".
    num_match = re.search(r'[-+]?\d+(?:[.,]\d+)?', text)
    if num_match and len(num_match.group(0)) >= len(text) - 4:
        return {
            "regex": r'([-+]?\d+(?:[.,]\d+)?)',
            "strip_chars": "",
            "reason": "numeric value detected — captures the first number",
        }

    # Heuristic 5: just trim whitespace and trailing punctuation.
    return {
        "regex": "",
        "strip_chars": " ,.;:" if text and text[-1] in ",.;:" else "",
        "reason": "free-form value — kept as-is (trailing punctuation stripped if present)",
    }


# ----------------------------------------------------------------------
# Apply template to a PDF
# ----------------------------------------------------------------------

def _clean_value(raw: str, regex: str, strip_chars: str) -> str:
    """Apply optional regex (group 1) and char stripping."""
    val = raw
    if regex:
        try:
            m = re.search(regex, raw, re.IGNORECASE | re.DOTALL)
            if m:
                val = m.group(1) if m.groups() else m.group(0)
            else:
                val = ""
        except re.error as e:
            logger.warning("Bad regex %r: %s", regex, e)
    if strip_chars:
        val = val.strip(strip_chars)
    return val.strip()


def apply_template(pdf_path: str, template: Template) -> dict:
    """Run a template over a single PDF, return {field_name: value}."""
    result = {"__pdf_file__": os.path.basename(pdf_path)}
    try:
        doc = open_pdf(pdf_path)
    except Exception as e:
        result["__error__"] = f"Could not open: {e}"
        return result

    try:
        n_pages = len(doc)
        for f in template.fields:
            if f.page >= n_pages:
                result[f.name] = ""
                continue
            raw = extract_rect_text(doc, f.page, f.rect)
            result[f.name] = _clean_value(raw, f.regex, f.strip_chars)
    finally:
        doc.close()
    return result


def apply_template_to_many(pdf_paths: list[str], template: Template,
                           progress_cb=None) -> list[dict]:
    """Apply template to a list of PDFs. progress_cb(i, total, name) is optional."""
    rows = []
    total = len(pdf_paths)
    for i, path in enumerate(pdf_paths, start=1):
        if progress_cb:
            progress_cb(i, total, os.path.basename(path))
        rows.append(apply_template(path, template))
    return rows


# ----------------------------------------------------------------------
# Folder walking
# ----------------------------------------------------------------------

def collect_pdfs(paths, recursive: bool = True) -> list[str]:
    """Given a mix of files and folders, return a flat list of PDF paths."""
    found = []
    for p in paths:
        if not os.path.exists(p):
            continue
        if os.path.isfile(p) and p.lower().endswith(".pdf"):
            found.append(p)
        elif os.path.isdir(p):
            if recursive:
                for root, _, files in os.walk(p):
                    for f in files:
                        if f.lower().endswith(".pdf"):
                            found.append(os.path.join(root, f))
            else:
                for f in os.listdir(p):
                    full = os.path.join(p, f)
                    if os.path.isfile(full) and f.lower().endswith(".pdf"):
                        found.append(full)
    seen = set()
    out = []
    for f in found:
        if f not in seen:
            seen.add(f)
            out.append(f)
    return out