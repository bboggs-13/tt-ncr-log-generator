"""Line up the lettered section headings (A., B., C., ...) with the report's left margin.

Only those headings are moved; body text, tables, lists and captions are never changed.

PlanRadar sometimes writes a hidden tracking tag (e.g. "###issue66902071###", 2.2 pt)
in front of a lettered heading such as "A. Executive Summary". The tag takes up space,
so the visible heading starts ~23 pt to the right of the other headings. This module
finds any lettered main heading ("A. ...", "C. Non-Conformance Observation ...") whose
visible text doesn't start at the margin used by the report's other headings (28.5 pt),
moves it back, and makes the tag in front of it invisible (it stays in the PDF as
searchable text). Each page is checked afterwards; if anything other than the heading
changed, that page is left as it was.
"""
from __future__ import annotations

from dataclasses import dataclass, field
import re
from collections import Counter

import fitz

import section_boxes as _sb

MARGIN = _sb.LEFT                 # 28.5 pt: where the report's headings start
TOLERANCE = 1.0                   # headings within this of the margin are left alone
_TAG_SIZE = 5.0                   # text smaller than this is a hidden tag, not the heading
_ZW = "\u200b\u200c\u200d\u2060\ufeff"
_HEADING = re.compile(r"^[A-Z]\.\s+\S")      # lettered section headings only: "A. ...", "B. ..."
_HEADING_SIZE = 10.0              # section headings are 10.5 pt bold; body and table text is 9 pt


@dataclass
class AlignResult:
    pdf: bytes
    fixed: list = field(default_factory=list)       # (page_number, heading text)
    skipped: list = field(default_factory=list)     # (page_number, heading text, reason)

    def note(self) -> str:
        if not self.fixed:
            return ""
        letters = list(dict.fromkeys(t.split(".", 1)[0] for _, t in self.fixed))
        names = letters[0] if len(letters) == 1 else ", ".join(letters[:-1]) + " and " + letters[-1]
        return (f"Aligned {len(self.fixed)} heading{'s' if len(self.fixed) != 1 else ''} with the left margin "
                f"(section{'s' if len(letters) != 1 else ''} {names}); a hidden PlanRadar tag had pushed {'it' if len(self.fixed) == 1 else 'them'} "
                "to the right.")


def _visible(chars) -> list:
    return [c for c in chars if c["c"].strip() and c["c"] not in _ZW]


def _headings(page: fitz.Page):
    """(text, baseline y, visible start x, has_tag) for each lettered main heading."""
    out = []
    for b in page.get_text("rawdict")["blocks"]:
        if b["type"] != 0:
            continue
        for line in b["lines"]:
            big = [s for s in line["spans"] if s["size"] >= _TAG_SIZE]
            tags = [s for s in line["spans"] if s["size"] < _TAG_SIZE and _visible(s["chars"])]
            chars = _visible([c for s in big for c in s["chars"]])
            if not chars:
                continue
            text = re.sub(r"\s+", " ", "".join(c["c"] for s in big for c in s["chars"]).translate(
                dict.fromkeys(map(ord, _ZW), None))).strip()
            if not _HEADING.match(text) or not all("Bold" in s["font"] or s["flags"] & 16 for s in big):
                continue
            if max(s["size"] for s in big if _visible(s["chars"])) < _HEADING_SIZE:
                continue                     # e.g. a bold "B. ..." line in a table cell
            x0 = min(c["bbox"][0] for c in chars)
            out.append((text, big[0]["origin"][1], x0, bool(tags)))
    return out


def _margin(doc: fitz.Document) -> float:
    """The left edge most of the report's main headings use (default 28.5 pt)."""
    starts = Counter(round(x0, 1) for page in doc for _, _, x0, tag in _headings(page) if not tag)
    if starts:
        x, n = starts.most_common(1)[0]
        if abs(x - MARGIN) <= 3:
            return x
    return MARGIN


def _fmt(v: float) -> bytes:
    return (f"{v:.4f}".rstrip("0").rstrip(".") or "0").encode()


def _fix_page(page: fitz.Page, margin: float):
    targets = [h for h in _headings(page) if h[2] - margin > TOLERANCE]
    if not targets:
        return [], []
    doc = page.parent
    data, units, _depth = _sb._text_units(page)
    edits, fixed, skipped = [], [], []
    for text, baseline, x0, _tag in targets:
        dx = margin - x0
        on_line = [u for u in units if u["baselines"] and all(abs(y - baseline) <= 1.0 for y in u["baselines"])]
        move = [u for u in on_line if min(u.get("xs") or [x0]) >= x0 - 0.75]
        tags = [u for u in on_line if u not in move and min(u.get("xs") or [0]) < x0 - 0.75]
        if not move:
            skipped.append((page.number + 1, text, "couldn't find its drawing commands"))
            continue
        ok = True
        for u in move:
            m = u["ctm"] * page.transformation_matrix
            if abs(m.b) > 1e-6 or abs(m.a) < 1e-6:
                ok = False
                break
        if not ok:
            skipped.append((page.number + 1, text, "the heading is rotated or skewed"))
            continue
        for u in move:
            m = u["ctm"] * page.transformation_matrix
            edits.append((u["start"], u["end"],
                          b"q 1 0 0 1 " + _fmt(dx / m.a) + b" 0 cm\n" + data[u["start"]:u["end"]] + b"\nQ"))
        for u in tags:
            body = data[u["start"]:u["end"]]
            if body.startswith(b"BT"):
                edits.append((u["start"], u["end"], b"q\nBT 3 Tr" + body[2:] + b"\nQ"))
        fixed.append((page.number + 1, text))
    if not edits:
        return fixed, skipped
    pieces, last = [], 0
    for s0, e0, rep in sorted(edits, key=lambda e: e[0]):
        if s0 < last:
            return [], skipped + [(page.number + 1, t, "overlapping text") for _, t in fixed]
        pieces += [data[last:s0], rep]
        last = e0
    pieces.append(data[last:])
    xref = doc.get_new_xref()
    doc.update_object(xref, "<<>>")
    doc.update_stream(xref, b"".join(pieces))
    page.set_contents(xref)
    return fixed, skipped


def _same_outside(before: fitz.Page, after: fitz.Page, bands) -> bool:
    """True when the two renders match everywhere except the heading lines."""
    zoom = 1.0
    a = before.get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=fitz.csGRAY, alpha=False)
    b = after.get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=fitz.csGRAY, alpha=False)
    if (a.width, a.height) != (b.width, b.height):
        return False
    sa, sb, w = a.samples, b.samples, a.width
    for row in range(a.height):
        y = row / zoom
        if any(y0 <= y <= y1 for y0, y1 in bands):
            continue
        if sa[row * w:(row + 1) * w] != sb[row * w:(row + 1) * w]:
            return False
    return True


def align_headings(pdf_bytes: bytes) -> AlignResult:
    """Move offset main headings back to the left margin (see module notes)."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    original = fitz.open(stream=pdf_bytes, filetype="pdf")
    margin = _margin(doc)
    result = AlignResult(pdf_bytes)
    changed = False
    for page in doc:
        before = {t: (y, x0) for t, y, x0, _ in _headings(page)}
        saved = b"\n".join(doc.xref_stream(x) or b"" for x in page.get_contents())
        fixed, skipped = _fix_page(page, margin)
        result.skipped += skipped
        if not fixed:
            continue
        after = {t: x0 for t, _, x0, _ in _headings(page)}
        good = all(t in after and abs(after[t] - margin) <= 0.3 for _, t in fixed)
        bands = [before[t][0] for _, t in fixed if t in before]
        if good and _same_outside(original[page.number], page, [(y - 14, y + 5) for y in bands]):
            result.fixed += fixed
            changed = True
        else:
            result.skipped += [(p, t, "the page didn't check out after the change") for p, t in fixed]
            xref = doc.get_new_xref()                     # put the page back as it was
            doc.update_object(xref, "<<>>")
            doc.update_stream(xref, saved)
            page.set_contents(xref)
    if changed:
        result.pdf = doc.tobytes()          # no garbage collection: object numbers stay the same
    return result
