#!/usr/bin/env python3
"""p2s_pdfqa.py - geometry audit of the rendered deck PDF.

The OOXML build report only *estimates* text height; this module reads the
exported PDF and reports the defects that are visible only after rendering:

  * text overlapping text from a different text block (overlap ratio > 0.08)
  * text outside the page edges (beyond a 1 pt tolerance)
  * slide text colliding with master/layout decorative shapes (keep-out zones:
    footer bars, logos, rules - non-placeholder shapes below 60% of the page)
  * blank pages, replacement / missing-glyph characters (U+FFFD, U+25A1)
  * the smallest rendered font size (lines below 8 pt are listed)

Text that the master/layout itself draws (footer, event name) is recognised
through ``template_texts``: it is whitelisted for boundary / keep-out checks
(templates often place their own footer a few points off the canvas) and is
not counted in the font-size floor.

Engines: PyMuPDF (preferred: spans + font size) -> poppler ``pdftotext
-bbox-layout`` (line boxes only, no font size) -> None (audit skipped and
reported as unverified).
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET

from p2s_render import _fitz_module

MIN_FONT_PT = 8.0
EDGE_TOL_PT = 1.0
OVERLAP_MIN_X_PT = 2.0
OVERLAP_MIN_Y_PT = 1.5
OVERLAP_RATIO = 0.08
KEEPOUT_MIN_X_PT = 1.5
KEEPOUT_MIN_Y_PT = 1.0


def _clean(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _fitz_pages(pdf_path: str):
    fitz = _fitz_module()
    if fitz is None:
        return None
    try:
        doc = fitz.open(pdf_path)
    except Exception:  # noqa: BLE001
        return None
    pages = []
    try:
        for page in doc:
            lines = []
            for bi, blk in enumerate(page.get_text("dict").get("blocks", [])):
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines", []):
                    spans = ln.get("spans") or []
                    txt = _clean("".join(str(sp.get("text", "")) for sp in spans))
                    if len(txt) < 2:
                        continue
                    sizes = [float(sp.get("size") or 0) for sp in spans if str(sp.get("text", "")).strip()]
                    bbox = tuple(float(v) for v in (ln.get("bbox") or (0, 0, 0, 0)))
                    lines.append({"bbox": bbox, "text": txt, "block": bi,
                                  "size": round(min(sizes), 1) if sizes else None})
            pages.append({"width": float(page.rect.width), "height": float(page.rect.height), "lines": lines})
    except Exception:  # noqa: BLE001
        return None
    finally:
        doc.close()
    return pages


_POPPLER_BBOX_OK: dict = {}


def _poppler_supports_bbox(exe: str) -> bool:
    if exe not in _POPPLER_BBOX_OK:
        try:
            p = subprocess.run([exe, "-h"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=20)
            _POPPLER_BBOX_OK[exe] = "-bbox-layout" in ((p.stdout or b"") + (p.stderr or b"")).decode("utf-8", "replace")
        except Exception:  # noqa: BLE001
            _POPPLER_BBOX_OK[exe] = False
    return _POPPLER_BBOX_OK[exe]


def parse_poppler_bbox(xml_text: str) -> list[dict]:
    """Parse poppler ``pdftotext -bbox-layout`` XML into pages of line boxes (no font size)."""
    pages = []
    root = ET.fromstring(xml_text.encode("utf-8") if isinstance(xml_text, str) else xml_text)
    for el in root.iter():
        if _local(el.tag) != "page":
            continue
        pw, ph = float(el.get("width") or 0), float(el.get("height") or 0)
        lines = []
        bi = -1
        for blk in el.iter():
            if _local(blk.tag) != "block":
                continue
            bi += 1
            for ln in blk:
                if _local(ln.tag) != "line":
                    continue
                words = [(w.text or "").strip() for w in ln if _local(w.tag) == "word"]
                txt = _clean(" ".join(w for w in words if w))
                if len(txt) < 2:
                    continue
                try:
                    bbox = tuple(float(ln.get(k)) for k in ("xMin", "yMin", "xMax", "yMax"))
                except (TypeError, ValueError):
                    continue
                lines.append({"bbox": bbox, "text": txt, "block": bi, "size": None})
        pages.append({"width": pw, "height": ph, "lines": lines})
    return pages


def extract_pages(pdf_path: str) -> tuple[str | None, list[dict]]:
    """Return (engine, pages); engine is None when no geometry backend is available."""
    pages = _fitz_pages(pdf_path)
    if pages is not None:
        return "pymupdf", pages
    exe = shutil.which("pdftotext")
    if exe and _poppler_supports_bbox(exe):
        try:
            p = subprocess.run([exe, "-bbox-layout", "-enc", "UTF-8", pdf_path, "-"],
                               stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120)
            out = (p.stdout or b"").decode("utf-8", "replace")
            if p.returncode == 0 and "<page" in out:
                return "poppler-bbox", parse_poppler_bbox(out)
        except Exception:  # noqa: BLE001
            pass
    return None, []


def _norm(s: str) -> str:
    return _clean(s).lower()


def _is_template_text(text: str, tpl_norms: list[str]) -> bool:
    n = _norm(text)
    if not n:
        return False
    for t in tpl_norms:
        if len(t) >= 4 and (t in n or n in t):
            return True
    return False


def _overlap_ratio(a, b) -> float:
    ix = min(a[2], b[2]) - max(a[0], b[0])
    iy = min(a[3], b[3]) - max(a[1], b[1])
    if ix <= OVERLAP_MIN_X_PT or iy <= OVERLAP_MIN_Y_PT:
        return 0.0
    area = min(max(1.0, (a[2] - a[0]) * (a[3] - a[1])), max(1.0, (b[2] - b[0]) * (b[3] - b[1])))
    return (ix * iy) / area


def _outside(bbox, pw: float, ph: float) -> bool:
    return (bbox[0] < -EDGE_TOL_PT or bbox[1] < -EDGE_TOL_PT
            or bbox[2] > pw + EDGE_TOL_PT or bbox[3] > ph + EDGE_TOL_PT)


def audit_pdf(pdf_path: str, keepouts_per_page: list[list[dict]] | None = None,
              template_texts: list[str] | None = None, min_font_pt: float = MIN_FONT_PT) -> dict:
    """Audit a rendered deck PDF; returns a JSON-serialisable geometry record."""
    engine, pages = extract_pages(pdf_path)
    record: dict = {
        "engine": engine, "pdf": os.path.basename(pdf_path), "pages": len(pages),
        "page_size_pt": None, "keepouts_checked": False, "min_font_pt": None,
        "overlaps": [], "overflows": [], "template_overflows": [], "keepout_hits": [],
        "blank_pages": [], "missing_glyphs": [], "small_font_lines": [],
        "counts": {},
    }
    if engine is None:
        return record
    tpl_norms = [_norm(t) for t in (template_texts or []) if _norm(t)]
    keepouts_per_page = keepouts_per_page or []
    whitelisted = 0
    keepout_total = 0
    for pi, page in enumerate(pages, 1):
        pw, ph = page["width"], page["height"]
        if record["page_size_pt"] is None:
            record["page_size_pt"] = [round(pw, 1), round(ph, 1)]
        lines = page["lines"]
        if not lines:
            record["blank_pages"].append(pi)
        krects = keepouts_per_page[pi - 1] if pi - 1 < len(keepouts_per_page) else []
        keepout_total += len(krects)
        owned = [_is_template_text(ln["text"], tpl_norms) for ln in lines]
        for ln, is_owned in zip(lines, owned):
            txt, b = ln["text"], ln["bbox"]
            if "\ufffd" in txt or "\u25a1" in txt:
                record["missing_glyphs"].append({"page": pi, "text": txt[:60]})
            if is_owned:
                # the template's own footer/decoration text may sit on the edge or inside its own shape
                whitelisted += 1
                if _outside(b, pw, ph):
                    record["template_overflows"].append({"page": pi, "text": txt[:60]})
                continue
            sz = ln.get("size") if engine == "pymupdf" else None  # poppler -bbox-layout reports boxes only
            if sz is not None:
                if record["min_font_pt"] is None or sz < record["min_font_pt"]:
                    record["min_font_pt"] = round(float(sz), 1)
                if float(sz) < min_font_pt:
                    record["small_font_lines"].append({"page": pi, "pt": round(float(sz), 1), "text": txt[:50]})
            if _outside(b, pw, ph):
                record["overflows"].append({"page": pi, "bbox": [round(v, 1) for v in b], "text": txt[:60]})
            for k in krects:
                kb = k.get("rect_pt") or []
                if len(kb) < 4:
                    continue
                ix = min(b[2], kb[2]) - max(b[0], kb[0])
                iy = min(b[3], kb[3]) - max(b[1], kb[1])
                if ix > KEEPOUT_MIN_X_PT and iy > KEEPOUT_MIN_Y_PT:
                    record["keepout_hits"].append({"page": pi, "keepout": k.get("name", ""), "text": txt[:50],
                                                   "overlap_pt": [round(ix, 1), round(iy, 1)]})
        for i in range(len(lines)):
            for j in range(i + 1, len(lines)):
                li, lj = lines[i], lines[j]
                if li.get("block") is not None and li.get("block") == lj.get("block"):
                    continue
                if owned[i] and owned[j]:
                    continue
                r = _overlap_ratio(li["bbox"], lj["bbox"])
                if r > OVERLAP_RATIO:
                    record["overlaps"].append({"page": pi, "ratio": round(r, 2),
                                               "a": li["text"][:40], "b": lj["text"][:40]})
    record["keepouts_checked"] = keepout_total > 0
    record["counts"] = {
        "lines": sum(len(p["lines"]) for p in pages),
        "overlaps": len(record["overlaps"]),
        "overflows": len(record["overflows"]),
        "template_overflows": len(record["template_overflows"]),
        "keepout_hits": len(record["keepout_hits"]),
        "blank_pages": len(record["blank_pages"]),
        "missing_glyphs": len(record["missing_glyphs"]),
        "small_font_lines": len(record["small_font_lines"]),
        "template_lines_whitelisted": whitelisted,
    }
    return record
