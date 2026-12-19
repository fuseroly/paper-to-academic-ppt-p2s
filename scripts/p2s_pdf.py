#!/usr/bin/env python3
"""p2s_pdf.py - PDF text / structure / figure extraction for the paper-to-PPT skill.

Backends (probed in order, all optional):
  * PyMuPDF (``fitz``)            -> blocks with bboxes, spans w/ font sizes, render
  * poppler ``pdftotext -bbox-layout`` -> XHTML word/block bboxes
  * ``pypdfium2``                 -> text + text-rect boxes
  * poppler/xpdf ``pdftotext -layout`` -> plain text per page
  * ``pypdf``                     -> plain text per page

The analyser returns plain JSON-serialisable dicts: document metadata, section
tree, figure/table captions with page numbers and bounding boxes.  Figure
crops are rendered around the caption's graphic region (never invented).
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass, asdict

CAPTION_RE = re.compile(
    r"^\s*(?P<kind>Fig(?:ure)?s?\.?|FIG(?:URE)?S?\.?|Table|TABLE|Scheme|SCHEME|Chart|CHART|图|表)"
    r"\s*(?P<num>[0-9]+[A-Za-z]?|[IVXLC]+)\b\s*(?:[.:：|\-–—]\s*)?(?P<rest>.*)$",
    re.DOTALL,
)


class PdfError(Exception):
    pass


@dataclass
class Block:
    page: int          # 1-based
    x0: float
    y0: float
    x1: float
    y1: float
    text: str


@dataclass
class Document:
    path: str
    pages: list          # plain text per page (index 0 = page 1)
    blocks: list         # list[Block] (may be empty)
    page_sizes: list     # [(w_pt, h_pt)] per page
    meta: dict
    backend: str
    spans: list = None   # optional [(page, text, size)] from fitz for title detection

    def to_json(self) -> dict:
        return {
            "path": self.path, "pages": self.pages, "page_sizes": self.page_sizes,
            "meta": self.meta, "backend": self.backend,
            "blocks": [asdict(b) for b in self.blocks],
        }


# --------------------------------------------------------------------------
# Backends
# --------------------------------------------------------------------------
def _run(cmd, timeout=120):
    try:
        p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout)
        return p.returncode, (p.stdout or b"").decode("utf-8", "replace"), (p.stderr or b"").decode("utf-8", "replace")
    except Exception as exc:  # noqa: BLE001
        return 127, "", str(exc)


def _fitz_module():
    """Return the PyMuPDF module (new name first, legacy ``fitz`` alias second)."""
    try:
        import pymupdf
        return pymupdf
    except Exception:
        pass
    try:
        import fitz
        return fitz
    except Exception:
        return None


def _extract_fitz(path: str) -> Document | None:
    fitz = _fitz_module()
    if fitz is None:
        return None
    try:
        doc = fitz.open(path)
    except Exception as exc:  # noqa: BLE001
        raise PdfError("cannot open PDF: %s" % exc)
    if getattr(doc, "needs_pass", False):
        raise PdfError("PDF is encrypted/password-protected; cannot extract text without the password")
    pages, blocks, sizes, spans = [], [], [], []
    for pno in range(doc.page_count):
        page = doc[pno]
        rect = page.rect
        sizes.append((float(rect.width), float(rect.height)))
        pages.append(page.get_text("text") or "")
        try:
            for b in page.get_text("blocks"):
                x0, y0, x1, y1, txt = b[0], b[1], b[2], b[3], b[4]
                if (b[6] if len(b) > 6 else 0) != 0:
                    continue
                txt = re.sub(r"\s+", " ", txt or "").strip()
                if txt:
                    blocks.append(Block(pno + 1, float(x0), float(y0), float(x1), float(y1), txt))
        except Exception:
            pass
        try:
            for blk in page.get_text("dict").get("blocks", []):
                for line in blk.get("lines", []):
                    line_txt = "".join(sp.get("text", "") for sp in line.get("spans", [])).strip()
                    if not line_txt:
                        continue
                    sz = max([sp.get("size", 0) for sp in line.get("spans", [])] or [0])
                    spans.append((pno + 1, line_txt, round(float(sz), 1)))
        except Exception:
            pass
    meta = dict(doc.metadata or {})
    backend = "pymupdf"
    doc.close()
    if not any(pages) and blocks:
        pages = [""] * len(sizes)
    return Document(path, pages, blocks, sizes, meta, backend, spans)


def _poppler_supports_bbox() -> bool:
    exe = shutil.which("pdftotext")
    if not exe:
        return False
    rc, out, err = _run([exe, "-h"], timeout=20)
    txt = (out or "") + (err or "")
    return "-bbox-layout" in txt


def _extract_poppler_bbox(path: str) -> Document | None:
    exe = shutil.which("pdftotext")
    if not exe or not _poppler_supports_bbox():
        return None
    rc, out, err = _run([exe, "-bbox-layout", "-enc", "UTF-8", path, "-"], timeout=120)
    if rc != 0 or "<page" not in out:
        return None
    import xml.etree.ElementTree as ET

    # XHTML with <page width height><flow><block xMin..><line><word>..</word>
    pages_text, blocks, sizes = [], [], []
    try:
        root = ET.fromstring(out.encode("utf-8"))
    except Exception:
        return None
    ns = ""
    if root.tag.startswith("{"):
        ns = root.tag.split("}")[0] + "}"
    for pno, page in enumerate(root.iter(ns + "page"), 1):
        w = float(page.get("width", 0) or 0)
        h = float(page.get("height", 0) or 0)
        sizes.append((w, h))
        lines_all = []
        for blk in page.iter(ns + "block"):
            words = [(wd.text or "") for wd in blk.iter(ns + "word")]
            txt = re.sub(r"\s+", " ", " ".join(words)).strip()
            if not txt:
                continue
            try:
                x0 = float(blk.get("xMin")); y0 = float(blk.get("yMin"))
                x1 = float(blk.get("xMax")); y1 = float(blk.get("yMax"))
            except Exception:
                continue
            blocks.append(Block(pno, x0, y0, x1, y1, txt))
        page_txt = []
        for ln in page.iter(ns + "line"):
            page_txt.append(" ".join((wd.text or "") for wd in ln.iter(ns + "word")))
        pages_text.append("\n".join(page_txt))
    return Document(path, pages_text, blocks, sizes, {}, "pdftotext-bbox-layout", None)


def _extract_pypdfium2(path: str) -> Document | None:
    try:
        import pypdfium2 as pdfium
    except Exception:
        return None
    try:
        doc = pdfium.PdfDocument(path)
    except Exception as exc:  # noqa: BLE001
        raise PdfError("cannot open PDF: %s" % exc)
    pages, blocks, sizes = [], [], []
    try:
        n = len(doc)
        for i in range(n):
            page = doc[i]
            w, h = page.get_size()
            sizes.append((float(w), float(h)))
            tp = page.get_textpage()
            txt = tp.get_text_range() or ""
            pages.append(txt)
            try:
                for r in range(tp.count_rects()):
                    left, bottom, right, top = tp.get_rect(r)
                    rt = (tp.get_text_bounded(left, bottom, right, top) or "").strip()
                    if rt:
                        blocks.append(Block(i + 1, float(left), float(h - top), float(right), float(h - bottom), rt))
            except Exception:
                pass
            try:
                tp.close()
            except Exception:
                pass
        backend = "pypdfium2"
    except PdfError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise PdfError("pypdfium2 extraction failed: %s" % exc)
    return Document(path, pages, blocks, sizes, {}, backend, None)


def _extract_pdftotext_layout(path: str) -> Document | None:
    exe = shutil.which("pdftotext")
    if not exe:
        return None
    rc, out, err = _run([exe, "-layout", "-enc", "UTF-8", path, "-"], timeout=120)
    if rc != 0 or not out.strip():
        return None
    pages = out.split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    return Document(path, pages, [], [], {}, "pdftotext-layout", None)


def _extract_pypdf(path: str) -> Document | None:
    try:
        from pypdf import PdfReader
    except Exception:
        return None
    try:
        reader = PdfReader(path)
        if getattr(reader, "is_encrypted", False):
            raise PdfError("PDF is encrypted/password-protected; cannot extract text")
        pages = [(p.extract_text() or "") for p in reader.pages]
        return Document(path, pages, [], [], {}, "pypdf", None)
    except PdfError:
        raise
    except Exception:
        return None


def extract_document(path: str) -> Document:
    """Extract text + block geometry using whichever backend exists."""
    if not os.path.exists(path):
        raise PdfError("PDF not found: %s" % path)
    errors = []
    for fn in (_extract_fitz, _extract_poppler_bbox, _extract_pypdfium2,
               _extract_pdftotext_layout, _extract_pypdf):
        try:
            doc = fn(path)
        except PdfError:
            raise
        except Exception as exc:  # noqa: BLE001
            errors.append("%s: %s" % (fn.__name__, exc))
            continue
        if doc is not None and any(p.strip() for p in doc.pages):
            return doc
    raise PdfError("no PDF text backend could extract text (%s)" % ("; ".join(errors) or "no backend available"))


# --------------------------------------------------------------------------
# Analysis
# --------------------------------------------------------------------------
_CANON = {
    "abstract", "introduction", "background", "methods", "method", "materials and methods",
    "materials & methods", "methodology", "experimental", "experimental section", "experimental methods",
    "results", "results and discussion", "discussion", "conclusion", "conclusions",
    "concluding remarks", "references", "bibliography", "acknowledgements", "acknowledgments",
    "acknowledgment", "acknowledgement", "appendix", "supplementary information", "limitations",
    "future work", "keywords", "key words", "摘要", "引言", "前言", "方法", "材料与方法", "结果",
    "讨论", "结论", "参考文献", "致谢", "局限", "研究局限",
}
_NUM_HEAD_RE = re.compile(r"^(\d+(?:\.\d+){0,3})[.)]?\s+(\S.{0,78})$")


def _clean_line(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def _heading_level(line: str) -> int | None:
    t = _clean_line(line)
    if not t or len(t) > 90:
        return None
    low = t.lower().strip(" :.")
    if low in _CANON:
        return 1
    m = _NUM_HEAD_RE.match(t)
    if m:
        num, title = m.group(1), m.group(2).strip()
        if len(title) < 3 or title.endswith((".", ",", ";", ":")):
            return None
        words = title.split()
        if len(words) > 14:
            return None
        if not (title[0].isupper() or ord(title[0]) > 0x2E80):
            return None
        # exclude things like "2.5 mg/kg ..." (numeric units)
        if re.match(r"^\d", title):
            return None
        return num.count(".") + 1
    # ALL CAPS headings
    letters = [c for c in t if c.isalpha()]
    if 3 <= len(letters) and all(c.isupper() for c in letters) and len(t.split()) <= 10 and not CAPTION_RE.match(t):
        return 1
    return None


def _is_body_block(text: str) -> bool:
    t = _clean_line(text)
    if len(t) >= 110:
        return True
    if len(t) >= 50 and t.endswith((".", "。")) and len(t.split()) >= 8:
        return True
    return False


def _label_from_match(m) -> tuple[str, str]:
    raw_kind = m.group("kind").lower()
    num = m.group("num")
    if raw_kind.startswith("fig") or raw_kind == "图" or raw_kind.startswith("chart") or raw_kind.startswith("scheme"):
        kind = "figure"
        prefix = "Fig."
    else:
        kind = "table"
        prefix = "Table"
    return kind, "%s %s" % (prefix, num)


def _dedupe_captions(caps: list[dict]) -> list[dict]:
    out, seen = [], {}
    for c in caps:
        key = (c["kind"], c["number"])
        if key in seen:
            prev = seen[key]
            # keep the longer caption (main caption over short running header mentions)
            if len(c["caption"]) > len(prev["caption"]):
                prev.update(c)
            continue
        seen[key] = c
        out.append(c)
    out.sort(key=lambda c: (c["page"], c["bbox"][1] if c.get("bbox") else 0))
    return out


def _repeated_edge_lines(pages: list) -> set:
    """Normalized header/footer lines repeated at page edges across pages."""
    from collections import Counter
    cnt: Counter = Counter()
    for ptxt in pages:
        lines = [_clean_line(l) for l in (ptxt or "").splitlines() if l.strip()]
        if not lines:
            continue
        edge = {re.sub(r"\d+", "#", l.lower()) for l in lines[:3] + lines[-3:]}
        for e in edge:
            cnt[e] += 1
    thresh = max(2, len(pages) // 2 + 1)
    return {k for k, v in cnt.items() if v >= thresh}


def _body_items(doc: Document, captions: list, pages: list):
    """Ordered (page, is_heading, level, text) body items with running
    headers/footers, caption blocks and figure/table graphic regions removed.
    Returns None when no block geometry is available."""
    if not doc.blocks:
        return None
    by_page: dict = {}
    for b in doc.blocks:
        by_page.setdefault(b.page, []).append(b)
    regions: dict = {}
    for cap in captions:
        if cap.get("bbox") and cap.get("block_index") is not None:
            pno = cap["page"]
            pw, ph = doc.page_sizes[pno - 1] if pno - 1 < len(doc.page_sizes) else (612.0, 792.0)
            reg = figure_region(cap, by_page.get(pno, []), pw, ph)
            if reg:
                regions.setdefault(pno, []).append(reg)
    cap_idx = {c.get("block_index") for c in captions if c.get("block_index") is not None}
    rep = _repeated_edge_lines(pages)
    raw = []
    for i, b in enumerate(doc.blocks):
        t = _clean_line(b.text)
        if not t or i in cap_idx:
            continue
        if re.sub(r"\d+", "#", t.lower()) in rep:
            continue
        pw, ph = doc.page_sizes[b.page - 1] if b.page - 1 < len(doc.page_sizes) else (612.0, 792.0)
        if b.y1 <= 0.05 * ph or b.y0 >= 0.95 * ph:
            continue
        cy = (b.y0 + b.y1) / 2.0
        cx = (b.x0 + b.x1) / 2.0
        if any(rx0 <= cx <= rx1 and ry0 <= cy <= ry1 for (rx0, ry0, rx1, ry1) in regions.get(b.page, [])):
            continue
        if re.match(r"^(https?://|doi:|www\.)", t, re.I) and len(t) < 220:
            continue
        raw.append((b.page, b.y0, b.x0, t))
    raw.sort(key=lambda x: (x[0], round(x[1], 1), x[2]))
    items = []
    for pno, _y, _x, t in raw:
        lvl = None if CAPTION_RE.match(t) else _heading_level(t)
        if lvl is not None and len(t) <= 95:
            items.append((pno, True, lvl, t))
        else:
            items.append((pno, False, 0, t))
    return items


def analyze_paper(doc: Document, max_pages: int | None = None) -> dict:
    """Heuristic paper structure: title, authors, abstract, sections, captions."""
    pages = doc.pages[:max_pages] if max_pages else doc.pages
    full_text = "\n".join(pages)
    n_pages = len(doc.pages)

    # ---- captions with bboxes ------------------------------------------
    captions = []
    for i, b in enumerate(doc.blocks):
        t = _clean_line(b.text)
        m = CAPTION_RE.match(t)
        if m and len(t) >= 8:
            kind, label = _label_from_match(m)
            num = re.sub(r"^(Fig\.?|Figure|Table|图|表)\s*", "", label).strip()
            captions.append({
                "kind": kind, "label": label, "number": num, "page": b.page,
                "caption": t[:600], "bbox": [round(b.x0, 1), round(b.y0, 1), round(b.x1, 1), round(b.y1, 1)],
                "block_index": i,
            })
    if not captions:
        # text-only fallback: scan lines
        for pno, ptxt in enumerate(pages, 1):
            for line in ptxt.splitlines():
                t = _clean_line(line)
                m = CAPTION_RE.match(t)
                if m and len(t) >= 8:
                    kind, label = _label_from_match(m)
                    num = re.sub(r"^(Fig\.?|Figure|Table|图|表)\s*", "", label).strip()
                    captions.append({"kind": kind, "label": label, "number": num, "page": pno,
                                     "caption": t[:600], "bbox": None, "block_index": None})
    captions = _dedupe_captions(captions)

    # ---- title / authors ----------------------------------------------
    title, authors = "", []
    if doc.spans:
        p1 = [(t, s) for (pg, t, s) in doc.spans if pg == 1 and t.strip()]
        if p1:
            max_sz = max(s for _, s in p1)
            title_lines = [t for t, s in p1 if s >= max_sz - 0.6 and len(t) > 2][:3]
            if title_lines:
                title = _clean_line(" ".join(title_lines))
                # authors: lines after the title block, medium size
                seen_title = False
                for t, s in p1:
                    if t in title_lines:
                        seen_title = True
                        continue
                    if seen_title and 0.55 * max_sz <= s < max_sz - 0.6 and len(t) < 160:
                        if t.lower().strip(" :.") in _CANON or CAPTION_RE.match(t):
                            if authors:
                                break
                            continue
                        authors.append(t)
                    if len(authors) >= 2:
                        break
    if not title:
        p1_lines = [ln.strip() for ln in pages[0].splitlines() if ln.strip()] if pages else []
        if p1_lines:
            cand = p1_lines[0]
            if len(cand) < 200:
                title = _clean_line(cand)
            if len(p1_lines) > 1 and len(p1_lines[1]) < 160:
                authors = [p1_lines[1]]

    # ---- sections (block geometry when available, line text otherwise) ----
    items = _body_items(doc, captions, pages)
    sections = []
    if items:
        headings = [(idx, pno, lvl, txt) for idx, (pno, is_h, lvl, txt) in enumerate(items) if is_h]
        for k, (idx, pno, lvl, head) in enumerate(headings):
            end = headings[k + 1][0] if k + 1 < len(headings) else len(items)
            body = [items[j][3] for j in range(idx + 1, end) if not items[j][1]]
            sections.append({"heading": head, "level": lvl, "page": pno, "text": "\n".join(body).strip()})
    if not sections:
        rep = _repeated_edge_lines(pages)
        headings = []
        line_index = []
        for pno, ptxt in enumerate(pages, 1):
            for ln in ptxt.splitlines():
                t = _clean_line(ln)
                if not t or re.sub(r"\d+", "#", t.lower()) in rep:
                    continue
                if re.match(r"^(https?://|doi:|www\.)", t, re.I) and len(t) < 220:
                    continue
                line_index.append((pno, ln))
        for idx, (pno, ln) in enumerate(line_index):
            t = _clean_line(ln)
            if not t or CAPTION_RE.match(t):
                continue
            lvl = _heading_level(t)
            if lvl is None:
                continue
            prev = _clean_line(line_index[idx - 1][1]) if idx > 0 else ""
            if prev and len(prev) > 100 and not _NUM_HEAD_RE.match(t):
                continue
            headings.append((idx, pno, lvl, t))
        for k, (idx, pno, lvl, head) in enumerate(headings):
            end = headings[k + 1][0] if k + 1 < len(headings) else len(line_index)
            text_lines = [_clean_line(line_index[j][1]) for j in range(idx + 1, end)]
            text = "\n".join(x for x in text_lines if x)
            sections.append({"heading": head, "level": lvl, "page": pno, "text": text.strip()})

    # ---- abstract / keywords --------------------------------------------
    abstract = ""
    for s in sections:
        if s["heading"].lower().strip(" :.") in ("abstract", "摘要"):
            abstract = s["text"]
            break
    if not abstract:
        m = re.search(r"(?:Abstract|ABSTRACT|摘要)\s*[:：.\-—]?\s*(.{80,4000}?)(?:\n\s*(?:Keywords?|Key words|关键词|1\.?\s+Introduction|Introduction)\b|$)",
                      full_text[:12000], re.S)
        if m:
            abstract = _clean_line(m.group(1))
    keywords = []
    m = re.search(r"(?:Keywords?|Key words|关键词)\s*[:：]\s*(.+)", full_text[:15000], re.I)
    if m:
        raw = m.group(1).strip().splitlines()[0]
        keywords = [k.strip(" .;") for k in re.split(r"[;；,，·•|]", raw) if k.strip(" .;")][:10]

    refs_present = any(s["heading"].lower().strip(" :.") in ("references", "bibliography", "参考文献") for s in sections)

    return {
        "title": title,
        "authors": authors,
        "abstract": _clean_line(abstract)[:4000],
        "keywords": keywords,
        "sections": sections,
        "captions": captions,
        "n_pages": n_pages,
        "n_chars": len(full_text),
        "references_present": refs_present,
        "backend": doc.backend,
    }


# --------------------------------------------------------------------------
# Figure / table cropping
# --------------------------------------------------------------------------
def _is_boundary_block(text: str) -> bool:
    t = _clean_line(text)
    if _is_body_block(t):
        return True
    return _heading_level(t) is not None


def figure_region(caption: dict, blocks_on_page: list[Block], page_w: float, page_h: float):
    """Estimate the graphic region next to a caption (above figures, below tables)."""
    if not caption.get("bbox"):
        return None
    x0, y0, x1, y1 = caption["bbox"]
    kind = caption["kind"]
    # figures sit above their caption, tables below: never include the caption block itself
    top, bottom = (y0, y0) if kind == "figure" else (y1, y1)
    left, right = x0, x1
    if kind == "figure":
        cands = [b for b in blocks_on_page if b.y1 <= y0 + 2]
        cands.sort(key=lambda b: b.y1, reverse=True)
        for b in cands:
            # same column only
            if not (b.x0 < x1 + 4 and b.x1 > x0 - 4):
                continue
            if b.y1 < 0.06 * page_h or b.y0 > 0.94 * page_h:
                break  # running header / footer
            if _is_boundary_block(b.text):
                break
            top = min(top, b.y0)
            left = min(left, b.x0)
            right = max(right, b.x1)
        max_h = 0.58 * page_h
        if y0 - top > max_h:
            top = y0 - max_h
    else:  # table: region below the caption
        cands = [b for b in blocks_on_page if b.y0 >= y1 - 2]
        cands.sort(key=lambda b: b.y0)
        for b in cands:
            if not (b.x0 < x1 + 40 and b.x1 > x0 - 40):
                continue
            if b.y0 > 0.94 * page_h:
                break
            if _heading_level(b.text) is not None or _is_body_block(b.text):
                break
            bottom = max(bottom, b.y1)
            left = min(left, b.x0)
            right = max(right, b.x1)
        max_h = 0.6 * page_h
        if bottom - y1 > max_h:
            bottom = y1 + max_h
    pad = 6.0
    left = max(0.0, left - pad)
    right = min(page_w, right + pad)
    if kind == "figure":
        top = max(0.0, top - pad)
        bottom = min(page_h, bottom - 1.5)   # stop at the caption's top edge
    else:
        top = max(0.0, top + 1.5)            # start at the caption's bottom edge
        bottom = min(page_h, bottom + pad)
    if right - left < 60 or bottom - top < 50:
        return None
    return [round(left, 1), round(top, 1), round(right, 1), round(bottom, 1)]


def _safe_name(label: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", label).strip("_").lower()


def crop_figures(doc: Document, structure: dict, pdf_path: str, out_dir: str,
                 dpi: int = 150, max_items: int = 12) -> list[dict]:
    """Render and crop the graphic region of each caption; returns crop records."""
    os.makedirs(out_dir, exist_ok=True)
    pages_dir = os.path.join(out_dir, "_pages")
    os.makedirs(pages_dir, exist_ok=True)
    by_page: dict[int, list[Block]] = {}
    for b in doc.blocks:
        by_page.setdefault(b.page, []).append(b)

    import p2s_render as R

    results = []
    page_png_cache: dict[int, str] = {}
    for cap in structure.get("captions", [])[:max_items]:
        page = cap["page"]
        rec = {"kind": cap["kind"], "label": cap["label"], "number": cap["number"],
               "page": page, "caption": cap["caption"], "png": None, "bbox": None,
               "status": "not_cropped", "reason": ""}
        if page < 1 or page > len(doc.page_sizes):
            rec["reason"] = "page out of range"
            results.append(rec)
            continue
        pw, ph = doc.page_sizes[page - 1] if page - 1 < len(doc.page_sizes) else (612.0, 792.0)
        if not cap.get("bbox") or not doc.blocks:
            rec["reason"] = "caption has no bounding box (text-only backend)"
            results.append(rec)
            continue
        region = figure_region(cap, by_page.get(page, []), pw, ph)
        if region is None:
            rec["reason"] = "no graphic region found next to caption"
            results.append(rec)
            continue
        out_png = os.path.join(out_dir, "%s_%s.png" % ("fig" if cap["kind"] == "figure" else "tab",
                                                       re.sub(r"[^A-Za-z0-9]+", "_", cap["number"])))
        ok = False
        # 1) render whole page once, crop with PIL
        try:
            from PIL import Image
            if page not in page_png_cache:
                pngs, _backend = R.pdf_pages_to_pngs(pdf_path, pages_dir, prefix="page", dpi=dpi,
                                                     first=page, last=page)
                if pngs:
                    page_png_cache[page] = pngs[0]
            if page in page_png_cache:
                im = Image.open(page_png_cache[page])
                sx = im.width / float(pw)
                sy = im.height / float(ph)
                box = (max(0, int(region[0] * sx)), max(0, int(region[1] * sy)),
                       min(im.width, int(region[2] * sx)), min(im.height, int(region[3] * sy)))
                if box[2] - box[0] > 30 and box[3] - box[1] > 30:
                    im.crop(box).save(out_png)
                    ok = True
        except Exception as exc:  # noqa: BLE001
            rec["reason"] = "PIL crop failed: %s" % exc
        # 2) fitz clip fallback
        if not ok:
            try:
                fitz = _fitz_module()
                d = fitz.open(pdf_path)
                pg = d[page - 1]
                pix = pg.get_pixmap(clip=fitz.Rect(*region), dpi=dpi)
                pix.save(out_png)
                d.close()
                ok = os.path.exists(out_png)
            except Exception:
                ok = False
        # 3) pypdfium2 crop fallback
        if not ok:
            try:
                import pypdfium2 as pdfium
                d = pdfium.PdfDocument(pdf_path)
                pg = d[page - 1]
                # pypdfium2 crop is (left, bottom, right, top) in page coords (origin bottom-left)
                crop = (region[0], ph - region[3], region[2], ph - region[1])
                bitmap = pg.render(scale=dpi / 72.0, crop=crop)
                bitmap.to_pil().save(out_png)
                ok = os.path.exists(out_png)
            except Exception:
                ok = False
        if ok:
            rec["png"] = out_png
            rec["bbox"] = region
            rec["status"] = "cropped"
        else:
            rec["reason"] = rec["reason"] or "no PDF->PNG renderer available for cropping"
        results.append(rec)
    return results


# --------------------------------------------------------------------------
# Native table data (optional accelerator: PyMuPDF page.find_tables)
# --------------------------------------------------------------------------
def _clean_cell(v) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def normalize_table_rows(rows, paper_nums: set | None = None):
    """Validate detected table rows into {'headers', 'rows', 'source'} or None.

    Accepted only when the grid is rectangular, 2-8 columns wide, 2-17 rows
    tall, every cell is short, most cells are non-empty and (when ``paper_nums``
    is given) every number in it also occurs in the paper text.
    """
    if not rows:
        return None
    grid = [[_clean_cell(c) for c in r] for r in rows if r is not None]
    grid = [r for r in grid if any(r)]
    if len(grid) < 2:
        return None
    ncol = max(len(r) for r in grid)
    grid = [r + [""] * (ncol - len(r)) for r in grid]
    keep = [c for c in range(ncol) if any(r[c] for r in grid)]     # drop empty columns
    grid = [[r[c] for c in keep] for r in grid]
    ncol = len(grid[0])
    if not (2 <= ncol <= 8) or not (2 <= len(grid) <= 17):
        return None
    cells = [c for r in grid for c in r]
    if any(len(c) > 80 for c in cells) or sum(1 for c in cells if c) < 0.6 * len(cells):
        return None
    if sum(1 for c in grid[0] if c) < max(2, ncol // 2):
        return None
    if paper_nums is not None:
        import p2s_evidence as EVX
        for c in cells:
            if EVX.numbers_not_in_paper(c, paper_nums):
                return None
    return {"headers": grid[0], "rows": grid[1:], "source": "pymupdf-find_tables"}


def extract_table_grids(pdf_path: str, structure: dict, crops: list | None = None) -> dict:
    """Detect native table grids for table captions with PyMuPDF ``page.find_tables``.

    Returns ``{caption label: {'headers', 'rows', 'source', 'bbox'}}``.  Without
    PyMuPDF (or when no reliable grid is found) the dict is empty and the
    cropped table image is used instead.
    """
    fitz = _fitz_module()
    if fitz is None:
        return {}
    try:
        import p2s_evidence as EVX
        doc = fitz.open(pdf_path)
    except Exception:
        return {}
    crop_by_label = {c.get("label"): c for c in (crops or [])}
    try:
        all_text = [doc[p].get_text("text") or "" for p in range(doc.page_count)]
    except Exception:
        all_text = []
    nums = EVX.paper_numbers(EVX.norm_ws("\n".join(all_text)))
    out = {}
    try:
        for cap in structure.get("captions") or []:
            if cap.get("kind") != "table":
                continue
            page_no = int(cap.get("page") or 0)
            if page_no < 1 or page_no > doc.page_count:
                continue
            region = (crop_by_label.get(cap.get("label")) or {}).get("bbox")
            try:
                import contextlib
                import io
                with contextlib.redirect_stdout(io.StringIO()):   # PyMuPDF prints an advert hint
                    found = doc[page_no - 1].find_tables()
                tables = list(getattr(found, "tables", found) or [])
            except Exception:
                continue
            best = None
            for t in tables:
                try:
                    bb = [float(v) for v in t.bbox]
                except Exception:
                    continue
                if region is not None:
                    ix = min(bb[2], region[2]) - max(bb[0], region[0])
                    iy = min(bb[3], region[3]) - max(bb[1], region[1])
                    if ix <= 0 or iy <= 0:
                        continue
                    score = ix * iy
                else:
                    cbb = cap.get("bbox")
                    if cbb and bb[1] < cbb[3] - 2:       # a table sits below its caption
                        continue
                    score = getattr(t, "row_count", 0) * getattr(t, "col_count", 0)
                if best is None or score > best[0]:
                    best = (score, t, bb)
            if best is None:
                continue
            try:
                rows = best[1].extract() or []
            except Exception:
                continue
            grid = normalize_table_rows(rows, nums)
            if grid:
                grid["bbox"] = [round(v, 1) for v in best[2]]
                out[cap["label"]] = grid
    finally:
        try:
            doc.close()
        except Exception:
            pass
    return out


def text_stats(full_text: str) -> dict:
    words = re.findall(r"[A-Za-z0-9]+", full_text)
    return {"chars": len(full_text), "words": len(words)}
