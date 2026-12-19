#!/usr/bin/env python3
"""p2s_build.py - assemble an editable PPTX from a slide spec + template/deck.

Rules baked in here
-------------------
* The organizer's template (master, layouts, theme, footer shapes) is kept
  intact; new slides are appended to the template package and reference its
  own layouts through real placeholders.
* When a starting deck is supplied, its existing slides are adapted in place
  (placeholders rewritten, unused placeholders removed, non-placeholder design
  shapes preserved); extra slides are appended with the deck's own layouts.
* Text is fitted deterministically: estimated line wrap + font shrink within a
  floor (default 12 pt); residual overflow is reported, never hidden.
* Figures/tables come from the paper crop pipeline (never invented); every
  slide carries speaker notes and a source credit line.
"""
from __future__ import annotations

import json
import os
import re

import p2s_pptx as E
from p2s_spec import compose_notes_text, clean_ws, valid_table_data
from p2s_pptx import _is_cjk_char

EMU_IN = E.EMU_PER_INCH
EMU_PT = E.EMU_PER_PT

# --------------------------------------------------------------------------
# Text measurement / fitting
# --------------------------------------------------------------------------
_INSET_LR = 91440   # 0.1 in default text inset
_INSET_TB = 45720   # 0.05 in


def _strip_md(text: str) -> str:
    return re.sub(r"\*\*(.+?)\*\*", r"\1", text or "")


def _char_em(ch: str) -> float:
    if _is_cjk_char(ch):
        return 1.0
    if ch == " ":
        return 0.28
    if ch.isdigit():
        return 0.56
    if ch.isupper():
        return 0.68
    if ch.islower():
        return 0.52
    if ch in "ilI.,;:'|!()[]":
        return 0.30
    if ch in "mwMW":
        return 0.88
    return 0.50


def _wrap_count(text: str, font_pt: float, width_pt: float, bold_factor: float = 1.0) -> int:
    """Greedy line count estimate for one paragraph."""
    text = _strip_md(text)
    if not text.strip():
        return 1
    limit = max(10.0, width_pt / max(1e-6, font_pt) / bold_factor)  # max em per line
    lines, cur = 1, 0.0
    # tokens: CJK chars break anywhere; latin words stay together
    toks = re.findall(r"[\u2E80-\u9FFF\uFF00-\uFFEF\u3000-\u303F]|[^\s\u2E80-\u9FFF\uFF00-\uFFEF\u3000-\u303F]+\s*|\s+", text)
    for tok in toks:
        w = sum(_char_em(c) for c in tok)
        if tok.isspace():
            cur += w
            continue
        if cur + w <= limit:
            cur += w
        else:
            # single very long word: split
            if w > limit:
                for c in tok:
                    cw = _char_em(c)
                    if cur + cw > limit:
                        lines += 1
                        cur = cw
                    else:
                        cur += cw
            else:
                lines += 1
                cur = w
    return lines


def estimate_height_pt(paragraphs, size_for_level, width_emu: int) -> float:
    """Estimated rendered height (pt) of paragraphs in a text frame."""
    width_pt = max(20.0, (width_emu - 2 * _INSET_LR) / EMU_PT)
    total = 0.0
    for p in paragraphs:
        spec = {"text": p, "level": 0} if isinstance(p, str) else p
        lvl = int(spec.get("level", 0) or 0)
        pt = float(spec.get("size") or size_for_level.get(lvl, size_for_level.get(0, 18)))
        w = width_pt - 0.32 * 72 * min(lvl, 3)
        lines = _wrap_count(str(spec.get("text", "")), pt, w)
        total += lines * pt * 1.21 + 0.30 * pt
    return total


def fit_paragraphs(paragraphs, geom, base_sizes: dict, min_pt: float = 12.0,
                   explicit_sizes: bool = False) -> tuple[list, dict]:
    """Pick a font scale so the paragraphs fit the box; returns (paras, meta)."""
    x, y, cx, cy = geom
    avail_h = (cy - 2 * _INSET_TB) / EMU_PT
    if explicit_sizes:
        h = estimate_height_pt(paragraphs, {}, cx)
        return paragraphs, {"font_pt": None, "shrunk": False, "fits": h <= avail_h * 1.02,
                            "height_pt": round(h, 1), "avail_pt": round(avail_h, 1), "scale": 1.0}
    base0 = float(base_sizes.get(0, 18))
    scale = 1.0
    chosen = None
    for _ in range(40):
        sizes = {lvl: max(min_pt, round(sz * scale, 1)) for lvl, sz in base_sizes.items()}
        h = estimate_height_pt(paragraphs, sizes, cx)
        chosen = (scale, sizes, h)
        if h <= avail_h * 0.97:
            break
        scale -= 0.05
        if base0 * scale < min_pt:
            break
    scale, sizes, h = chosen
    shrunk = scale < 0.999
    if not shrunk:
        return paragraphs, {"font_pt": round(base0, 1), "shrunk": False, "fits": True,
                            "height_pt": round(h, 1), "avail_pt": round(avail_h, 1), "scale": 1.0}
    out = []
    for p in paragraphs:
        spec = {"text": p, "level": 0} if isinstance(p, str) else dict(p)
        lvl = int(spec.get("level", 0) or 0)
        spec["size"] = sizes.get(lvl, sizes.get(0, min_pt))
        out.append(spec)
    return out, {"font_pt": sizes.get(0, min_pt), "shrunk": True, "fits": h <= avail_h * 1.02,
                 "height_pt": round(h, 1), "avail_pt": round(avail_h, 1), "scale": round(scale, 2)}


# --------------------------------------------------------------------------
# Layout classification / selection
# --------------------------------------------------------------------------
CONTENT_TYPES = ("body", "obj", "tbl", "chart", "dgm", "media", "clipArt")
TEXT_ROLES = ("outline", "bullets", "section", "closing")


def classify_layout(li: dict) -> dict:
    phs = li.get("placeholders") or []
    title = next((p for p in phs if p["ph_type"] in ("title", "ctrTitle")), None)
    sub = next((p for p in phs if p["ph_type"] == "subTitle"), None)
    bodies = [p for p in phs if p["ph_type"] in CONTENT_TYPES]
    pics = [p for p in phs if p["ph_type"] == "pic"]
    return {"title": title, "subtitle": sub, "bodies": bodies, "pics": pics}


def _name_score(name: str, words) -> int:
    n = (name or "").lower()
    return 15 if any(w.lower() in n for w in words) else 0


def score_layout(role: str, has_bullets: bool, has_figure: bool, li: dict, cls: dict, order: int):
    """Return (score, mode) for using layout ``li`` for a slide of ``role``."""
    name = li.get("name", "")
    ltype = (li.get("type") or "").lower()
    has_title = cls["title"] is not None
    nb, npic = len(cls["bodies"]), len(cls["pics"])
    score = 0
    mode = "single"
    if role == "title":
        if cls["title"] is not None and cls["title"]["ph_type"] == "ctrTitle":
            score += 60
        if cls["subtitle"] is not None:
            score += 40
        if ltype == "title":
            score += 30
        score += _name_score(name, ["title slide", "cover", "标题幻灯片", "封面"])
        if nb and not cls["subtitle"]:
            score += 5
        mode = "title"
    elif role == "section":
        if ltype == "sechead":
            score += 70
        score += _name_score(name, ["section", "divider", "节标题", "章节"])
        if has_title:
            score += 10
        mode = "section"
    elif has_figure:
        if npic and nb >= 1:
            score += 75 if not has_bullets else 55
            mode = "pic_caption"
        if nb >= 2:
            score += 60 if has_bullets else 35
            if score < 60:
                mode = "two_col"
            elif has_bullets:
                mode = "two_col"
        elif nb == 1 and not npic:
            score += 35
            mode = "single"
        if ltype in ("obj", "tx", "twoobj", "pictx"):
            score += 10
        score += _name_score(name, ["two content", "picture", "两栏", "图片", "content"])
        if ltype == "blank":
            score -= 80
        if "vertical" in name.lower() or "竖排" in name:
            score -= 40
    else:  # text-only roles
        if has_title and nb >= 1:
            score += 50
        if nb == 1:
            score += 25
        if nb >= 2:
            score -= 5
        if ltype in ("obj", "tx", "body"):
            score += 25
        if ltype == "sechead":
            score += 5
        if ltype == "blank":
            score -= 80
        score += _name_score(name, ["title and content", "content", "bullets", "标题和内容", "内容"])
        if "vertical" in name.lower() or "竖排" in name:
            score -= 40
        mode = "single"
    return score, mode


def choose_layout(slide_spec: dict, layouts: list[dict]):
    """Pick (layout_info, mode) for a spec slide."""
    role = slide_spec.get("role", "bullets")
    has_fig = bool((slide_spec.get("figure") or slide_spec.get("table") or {}).get("png")) or \
        bool(valid_table_data(slide_spec.get("table_data")))
    has_bul = bool(slide_spec.get("bullets"))
    best = None
    for order, li in enumerate(layouts):
        cls = classify_layout(li)
        sc, mode = score_layout(role, has_bul, has_fig, li, cls, order)
        key = (sc, -order)
        if best is None or key > best[0]:
            best = (key, li, mode, cls)
    if best is None:
        raise E.PptxError("template has no usable slide layouts")
    return best[1], best[2], best[3]


# --------------------------------------------------------------------------
# Geometry helpers
# --------------------------------------------------------------------------
def _layout_ph(li: dict, ph_type: str, ph_idx=None):
    for p in li.get("placeholders") or []:
        if p["ph_type"] == ph_type and (ph_idx is None or str(p["ph_idx"]) == str(ph_idx)):
            return p
    return None


def resolve_geom(pkg: E.Pptx, part: str, li: dict, shape: dict):
    g = shape.get("geom")
    if g:
        return g
    p = _layout_ph(li, shape.get("ph_type"), shape.get("ph_idx"))
    if p and p.get("geom"):
        return p["geom"]
    return (609600, 1737360, 10972800, 4815840)


def _ph_attrs_of(pkg: E.Pptx, part: str, shape_id: int) -> dict:
    el = pkg.get_shape_el(part, shape_id)
    if el is None:
        return {}
    ph = None
    for ch in el.iter():
        if E._local(ch.tag) == "ph":
            ph = ch
            break
    return dict(ph.attrib) if ph is not None else {}


def _is_title_ph(t: str) -> bool:
    return t in ("title", "ctrTitle")


def _is_content_ph(t: str) -> bool:
    return t in CONTENT_TYPES or t == "pic" or t == "subTitle"


# --------------------------------------------------------------------------
# Slide filling
# --------------------------------------------------------------------------
def _caption_paragraphs(label: str, caption: str, credit: str, max_len: int = 230) -> list[dict]:
    cap = clean_ws(caption or "")
    # strip the leading "Fig. 2." / "Table 1." from the caption (label is shown in bold)
    cap = re.sub(r"^\s*(?:Fig(?:ure)?\.?|Table|图|表)\s*[0-9A-Za-zIVXLC]+\s*[.:：|\-–—]?\s*", "", cap, flags=re.I)
    if len(cap) > max_len:
        cut = cap[:max_len]
        cut = cut.rsplit(" ", 1)[0].rstrip(",;:")
        cap = cut + " \u2026"
    paras = [{"text": ("**%s**  %s" % (label, cap)).strip(), "size": 10.0, "color": "404040", "bullet": False}]
    if credit:
        paras.append({"text": "Source: " + credit, "size": 8.5, "color": "7F7F7F", "bullet": False})
    return paras


def _fill_title(pkg: E.Pptx, part: str, li: dict, slide_spec: dict, used: set, report: dict, lang: str):
    shapes = pkg.slide_shapes(part)
    title_shapes = [s for s in shapes if s["is_placeholder"] and _is_title_ph(s["ph_type"])]
    title_text = clean_ws(slide_spec.get("title", ""))
    role = slide_spec.get("role", "bullets")
    if title_shapes:
        ts = title_shapes[0]
        geom = resolve_geom(pkg, part, li, ts)
        base = pkg.effective_size(li["part"], ts["ph_type"], 0)
        paras, meta = fit_paragraphs([{"text": title_text}], geom, {0: base}, min_pt=14.0)
        pkg.set_paragraphs(part, ts["id"], paras)
        used.add(ts["id"])
        report["title_font_pt"] = meta["font_pt"]
        report["title_fit"] = meta
    else:
        # no title placeholder in this layout: add a text box in the title band
        w, h = pkg.slide_size()
        geom = (int(0.05 * w), int(0.04 * h), int(0.9 * w), int(0.16 * h))
        base = 30.0
        paras, meta = fit_paragraphs([{"text": title_text, "bold": True}], geom, {0: base}, min_pt=14.0)
        sid = pkg.add_textbox(part, *geom, paras, name="Title", anchor="b")
        used.add(sid)
        report["title_font_pt"] = meta["font_pt"]
        report["title_fit"] = meta
        report.setdefault("warnings", []).append("layout has no title placeholder; title placed in a text box")


def _fill_subtitle(pkg: E.Pptx, part: str, li: dict, slide_spec: dict, used: set, report: dict):
    subs = [p for p in (slide_spec.get("subtitle") or [])]
    shapes = pkg.slide_shapes(part)
    sub_shapes = [s for s in shapes if s["is_placeholder"] and s["ph_type"] == "subTitle"]
    bodies = [s for s in shapes if s["is_placeholder"] and s["ph_type"] in CONTENT_TYPES]
    target = sub_shapes[0] if sub_shapes else (bodies[0] if bodies else None)
    if target is None:
        w, h = pkg.slide_size()
        geom = (int(0.15 * w), int(0.5 * h), int(0.7 * w), int(0.2 * h))
        pkg.add_textbox(part, *geom, subs, name="Subtitle", anchor="t")
        return
    geom = resolve_geom(pkg, part, li, target)
    base = pkg.effective_size(li["part"], target["ph_type"], 0)
    paras = []
    for s in subs:
        if isinstance(s, str):
            paras.append({"text": s})
        else:
            q = dict(s)
            paras.append(q)
    if any("size" not in p for p in paras):
        paras, meta = fit_paragraphs(paras, geom, {0: base}, min_pt=12.0)
        report["subtitle_fit"] = meta
    pkg.set_paragraphs(part, target["id"], paras)
    used.add(target["id"])


def _fill_bullets(pkg: E.Pptx, part: str, li: dict, slide_spec: dict, shape: dict, used: set,
                  report: dict, width_override=None) -> dict:
    bullets = slide_spec.get("bullets") or []
    paras = []
    for b in bullets:
        if isinstance(b, str):
            paras.append({"text": b, "level": 0})
        else:
            q = dict(b)
            q.pop("full_text", None)
            paras.append(q)
    geom = resolve_geom(pkg, part, li, shape)
    if width_override is not None:
        geom = width_override
    base_sizes = {}
    for lvl in range(0, 5):
        base_sizes[lvl] = pkg.effective_size(li["part"], shape["ph_type"], lvl)
    paras, meta = fit_paragraphs(paras, geom, base_sizes, min_pt=12.0)
    # if the template's body style defines no bullet, add explicit bullets at levels 0-1
    if not pkg.body_has_bullets(li["part"], shape["ph_type"], 0):
        for q, raw in zip(paras, bullets):
            lvl = int((raw.get("level", 0) if isinstance(raw, dict) else 0) or 0)
            txt = str(raw.get("text") if isinstance(raw, dict) else raw)
            if lvl <= 1 and not txt.lstrip().startswith(("-", "\u2022", "\u2013")):
                q["bullet"] = "\u2022" if lvl == 0 else "\u2013"
    pkg.set_paragraphs(part, shape["id"], paras)
    used.add(shape["id"])
    report["body_font_pt"] = meta["font_pt"]
    report["body_fit"] = meta
    return meta


def _place_caption(pkg: E.Pptx, part: str, x: int, y: int, cx: int, cy: int, paras: list, used: set) -> int:
    # tiny padding textbox under the picture
    return pkg.add_textbox(part, x, y, cx, cy, paras, name="FigureCaption", anchor="t")


# --------------------------------------------------------------------------
# Native tables (spec "table_data")
# --------------------------------------------------------------------------
TABLE_FONT_STEPS = (16.0, 15.0, 14.0, 13.0, 12.0, 11.0, 10.0, 9.0)
TABLE_MIN_FONT_PT = 9.0


def _table_rows(table_data: dict) -> list[list[str]]:
    headers = [clean_ws(str(c)) for c in (table_data.get("headers") or [])]
    rows = [[clean_ws(str(c)) for c in r] for r in (table_data.get("rows") or [])]
    return [headers] + rows


def _text_em(text: str) -> float:
    return sum(_char_em(ch) for ch in _strip_md(str(text)))


def _word_em(text: str) -> float:
    return max((sum(_char_em(ch) for ch in w) for w in _strip_md(str(text)).split()), default=0.0)


def _table_metrics(rows, box_w_emu: int, box_h_emu: int, fs: float) -> dict:
    """Column widths and row heights (EMU) for a grid rendered at ``fs`` pt.

    A column is never narrower than its widest word at this font size, so
    renderers do not break words in the middle.  ``too_wide`` is True when
    those minimum widths do not fit the box at this font size.
    """
    nrow, ncol = len(rows), len(rows[0])
    w_pt, h_pt = box_w_emu / EMU_PT, box_h_emu / EMU_PT
    want, need = [], []
    for c in range(ncol):
        mx = mw = 0.0
        for r in range(nrow):
            t = rows[r][c]
            if not t:
                continue
            b = 1.10 if r == 0 else 1.0
            mx = max(mx, _text_em(t) * b + 1.0)
            mw = max(mw, _word_em(t) * b)
        want.append(min(mx, 26.0))
        need.append(mw * fs + 14.0)
    tot = sum(want) or 1.0
    if sum(need) > w_pt + 0.5:
        return {"col_widths": [], "row_heights": [], "height_pt": float("inf"), "avail_pt": h_pt,
                "too_wide": True}
    base = [w_pt * w / tot for w in want]
    col_pt = [max(base[c], need[c]) for c in range(ncol)]
    if sum(col_pt) > w_pt:
        # floors pushed the total over the box: shrink the slack above each floor
        slack = [col_pt[c] - need[c] for c in range(ncol)]
        tot_slack = sum(slack)
        k = (w_pt - sum(need)) / tot_slack if tot_slack > 0 else 0.0
        col_pt = [need[c] + slack[c] * max(0.0, k) for c in range(ncol)]
    else:
        extra = w_pt - sum(col_pt)
        base_sum = sum(col_pt)
        col_pt = [c + extra * c / base_sum for c in col_pt]
    row_pt = []
    for ri in range(nrow):
        lines = 1
        for ci in range(ncol):
            t = rows[ri][ci]
            if t:
                lines = max(lines, _wrap_count(t, fs, max(18.0, col_pt[ci] - 14.0),
                                               bold_factor=1.10 if ri == 0 else 1.0))
        row_pt.append(lines * fs * 1.22 + 7.0)
    return {"col_widths": [int(round(c * EMU_PT)) for c in col_pt],
            "row_heights": [int(round(r * EMU_PT)) for r in row_pt],
            "height_pt": sum(row_pt), "avail_pt": h_pt, "too_wide": False}


def plan_table(rows, box_w_emu: int, box_h_emu: int, font_steps=TABLE_FONT_STEPS, force_last=False):
    """Pick the largest font size at which the native table fits the box; None if it never does."""
    if not rows or len(rows) < 2 or len(rows[0]) < 2:
        return None
    ncol = len(rows[0])
    if box_w_emu / EMU_PT < 100 or box_h_emu / EMU_PT < 36:
        return None
    for k, fs in enumerate(font_steps):
        m = _table_metrics(rows, box_w_emu, box_h_emu, fs)
        if m["too_wide"]:
            continue
        if m["height_pt"] <= m["avail_pt"] - 2.0 or (force_last and k == len(font_steps) - 1):
            return {"font_pt": fs, "col_widths": m["col_widths"], "row_heights": m["row_heights"],
                    "n_rows": len(rows), "n_cols": ncol, "height_pt": round(m["height_pt"], 1)}
    return None


def _place_graphic(pkg: E.Pptx, part: str, box, fig, table_data, can_table: bool, has_fig: bool,
                   name: str = "Figure", ph_attrs=None, descr: str = "") -> tuple:
    """Place a native table when ``table_data`` fits the box, else the cropped picture."""
    x, y, cx, cy = box
    if can_table:
        rows = _table_rows(table_data)
        plan = plan_table(rows, cx, cy)
        fits = plan is not None
        if plan is None and not has_fig:
            plan = plan_table(rows, cx, cy, font_steps=(TABLE_MIN_FONT_PT,), force_last=True)
        if plan is not None:
            h = sum(plan["row_heights"])
            sid = pkg.add_table(part, x, y, cx, h, rows, font_pt=plan["font_pt"], header=True, name="Table",
                                col_widths=plan["col_widths"], row_heights=plan["row_heights"])
            pl = {"mode": "native_table", "rows": plan["n_rows"], "cols": plan["n_cols"],
                  "font_pt": plan["font_pt"], "fits": fits}
            return sid, (x, y, cx, h), pl
    if has_fig:
        sid, actual = pkg.add_picture(part, fig["png"], x, y, cx, cy, name=name, ph_attrs=ph_attrs, descr=descr)
        return sid, actual, {"mode": "picture"}
    return None, None, {"mode": "none"}


def _fill_figure(pkg: E.Pptx, part: str, li: dict, slide_spec: dict, mode: str, used: set,
                 report: dict, opts: dict):
    role = slide_spec.get("role")
    fig = slide_spec.get("figure") or slide_spec.get("table")
    table_data = slide_spec.get("table_data")
    can_table = bool(table_data) and valid_table_data(table_data) and (role == "table" or bool(slide_spec.get("table")))
    shapes = pkg.slide_shapes(part)
    bodies = sorted([s for s in shapes if s["is_placeholder"] and s["ph_type"] in CONTENT_TYPES],
                    key=lambda s: (str(s["ph_idx"] or "0"), s["id"]))
    pics = [s for s in shapes if s["is_placeholder"] and s["ph_type"] == "pic"]
    title_text = clean_ws(slide_spec.get("title", ""))
    bullets = slide_spec.get("bullets") or []
    has_fig = bool(fig and fig.get("png") and os.path.exists(fig["png"]))
    has_graphic = has_fig or can_table
    if not has_graphic:
        report.setdefault("warnings", []).append(
            "figure image unavailable for this slide: %s" % (slide_spec.get("figure_missing") or "no png"))
    label = (fig or {}).get("label", "")
    caption = (fig or {}).get("caption", "")
    credit = (fig or {}).get("credit", "")
    show_caption = bool(slide_spec.get("caption_on_slide", True) and opts.get("captions", True)
                        and (caption or label))

    # ---------------- bullet column -------------------------------------
    bullet_shape = bodies[0] if bodies else None
    if bullets and bullet_shape is not None:
        if mode == "single" and has_graphic:
            # single content area: shrink the bullet column to the left 42%
            g = resolve_geom(pkg, part, li, bullet_shape)
            x, y, cx, cy = g
            new_geom = (x, y, int(cx * 0.42), cy)
            pkg.set_shape_geometry(part, bullet_shape["id"], new_geom)
            _fill_bullets(pkg, part, li, slide_spec, bullet_shape, used, report, width_override=new_geom)
        else:
            _fill_bullets(pkg, part, li, slide_spec, bullet_shape, used, report)
    elif bullets and bullet_shape is None:
        # no content placeholder on this slide: add a text box on the left
        w, h = pkg.slide_size()
        geom = (int(0.05 * w), int(0.24 * h), int(0.42 * w), int(0.66 * h))
        paras = [({"text": b} if isinstance(b, str) else {k: v for k, v in b.items() if k != "full_text"})
                 for b in bullets]
        base = {0: 18.0, 1: 16.0}
        paras, meta = fit_paragraphs(paras, geom, base, min_pt=12.0)
        sid = pkg.add_textbox(part, *geom, paras, name="Bullets")
        used.add(sid)
        report["body_font_pt"] = meta["font_pt"]
        report["body_fit"] = meta

    if not has_graphic:
        # text-only fallback: leave the caption as a note in the report
        if caption:
            report.setdefault("warnings", []).append("caption kept in evidence map only: " + caption[:120])
        return

    # ---------------- picture / table placement -------------------------
    w, h = pkg.slide_size()
    if mode == "pic_caption" and pics:
        # layout has a picture placeholder: fill it and put the caption in a text placeholder
        pshape = pics[0]
        g = resolve_geom(pkg, part, li, pshape)
        x, y, cx, cy = g
        cap_h = int(0.95 * EMU_IN) if show_caption else 0
        box = (x, y, cx, cy - cap_h)
        attrs = _ph_attrs_of(pkg, part, pshape["id"])
        pkg.remove_shape(part, pshape["id"])
        used.discard(pshape["id"])
        sid, actual, placement = _place_graphic(pkg, part, box, fig, table_data, can_table, has_fig,
                                                name="Figure", ph_attrs=attrs,
                                                descr="%s %s" % (label, caption[:120]))
        used.add(sid)
        report["figure_placement"] = {
            "mode": "native_table" if placement["mode"] == "native_table" else "pic_placeholder", "geom": actual}
        if placement["mode"] == "native_table":
            report["table_placement"] = placement
        cap_body = None
        if show_caption and bodies and not bullets:
            cap_body = bodies[-1]
        if cap_body is not None and show_caption:
            paras = _caption_paragraphs(label, caption, credit)
            pkg.set_paragraphs(part, cap_body["id"], paras)
            used.add(cap_body["id"])
            report["caption_place"] = "body_placeholder"
        elif show_caption:
            cg = (x, y + cy - cap_h, cx, cap_h)
            _place_caption(pkg, part, *cg, _caption_paragraphs(label, caption, credit), used)
            report["caption_place"] = "textbox_under_picture"
    else:
        # two_col: picture occupies the 2nd content placeholder; single: right half of the body box
        target = None
        if mode == "two_col" and len(bodies) >= 2:
            target = bodies[1]
        elif mode == "single" or not bullet_shape:
            target = bodies[1] if len(bodies) >= 2 else (bodies[0] if bodies else None)
        if mode == "two_col" and len(bodies) >= 2:
            g = resolve_geom(pkg, part, li, bodies[1])
            attrs = _ph_attrs_of(pkg, part, bodies[1]["id"])
            if bullets:
                used.discard(bodies[1]["id"])
            pkg.remove_shape(part, bodies[1]["id"])
            used.discard(bodies[1]["id"])
        elif bullet_shape is not None and bullets:
            bg = resolve_geom(pkg, part, li, bullet_shape)
            x, y, cx, cy = bg
            g = (x + int(cx * 0.45), y, int(cx * 0.55), cy)
            attrs = None
        elif target is not None:
            g = resolve_geom(pkg, part, li, target)
            attrs = _ph_attrs_of(pkg, part, target["id"])
            pkg.remove_shape(part, target["id"])
            used.discard(target["id"])
        else:
            g = (int(0.45 * w), int(0.2 * h), int(0.5 * w), int(0.6 * h))
            attrs = None
        x, y, cx, cy = g
        cap_h = int(0.95 * EMU_IN) if show_caption else 0
        box = (x, y, cx, cy - cap_h)
        sid, actual, placement = _place_graphic(pkg, part, box, fig, table_data, can_table, has_fig,
                                                name="Figure", ph_attrs=attrs,
                                                descr="%s %s" % (label, caption[:120]))
        used.add(sid)
        if placement["mode"] == "native_table":
            report["figure_placement"] = {"mode": "native_table", "geom": actual}
            report["table_placement"] = placement
        else:
            report["figure_placement"] = {"mode": mode, "geom": actual}
        if show_caption:
            cg = (x, y + cy - cap_h, cx, cap_h)
            _place_caption(pkg, part, *cg, _caption_paragraphs(label, caption, credit), used)
            report["caption_place"] = "textbox_under_picture"


def fill_slide(pkg: E.Pptx, part: str, li: dict, slide_spec: dict, mode: str, report: dict,
               lang: str, opts: dict | None = None):
    opts = opts or {}
    used: set = set()
    role = slide_spec.get("role", "bullets")
    if slide_spec.get("title"):
        _fill_title(pkg, part, li, slide_spec, used, report, lang)
    if role == "title" and slide_spec.get("subtitle"):
        _fill_subtitle(pkg, part, li, slide_spec, used, report)
    if role == "section" and slide_spec.get("bullets"):
        shapes = pkg.slide_shapes(part)
        bodies = [s for s in shapes if s["is_placeholder"] and s["ph_type"] in CONTENT_TYPES]
        if bodies:
            _fill_bullets(pkg, part, li, slide_spec, bodies[0], used, report)
    elif role not in ("title", "section"):
        if slide_spec.get("figure") or slide_spec.get("table") or role in ("figure", "table") \
                or slide_spec.get("table_data"):
            _fill_figure(pkg, part, li, slide_spec, mode, used, report, opts)
        elif slide_spec.get("bullets"):
            shapes = pkg.slide_shapes(part)
            bodies = sorted([s for s in shapes if s["is_placeholder"] and s["ph_type"] in CONTENT_TYPES],
                            key=lambda s: (str(s["ph_idx"] or "0"), s["id"]))
            if bodies:
                _fill_bullets(pkg, part, li, slide_spec, bodies[0], used, report)
            else:
                w, h = pkg.slide_size()
                geom = (int(0.06 * w), int(0.24 * h), int(0.88 * w), int(0.66 * h))
                paras = [({"text": b} if isinstance(b, str) else {k: v for k, v in b.items() if k != "full_text"})
                         for b in slide_spec["bullets"]]
                base = {0: 20.0, 1: 18.0}
                paras, meta = fit_paragraphs(paras, geom, base, min_pt=12.0)
                sid = pkg.add_textbox(part, *geom, paras, name="Body")
                used.add(sid)
                report["body_font_pt"] = meta["font_pt"]
                report["body_fit"] = meta
                report.setdefault("warnings", []).append("layout has no content placeholder; body placed in a text box")
    # remove unused placeholders (stale draft prompts, spare slots)
    removed = []
    for s in pkg.slide_shapes(part):
        if s["is_placeholder"] and s["id"] not in used:
            pkg.remove_shape(part, s["id"])
            removed.append("%s:%s" % (s["ph_type"], s["ph_idx"]))
    report["removed_placeholders"] = removed
    # speaker notes
    notes_text = compose_notes_text(slide_spec.get("notes"))
    if notes_text.strip():
        pkg.set_notes(part, notes_text, lang="zh-CN" if lang == "zh" else "en-US")
    report["notes_chars"] = len(notes_text)
    return report


# --------------------------------------------------------------------------
# Deck build orchestration
# --------------------------------------------------------------------------
def _layout_map(pkg: E.Pptx) -> dict:
    return {li["part"]: li for li in pkg.layouts()}


def build_deck(spec: dict, out_pptx: str, template_path: str | None = None,
               starting_deck_path: str | None = None, opts: dict | None = None) -> dict:
    """Build the deck; returns a build report (also written as JSON by the CLI)."""
    opts = opts or {}
    lang = spec.get("language") or "en"
    slides = spec.get("slides") or []
    report = {
        "schema_version": "p2s-build-report/v1",
        "out_pptx": out_pptx,
        "base": None, "adapt_mode": False,
        "slides": [], "warnings": [], "errors": [],
        "template_preserved": None,
    }
    if starting_deck_path and os.path.exists(starting_deck_path):
        pkg = E.Pptx.open(starting_deck_path)
        report["base"] = os.path.basename(starting_deck_path)
        report["adapt_mode"] = True
    elif template_path and os.path.exists(template_path):
        pkg = E.Pptx.open(template_path)
        report["base"] = os.path.basename(template_path)
    else:
        pkg = E.default_template()
        report["base"] = "(embedded default 16:9 template)"
        report["warnings"].append("no organizer template/deck found: used the embedded default template")

    # East-Asian typeface for CJK runs: template theme EA font -> installed CJK font -> None + warning
    report["ea_font"] = None
    report["ea_font_source"] = "not-needed"
    needs_cjk = E._has_cjk(json.dumps(slides, ensure_ascii=False))
    if not needs_cjk:
        # a starting deck may carry CJK design text even when the spec is English
        for part in pkg.slide_parts():
            if E._has_cjk("".join((t.text or "") for t in pkg.tree(part).iter(E.A("t")))):
                needs_cjk = True
                break
    if needs_cjk:
        tf = pkg.theme_fonts()
        face, src = E.resolve_ea_font(tf.get("ea_minor") or tf.get("ea_major"))
        pkg.ea_font = face
        report["ea_font"] = face
        report["ea_font_source"] = src
        if src == "none":
            report["warnings"].append(
                "no CJK-capable font found (theme EA font empty; none of Microsoft YaHei / SimSun / "
                "Noto Sans CJK SC / ... installed): CJK runs keep the theme font")
        elif src == "assumed":
            report["warnings"].append("font installation could not be probed; assumed CJK font %r is usable" % face)

    # template/deck structure record for the fidelity check
    before = {
        "layouts": [(l["name"], l["type"], len(l["placeholders"])) for l in pkg.layouts()],
        "masters": len(pkg.master_parts()),
        "slide_size": pkg.slide_size(),
        "theme_fonts": pkg.theme_fonts(),
    }
    report["template_preserved"] = before

    existing = pkg.slide_parts()
    if not report["adapt_mode"]:
        if existing:
            report["template_sample_slides_removed"] = len(existing)
            pkg.remove_all_slides()
        existing = []

    lmap = _layout_map(pkg)
    n_spec = len(slides)
    n_exist = len(existing)
    if report["adapt_mode"] and n_exist > n_spec:
        for extra in existing[n_spec:]:
            pkg.remove_slide(extra)
            report.setdefault("removed_base_slides", []).append(extra)
        existing = existing[:n_spec]
    # remember the layouts used by the starting deck for appended slides
    base_layouts = [pkg.layout_for_slide(p) for p in existing]

    for i, sl in enumerate(slides):
        entry = {"index": i + 1, "id": sl.get("id"), "role": sl.get("role", "bullets"),
                 "title": sl.get("title", ""), "warnings": []}
        if report["adapt_mode"] and i < len(existing):
            part = existing[i]
            lpart = pkg.layout_for_slide(part)
            li = lmap.get(lpart) or pkg.layout_info(lpart)
            # mode: inspect the existing slide's own placeholders
            shapes = pkg.slide_shapes(part)
            nb = len([s for s in shapes if s["is_placeholder"] and s["ph_type"] in CONTENT_TYPES])
            npic = len([s for s in shapes if s["is_placeholder"] and s["ph_type"] == "pic"])
            has_fig = bool((sl.get("figure") or sl.get("table") or {}).get("png"))
            if npic and nb >= 1:
                mode = "pic_caption"
            elif nb >= 2:
                mode = "two_col"
            else:
                mode = "single"
            action = "adapted"
        else:
            # append a fresh slide using the best template layout (prefer deck layouts)
            li, mode, cls = choose_layout(sl, list(lmap.values()))
            lpart = li["part"]
            part = pkg.add_slide(lpart)
            action = "added"
        entry.update({"layout": li.get("name"), "layout_part": lpart, "mode": mode, "action": action})
        try:
            fill_slide(pkg, part, li, sl, mode, entry, lang, opts)
        except Exception as exc:  # noqa: BLE001
            entry["warnings"].append("fill error: %s" % exc)
            report["errors"].append("slide %d: %s" % (i + 1, exc))
        report["slides"].append(entry)

    # sanity: final slide order/count
    final_parts = pkg.slide_parts()
    report["n_slides"] = len(final_parts)
    if len(final_parts) != n_spec:
        report["errors"].append("built %d slides but spec has %d" % (len(final_parts), n_spec))
    if needs_cjk:
        # also cover CJK runs that came with a starting deck / kept design shapes untouched
        report["ea_font_runs_fixed"] = pkg.ensure_ea_fonts()
    try:
        pkg.set_core_title(spec.get("deck_title") or "Presentation")
    except Exception:
        pass
    os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
    pkg.save(out_pptx)
    report["out_pptx_bytes"] = os.path.getsize(out_pptx)
    return report
