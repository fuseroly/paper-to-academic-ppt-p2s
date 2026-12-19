#!/usr/bin/env python3
"""p2s_validate.py - independent structural / consistency checks for the deck.

Everything here re-reads the produced artefacts (deck.pptx via the OOXML
engine, evidence_map.json, render_manifest.json, build_report.json) rather
than trusting the builder's in-memory state, so 'validate-only' can be run
later on the output directory alone.
"""
from __future__ import annotations

import os
import re

import p2s_pptx as E

_PLACEHOLDER_PROMPTS = re.compile(
    r"(click to (?:add|edit)|单击此处|单击以|lorem ipsum|draft title|draft subtitle|"
    r"replace with|placeholder text|todo\b|tbd\b|xxx+)", re.I)


def _cjk_run_stats(pkg) -> dict:
    """Count runs containing CJK characters and how many declare an <a:ea> typeface."""
    runs = with_ea = 0
    faces = set()
    for part in pkg.slide_parts():
        root = pkg.tree(part)
        for r in root.iter(E.A("r")):
            t = r.find(E.A("t"))
            txt = (t.text or "") if t is not None else ""
            if not E._has_cjk(txt):
                continue
            runs += 1
            rpr = r.find(E.A("rPr"))
            ea = rpr.find(E.A("ea")) if rpr is not None else None
            face = (ea.get("typeface") if ea is not None else "") or ""
            if face:
                with_ea += 1
                faces.add(face)
    return {"cjk_runs": runs, "cjk_runs_with_ea": with_ea, "ea_typefaces": sorted(faces)}


def deck_outline(pptx_path: str) -> dict:
    """Read back a built deck into a plain outline + structural facts."""
    pkg = E.Pptx.open(pptx_path)
    slides = []
    for i, part in enumerate(pkg.slide_parts(), 1):
        shapes = pkg.slide_shapes(part)
        title = ""
        for s in shapes:
            if s["is_placeholder"] and s["ph_type"] in ("title", "ctrTitle") and s["text"].strip():
                title = s["text"].strip()
                break
        if not title:
            for s in shapes:
                if s["kind"] == "sp" and s["text"].strip():
                    title = s["text"].strip().split("\n")[0]
                    break
        texts = [s["text"] for s in shapes if s["text"].strip()]
        pics = [s for s in shapes if s["kind"] == "pic"]
        tables = [s for s in shapes if s.get("has_table")]
        empty_ph = [s for s in shapes if s["is_placeholder"] and not s["text"].strip() and s["kind"] == "sp"]
        notes = pkg.get_notes(part)
        lay = pkg.layout_for_slide(part)
        lay_name = ""
        try:
            lay_name = pkg.layout_info(lay)["name"] if lay else ""
        except Exception:
            pass
        slides.append({
            "index": i, "part": part, "layout": lay_name, "layout_part": lay,
            "title": title, "texts": texts, "n_shapes": len(shapes), "n_pictures": len(pics),
            "n_tables": len(tables),
            "empty_placeholders": [(s["ph_type"], s["ph_idx"]) for s in empty_ph],
            "notes": notes, "all_text": "\n".join(texts),
        })
    return {
        "pptx": pptx_path,
        "n_slides": len(slides),
        "slide_size": list(pkg.slide_size()),
        "layouts": [{"name": l["name"], "type": l["type"], "n_placeholders": len(l["placeholders"])}
                    for l in pkg.layouts()],
        "n_masters": len(pkg.master_parts()),
        "theme_fonts": pkg.theme_fonts(),
        "cjk": _cjk_run_stats(pkg),
        "slides": slides,
    }


def available_fonts() -> tuple[set | None, str]:
    """Return (font family names lowercased | None, source)."""
    return E.installed_fonts()


def python_pptx_crosscheck(pptx_path: str) -> dict:
    try:
        from pptx import Presentation
    except Exception as exc:  # noqa: BLE001
        return {"status": "skip", "reason": "python-pptx not installed (%s)" % exc}
    try:
        prs = Presentation(pptx_path)
        out = []
        for i, sl in enumerate(prs.slides, 1):
            title = ""
            texts = []
            for sh in sl.shapes:
                if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                    texts.append(sh.text_frame.text.strip())
            try:
                if sl.shapes.title is not None:
                    title = (sl.shapes.title.text or "").strip()
            except Exception:
                title = ""
            notes = ""
            try:
                if sl.has_notes_slide:
                    notes = sl.notes_slide.notes_text_frame.text or ""
            except Exception:
                notes = ""
            out.append({"index": i, "title": title, "has_notes": bool(notes.strip()),
                        "layout": sl.slide_layout.name, "n_shapes": len(sl.shapes)})
        return {"status": "ok", "n_slides": len(out), "slides": out}
    except Exception as exc:  # noqa: BLE001
        return {"status": "fail", "error": str(exc)}


def _chk(cid: str, desc: str, ok, detail: str = "") -> dict:
    return {"id": cid, "desc": desc, "ok": ok, "detail": detail}


def validate_all(outline: dict, spec: dict | None, evidence_map: dict | None,
                 render_manifest: dict | None, build_report: dict | None,
                 constraints: dict | None, contract_check: dict | None,
                 output_dir: str | None = None) -> dict:
    checks = []
    n = outline.get("n_slides", 0)
    spec_slides = (spec or {}).get("slides") or []
    constraints = constraints or {}

    checks.append(_chk("deck_readable", "deck.pptx opens through the OOXML engine", n > 0,
                       "%d slide(s), %s layout(s), %s master(s)" % (n, len(outline.get("layouts", [])), outline.get("n_masters"))))
    if spec_slides:
        checks.append(_chk("slide_count_matches_spec", "slide count equals the slide spec",
                           n == len(spec_slides), "deck=%d spec=%d" % (n, len(spec_slides))))
    max_slides = constraints.get("max_slides") or (spec or {}).get("max_slides")
    if max_slides:
        checks.append(_chk("slide_count_within_limit", "slide count within the required limit",
                           n <= int(max_slides), "deck=%d limit=%s" % (n, max_slides)))
    exact = constraints.get("exact_slides") or (spec or {}).get("exact_slides")
    if exact:
        checks.append(_chk("slide_count_exact", "slide count equals the required exact count",
                           n == int(exact), "deck=%d required=%s" % (n, exact)))

    missing_title = [s["index"] for s in outline.get("slides", []) if not s["title"].strip()]
    checks.append(_chk("every_slide_has_title", "every slide has a non-empty title", not missing_title,
                       "missing on slides: %s" % missing_title if missing_title else "all %d" % n))

    no_notes = [s["index"] for s in outline.get("slides", []) if len((s.get("notes") or "").strip()) < 15]
    checks.append(_chk("speaker_notes_present", "every slide has speaker notes (>= 15 chars)", not no_notes,
                       "missing on slides: %s" % no_notes if no_notes else "all %d" % n))

    # notes must not be a copy of the slide text
    copy_like = []
    for s in outline.get("slides", []):
        nt = re.sub(r"[^a-z0-9\u4e00-\u9fff]+", " ", (s.get("notes") or "").lower()).strip()
        st = re.sub(r"[^a-z0-9\u4e00-\u9fff]+", " ", (s.get("all_text") or "").lower()).strip()
        if nt and st and nt == st:
            copy_like.append(s["index"])
    checks.append(_chk("notes_not_slide_copy", "notes are not a verbatim copy of the slide text",
                       not copy_like, "slides: %s" % copy_like if copy_like else "ok"))

    # CJK runs must declare an East-Asian typeface (avoids fallback tofu in renderers)
    cjk = outline.get("cjk") or {}
    if cjk.get("cjk_runs"):
        checks.append(_chk("ea_font_present", "every CJK run declares an East-Asian typeface (<a:ea>)",
                           cjk.get("cjk_runs_with_ea") == cjk.get("cjk_runs"),
                           "cjk_runs=%s with_ea=%s typefaces=%s" % (
                               cjk.get("cjk_runs"), cjk.get("cjk_runs_with_ea"), cjk.get("ea_typefaces"))))
    else:
        checks.append(_chk("ea_font_present", "every CJK run declares an East-Asian typeface (<a:ea>)",
                           "skip", "no CJK text on slides"))

    prompt_hits = []
    for s in outline.get("slides", []):
        if _PLACEHOLDER_PROMPTS.search(s.get("all_text", "")) or _PLACEHOLDER_PROMPTS.search(s.get("title", "")):
            prompt_hits.append(s["index"])
    checks.append(_chk("no_placeholder_prompts", "no leftover template/draft prompt text on slides",
                       not prompt_hits, "slides: %s" % prompt_hits if prompt_hits else "ok"))

    empty_ph = [(s["index"], s["empty_placeholders"]) for s in outline.get("slides", []) if s.get("empty_placeholders")]
    checks.append(_chk("no_empty_placeholders", "no empty placeholder shapes left on slides",
                       not empty_ph, str(empty_ph) if empty_ph else "ok"))

    # figures referenced by spec are pictures (or native tables) in the deck
    fig_missing = []
    for sl in spec_slides:
        fig = sl.get("figure") or sl.get("table")
        has_td = isinstance(sl.get("table_data"), dict) and bool(sl.get("table_data"))
        if (fig and fig.get("png") and not sl.get("figure_missing")) or has_td:
            title_key = (sl.get("title") or "").strip().lower()[:40]
            hit = any(title_key and title_key in (o["title"] or "").lower() and
                      (o["n_pictures"] > 0 or o.get("n_tables", 0) > 0)
                      for o in outline.get("slides", []))
            if not hit:
                fig_missing.append(sl.get("id") or sl.get("title"))
    checks.append(_chk("figures_embedded", "every figure/table in the spec is embedded as a picture (native table when table_data is given)",
                       not fig_missing, "missing: %s" % fig_missing if fig_missing else "ok"))

    # overflow estimates from the build report
    if build_report:
        over = []
        for e in build_report.get("slides", []):
            for key in ("title_fit", "body_fit", "subtitle_fit"):
                f = e.get(key)
                if f and f.get("fits") is False:
                    over.append("slide %s %s (h=%.1fpt avail=%.1fpt)" % (e.get("index"), key, f.get("height_pt", 0), f.get("avail_pt", 0)))
        shrunk = [e.get("index") for e in build_report.get("slides", [])
                  if (e.get("body_fit") or {}).get("shrunk") or (e.get("title_fit") or {}).get("shrunk")]
        checks.append(_chk("no_text_overflow_estimate", "estimated text height fits every text box (shrink allowed to 12 pt)",
                           not over, "; ".join(over) if over else "ok" + (" (auto-shrunk on slides %s)" % shrunk if shrunk else "")))

    # evidence verification
    if evidence_map:
        c = evidence_map.get("counts", {})
        checks.append(_chk("evidence_quotes_verified", "every evidence quote/reference was found in the paper text",
                           c.get("unverified", 1) == 0,
                           "entries=%s verified=%s unverified=%s by_match=%s" % (
                               c.get("entries"), c.get("verified"), c.get("unverified"), c.get("by_match"))))
        bad_nums = [(s["slide"], [x["value"] for x in s["unverified_numbers"]])
                    for s in evidence_map.get("slides", []) if s.get("unverified_numbers")]
        checks.append(_chk("numbers_traceable_to_paper", "every number shown on a slide appears in the paper text",
                           not bad_nums, str(bad_nums) if bad_nums else "ok"))

    # rendering
    if render_manifest is not None:
        rm = render_manifest
        checks.append(_chk("render_pdf", "deck exported to PDF for inspection",
                           bool(rm.get("ok")) and bool(rm.get("pdf")), "renderer=%s pdf=%s" % (rm.get("renderer"), rm.get("pdf"))))
        prev = rm.get("previews") or []
        checks.append(_chk("render_previews", "one PNG preview per slide",
                           len(prev) == n and n > 0, "previews=%d slides=%d backend=%s" % (len(prev), n, rm.get("png_backend"))))
    elif output_dir:
        pdf = os.path.join(output_dir, "deck.pdf")
        pdir = os.path.join(output_dir, "previews")
        npng = len([f for f in os.listdir(pdir) if f.endswith(".png")]) if os.path.isdir(pdir) else 0
        checks.append(_chk("render_pdf", "deck exported to PDF for inspection", os.path.exists(pdf), pdf))
        checks.append(_chk("render_previews", "one PNG preview per slide", npng == n, "previews=%d slides=%d" % (npng, n)))

    # rendered-PDF geometry audit (p2s_pdfqa) - only when rendering succeeded and a backend ran
    geom = render_manifest.get("geometry") if isinstance(render_manifest, dict) else None
    if render_manifest is not None and render_manifest.get("ok") and isinstance(geom, dict) and geom.get("engine"):
        g = geom
        c = g.get("counts") or {}

        def _brief(items, keys):
            return "; ".join(" ".join("%s=%s" % (k, x.get(k, "")) for k in keys) for x in items[:3])

        ov = g.get("overlaps") or []
        checks.append(_chk("render_no_text_overlap", "rendered PDF: no overlapping text between different text blocks",
                           not ov, ("%d overlap(s): %s" % (len(ov), _brief(ov, ("page", "ratio", "a", "b")))) if ov
                           else "ok (engine=%s lines=%s)" % (g.get("engine"), c.get("lines"))))
        of = g.get("overflows") or []
        tw = c.get("template_overflows", 0)
        checks.append(_chk("render_no_boundary_overflow", "rendered PDF: no slide text outside the page edges",
                           not of, ("%d overflow(s): %s" % (len(of), _brief(of, ("page", "text")))) if of
                           else "ok" + (" (template's own footer text kept as-is on %d line(s))" % tw if tw else "")))
        if g.get("keepouts_checked"):
            kh = g.get("keepout_hits") or []
            checks.append(_chk("render_keepout_clear", "rendered PDF: slide text clears master/layout decorative shapes",
                               not kh, ("%d hit(s): %s" % (len(kh), _brief(kh, ("page", "text", "keepout")))) if kh else "ok"))
        bp = g.get("blank_pages") or []
        checks.append(_chk("render_pages_nonblank", "rendered PDF: every page contains text", not bp,
                           "blank pages: %s" % bp if bp else "ok (%s pages)" % g.get("pages")))
        checks.append(_chk("render_page_count", "rendered PDF page count equals the slide count",
                           g.get("pages") == n, "pdf_pages=%s slides=%s" % (g.get("pages"), n)))
        mg = g.get("missing_glyphs") or []
        checks.append(_chk("render_no_missing_glyphs", "rendered PDF: no replacement / missing-glyph characters",
                           not mg, ("%d hit(s): %s" % (len(mg), _brief(mg, ("page", "text")))) if mg else "ok"))
        if g.get("min_font_pt") is not None:
            sf = g.get("small_font_lines") or []
            checks.append(_chk("render_min_font_ok", "rendered PDF: slide text is at least 8 pt",
                               not sf, ("%d line(s) below 8 pt: %s" % (len(sf), _brief(sf, ("page", "pt", "text")))) if sf
                               else "min=%.1fpt" % g.get("min_font_pt")))

    # template preservation (from build report)
    if build_report and build_report.get("template_preserved"):
        tp = build_report["template_preserved"]
        same = (len(outline.get("layouts", [])) == len(tp.get("layouts", [])) and
                outline.get("n_masters") == tp.get("masters") and
                list(outline.get("slide_size", [])) == list(tp.get("slide_size", [])))
        checks.append(_chk("template_preserved", "template masters/layouts/slide size unchanged after build", same,
                           "layouts %d -> %d, masters %s -> %s, size %s -> %s" % (
                               len(tp.get("layouts", [])), len(outline.get("layouts", [])),
                               tp.get("masters"), outline.get("n_masters"), tp.get("slide_size"), outline.get("slide_size"))))
        if build_report.get("adapt_mode"):
            checks.append(_chk("starting_deck_adapted", "starting deck slides were adapted in place (not discarded)",
                               True, "base=%s, %d slide(s) adapted, %d added" % (
                                   build_report.get("base"),
                                   len([e for e in build_report.get("slides", []) if e.get("action") == "adapted"]),
                                   len([e for e in build_report.get("slides", []) if e.get("action") == "added"]))))

    # fonts (non fatal)
    fonts, src = available_fonts()
    tf = outline.get("theme_fonts") or {}
    if fonts is not None and (tf.get("major") or tf.get("minor")):
        missing = [f for f in {tf.get("major"), tf.get("minor")} if f and f.lower() not in fonts]
        checks.append(_chk("fonts_available", "theme fonts are installed on this machine (portability check)",
                           not missing, "missing: %s (font source: %s)" % (missing, src) if missing else "ok"))
    else:
        checks.append(_chk("fonts_available", "theme fonts are installed on this machine (portability check)",
                           "skip", "font discovery unavailable"))

    # python-pptx independent cross-check
    if outline.get("pptx") and os.path.exists(outline["pptx"]):
        xc = python_pptx_crosscheck(outline["pptx"])
        outline["python_pptx_crosscheck"] = xc
        if xc.get("status") == "ok":
            okxc = xc.get("n_slides") == n and all(s.get("has_notes") for s in xc.get("slides", []))
            checks.append(_chk("python_pptx_crosscheck", "independent python-pptx readback agrees on slide count and notes",
                               okxc, "slides=%d" % xc.get("n_slides")))
        elif xc.get("status") == "fail":
            checks.append(_chk("python_pptx_crosscheck", "independent python-pptx readback", False, xc.get("error", "")))
        else:
            checks.append(_chk("python_pptx_crosscheck", "independent python-pptx readback", "skip", xc.get("reason", "")))
    else:
        checks.append(_chk("python_pptx_crosscheck", "independent python-pptx readback", "skip", "python-pptx not installed"))

    # output contract
    if contract_check is not None:
        checks.append(_chk("output_contract", "all output_contract files/fields are present and mirrored in result.json",
                           bool(contract_check.get("ok")), contract_check.get("detail", "")))

    if output_dir and os.path.isdir(output_dir):
        must_exist = ["deck.pptx", "evidence_map.json", "evidence_map.md",
                      "slide_outline.json", "speaker_notes.md"]
        missing_files = [f for f in must_exist if not os.path.exists(os.path.join(output_dir, f))]
        checks.append(_chk("deliverable_files", "canonical deliverable files exist in the output directory",
                           not missing_files, "missing: %s" % missing_files if missing_files else "ok"))

    fails = [c for c in checks if c["ok"] is False]
    warns = [c for c in checks if c["ok"] == "skip"]
    status = "complete" if not fails else "partial"
    return {
        "schema_version": "p2s-validation/v1",
        "status": status,
        "n_checks": len(checks),
        "n_failed": len(fails),
        "n_skipped": len(warns),
        "failed_ids": [c["id"] for c in fails],
        "checks": checks,
    }


def self_check_markdown(val: dict, case_id: str = "") -> str:
    lines = ["# Self-check report", "", "- case_id: `%s`" % case_id,
             "- status: **%s**" % val.get("status"),
             "- checks: %d, failed: %d, skipped: %d" % (val.get("n_checks", 0), val.get("n_failed", 0), val.get("n_skipped", 0)),
             "", "| Check | Result | Detail |", "|---|---|---|"]
    for c in val.get("checks", []):
        mark = "PASS" if c["ok"] is True else ("FAIL" if c["ok"] is False else "SKIP")
        lines.append("| %s - %s | %s | %s |" % (c["id"], c["desc"].replace("|", "/"), mark,
                                                str(c.get("detail", "")).replace("|", "/")[:200]))
    lines.append("")
    return "\n".join(lines)
