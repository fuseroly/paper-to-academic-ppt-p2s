#!/usr/bin/env python3
"""p2s.py - paper-to-academic-ppt skill: command line entry point.

Typical use inside the evaluation container:

    python3 /skills/weekly-skill/scripts/p2s.py run \
        --input /input --output /app/output --workdir /app/work

Pipeline: recon -> analyze (PDF structure + figure crops) -> draft slide spec
-> build editable PPTX on the organizer template/starting deck -> render
PDF + PNG previews -> evidence map + quote verification -> validation ->
output_contract files -> result.json.

Commands
--------
run     full pipeline (drafts a slide spec only when none exists yet)
recon   inspect the input directory and case.json constraints
draft   (re)write <workdir>/slide_spec.json from the paper structure
build   rebuild deck + renders + reports from <workdir>/slide_spec.json
render  render an existing .pptx to PDF + PNG previews
check   validate-only: re-run checks on an output directory
summary print the current result.json status
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import p2s_pptx as E          # noqa: E402
import p2s_pdf as PDF         # noqa: E402
import p2s_spec as S          # noqa: E402
import p2s_build as B         # noqa: E402
import p2s_render as R        # noqa: E402
import p2s_evidence as EV     # noqa: E402
import p2s_validate as V      # noqa: E402
import p2s_contract as C      # noqa: E402
import p2s_pdfqa as PDFQA     # noqa: E402

TEXT_EXT = (".md", ".txt", ".tex", ".html", ".htm", ".rst", ".csv", ".tsv", ".json", ".jsonl", ".yaml", ".yml", ".xml")
IMG_EXT = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".svg", ".tif", ".tiff", ".emf", ".wmf")


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def _read_text(path: str) -> str:
    for enc in ("utf-8", "utf-8-sig", "gb18030", "latin-1"):
        try:
            with open(path, "r", encoding=enc) as fh:
                return fh.read()
        except (UnicodeDecodeError, UnicodeError):
            continue
        except OSError:
            return ""
    return ""


def _read_json(path: str):
    try:
        return json.loads(_read_text(path))
    except Exception:
        return None


def _write_json(path: str, obj) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)


def _sha256(path: str) -> str:
    h = hashlib.sha256()
    try:
        with open(path, "rb") as fh:
            for chunk in iter(lambda: fh.read(1 << 20), b""):
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return ""


def _rel(path: str, base: str) -> str:
    try:
        return os.path.relpath(path, base).replace("\\", "/")
    except ValueError:
        return path


def _walk_files(root: str) -> list[str]:
    out = []
    for dp, dn, fn in os.walk(root):
        dn[:] = [d for d in dn if not d.startswith(".") and d not in ("__pycache__", "node_modules")]
        for f in fn:
            if f.startswith("."):
                continue
            out.append(os.path.join(dp, f))
    out.sort()
    return out


# --------------------------------------------------------------------------
# recon
# --------------------------------------------------------------------------
def _collect_strings(obj, prefix=""):
    out = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            out.extend(_collect_strings(v, prefix + "/" + str(k)))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            out.extend(_collect_strings(v, prefix + "/%d" % i))
    elif isinstance(obj, str):
        out.append((prefix, obj))
    return out


def _match_input_file(val: str, files: list[str], input_dir: str):
    if not isinstance(val, str) or len(val) > 400:
        return None
    v = val.strip().replace("\\", "/")
    cand = os.path.join(input_dir, v)
    if os.path.isfile(cand):
        return os.path.abspath(cand)
    base = os.path.basename(v).lower()
    if not base:
        return None
    for f in files:
        if os.path.basename(f).lower() == base:
            return os.path.abspath(f)
    return None


def recon(input_dir: str, template: str | None = None, starting_deck: str | None = None) -> dict:
    input_dir = os.path.abspath(input_dir)
    files = _walk_files(input_dir)
    case = _read_json(os.path.join(input_dir, "case.json")) or {}
    task_path = None
    for nm in ("task.md", "task.txt", "instruction.md", "README.md"):
        p = os.path.join(input_dir, nm)
        if os.path.exists(p):
            task_path = p
            break
    if task_path is None:
        mds = [f for f in files if os.path.splitext(f)[1].lower() == ".md"]
        for f in mds:
            nm = os.path.basename(f).lower()
            if any(k in nm for k in ("task", "instruction", "brief", "requirement", "任务", "要求", "说明")):
                task_path = f
                break
        if task_path is None and len(mds) > 1:
            # several markdown files: the one not named like a paper is the work order
            cands = [f for f in mds if not any(k in os.path.basename(f).lower()
                                               for k in ("paper", "article", "manuscript", "论文", "文章", "fulltext"))]
            task_path = (cands or mds)[0]
        elif task_path is None and len(mds) == 1:
            task_path = mds[0]
    task_text = _read_text(task_path) if task_path else ""

    # explicit references inside case.json
    case_refs = {}
    for jp, val in _collect_strings(case):
        hit = _match_input_file(val, files, input_dir)
        if hit:
            case_refs[jp] = hit

    papers = [f for f in files if f.lower().endswith(".pdf")]
    # text-only materials (markdown / txt / rst / tex / html) can stand in for a PDF paper
    def _paper_named(p):
        nm = os.path.basename(p).lower()
        return any(k in nm for k in ("paper", "article", "manuscript", "论文", "文章", "fulltext", "preprint"))
    text_docs = [f for f in files if f.lower().endswith((".md", ".txt", ".rst", ".tex", ".html", ".htm"))
                 and (f != task_path or _paper_named(f)) and os.path.basename(f).lower() != "case.json"]
    pptxs = [f for f in files if f.lower().endswith((".pptx", ".potx", ".ppt"))]
    pptx_info = []
    for p in pptxs:
        desc = E.describe_package(p) if p.lower().endswith((".pptx", ".potx")) else {"ok": False, "error": "legacy .ppt"}
        pptx_info.append({"path": p, "ok": desc.get("ok"), "n_slides": len(desc.get("slides", [])) if desc.get("ok") else None,
                          "n_layouts": len(desc.get("layouts", [])) if desc.get("ok") else None,
                          "error": desc.get("error")})

    def _ref_by(keys):
        for jp, p in case_refs.items():
            low = jp.lower()
            if any(k in low for k in keys):
                return p
        return None

    warnings = []
    # ---- paper -----------------------------------------------------------
    paper = _ref_by(["paper", "article", "manuscript", "论文", "文章"])
    if paper is None and papers:
        def _score(p):
            nm = os.path.basename(p).lower()
            sc = 0
            if any(k in nm for k in ("paper", "article", "manuscript", "论文", "文章", "fulltext")): sc += 3
            if any(k in nm for k in ("template", "slide")): sc -= 5
            sc += min(3.0, os.path.getsize(p) / 2e6)
            return sc
        papers_sorted = sorted(papers, key=_score, reverse=True)
        paper = papers_sorted[0]
        if len(papers_sorted) > 1:
            warnings.append("multiple PDFs found; selected %s (others: %s)" % (
                os.path.basename(paper), [os.path.basename(x) for x in papers_sorted[1:]]))
    if paper is None and not papers and text_docs:
        # no PDF at all: prefer a text file explicitly named like a paper/manuscript
        def _doc_score(p):
            nm = os.path.basename(p).lower()
            sc = 0
            if any(k in nm for k in ("paper", "article", "manuscript", "论文", "文章", "fulltext", "preprint")): sc += 3
            if any(k in nm for k in ("template", "slide", "outline", "note", "readme", "requirement")): sc -= 4
            return sc
        docs_sorted = sorted(text_docs, key=_doc_score, reverse=True)
        if _doc_score(docs_sorted[0]) > 0 or len(docs_sorted) == 1:
            paper = docs_sorted[0]
            if len(docs_sorted) > 1:
                warnings.append("no PDF found; using text material %s (others: %s)" % (
                    os.path.basename(paper), [os.path.basename(x) for x in docs_sorted[1:]]))
    # ---- template / starting deck -------------------------------------------
    template_c = _ref_by(["template", "模板", "母版", "theme"])
    start_c = _ref_by(["starting_deck", "starting", "start_deck", "draft_deck", "初稿", "起始", "草稿", "deck"])
    if template_c and not template_c.lower().endswith((".pptx", ".potx")):
        template_c = None
    if start_c and not start_c.lower().endswith((".pptx", ".potx")):
        start_c = None
    remaining = [p for p in pptxs if p not in (template_c, start_c)]
    for info in pptx_info:
        p = info["path"]
        if p in (template_c, start_c):
            continue
        nm = os.path.basename(p).lower()
        if nm.endswith(".potx") or any(k in nm for k in ("template", "模板", "master", "theme", "母版")):
            if template_c is None:
                template_c = p
                continue
        if any(k in nm for k in ("start", "draft", "起始", "初稿", "草稿", "skeleton")):
            if start_c is None:
                start_c = p
                continue
        if info.get("ok"):
            if (info.get("n_slides") or 0) == 0 and (info.get("n_layouts") or 0) >= 1:
                if template_c is None:
                    template_c = p
                    continue
            if (info.get("n_slides") or 0) >= 1:
                if start_c is None:
                    start_c = p
                    continue
        if template_c is None:
            template_c = p
    if template_c is None and start_c is None and remaining:
        template_c = remaining[0]
    if template is not None:
        template_c = os.path.abspath(template)
    if starting_deck is not None:
        start_c = os.path.abspath(starting_deck)

    # ---- case id & constraints -------------------------------------------
    case_id = None
    if isinstance(case, dict):
        for k in ("case_id", "caseId", "id", "task_id", "taskId", "name"):
            if case.get(k) and isinstance(case.get(k), (str, int)):
                case_id = str(case[k])
                break
    if not case_id:
        case_id = os.path.splitext(os.path.basename(task_path))[0] if task_path else "case-1"
    constraints = S.derive_constraints(case if isinstance(case, dict) else {}, task_text, None)

    materials = [f for f in files if f not in (paper, template_c, start_c, task_path) and
                 os.path.basename(f).lower() != "case.json"]
    rec = {
        "schema_version": "p2s-recon/v1",
        "input_dir": input_dir,
        "case_id": case_id,
        "case_json": os.path.join(input_dir, "case.json") if os.path.exists(os.path.join(input_dir, "case.json")) else None,
        "task_md": task_path,
        "paper": paper,
        "template": template_c,
        "starting_deck": start_c,
        "papers": papers,
        "pptx": pptx_info,
        "materials": materials,
        "case_refs": {k: _rel(v, input_dir) for k, v in case_refs.items()},
        "constraints": constraints,
        "task_excerpt": task_text[:4000],
        "warnings": warnings,
    }
    return rec


# --------------------------------------------------------------------------
# analyze
# --------------------------------------------------------------------------
class AnalysisError(Exception):
    pass


def _markdown_structure(path: str) -> dict:
    """Fallback structure for non-PDF text materials (markdown / text / tex)."""
    txt = _read_text(path)
    lines = txt.splitlines()
    title = ""
    for ln in lines[:20]:
        m = re.match(r"^\s*#\s+(.+)$", ln)
        if m:
            title = m.group(1).strip()
            break
    if not title:
        for ln in lines[:20]:
            if ln.strip():
                title = re.sub(r"\s+", " ", ln.strip())[:200]
                break
    sections, cur = [], None
    captions = []
    page = 1
    for ln in lines:
        if "\f" in ln:
            page += ln.count("\f")
        m = re.match(r"^(#{1,4})\s+(.+?)\s*$", ln)
        if m:
            cur = {"heading": m.group(2).strip(), "level": len(m.group(1)), "page": page, "text": ""}
            sections.append(cur)
            continue
        mm = PDF.CAPTION_RE.match(ln.strip())
        if mm and len(ln.strip()) > 8:
            kind, label = PDF._label_from_match(mm)
            captions.append({"kind": kind, "label": label,
                             "number": re.sub(r"^(Fig\.?|Figure|Table|图|表)\s*", "", label).strip(),
                             "page": page, "caption": re.sub(r"\s+", " ", ln.strip())[:600],
                             "bbox": None, "block_index": None})
        elif cur is not None:
            cur["text"] = (cur["text"] + "\n" + ln.strip()).strip()
    abstract = ""
    for sec in sections:
        if sec["heading"].lower() in ("abstract", "摘要"):
            abstract = sec["text"]
            break
    return {
        "title": title, "authors": [], "abstract": abstract[:4000], "keywords": [],
        "sections": sections, "captions": PDF._dedupe_captions(captions),
        "n_pages": page, "n_chars": len(txt), "references_present": False,
        "backend": "text-fallback",
    }


def analyze(rec: dict, workdir: str) -> dict:
    os.makedirs(workdir, exist_ok=True)
    paper = rec.get("paper")
    if not paper or not os.path.exists(paper):
        raise AnalysisError("no paper/material PDF found under the input directory")
    if paper.lower().endswith(".pdf"):
        try:
            doc = PDF.extract_document(paper)
        except PDF.PdfError as exc:
            raise AnalysisError(str(exc))
        structure = PDF.analyze_paper(doc)
        crops = PDF.crop_figures(doc, structure, paper, os.path.join(workdir, "figures"), dpi=150)
        # optional accelerator: native table grids via PyMuPDF find_tables (ruled tables)
        grids = PDF.extract_table_grids(paper, structure, crops)
        for c in crops:
            if c.get("label") in grids:
                c["table_data"] = grids[c["label"]]
        _write_json(os.path.join(workdir, "paper_text.json"),
                    {"pages": len(doc.pages), "page_sizes": doc.page_sizes, "backend": doc.backend,
                     "meta": doc.meta})
        with open(os.path.join(workdir, "paper_text.txt"), "w", encoding="utf-8") as fh:
            fh.write("\n\n\f\n\n".join(doc.pages))
    else:
        structure = _markdown_structure(paper)
        crops = []
        doc = None
    structure["crops"] = crops
    structure["paper_path"] = paper
    # basic sanity on what was extracted
    ec_warn = []
    if not structure.get("title"):
        ec_warn.append("paper title could not be detected")
    if not structure.get("sections"):
        ec_warn.append("no section headings detected; draft falls back to whole-text paragraphs")
    if not structure.get("captions"):
        ec_warn.append("no figure/table captions detected; deck will be text-only")
    structure["extraction_warnings"] = ec_warn
    _write_json(os.path.join(workdir, "paper_structure.json"), structure)
    if crops:
        _write_json(os.path.join(workdir, "figures_index.json"), crops)
    return structure


def _reload_structure(workdir: str) -> dict:
    return _read_json(os.path.join(workdir, "paper_structure.json")) or {}


# --------------------------------------------------------------------------
# draft
# --------------------------------------------------------------------------
def _page_texts_for_verification(workdir: str, rec: dict) -> list[str]:
    """Page texts for quote verification: prefer a fresh extraction from the PDF."""
    paper = rec.get("paper")
    if paper and paper.lower().endswith(".pdf") and os.path.exists(paper):
        try:
            doc = PDF.extract_document(paper)
            if doc.pages:
                return doc.pages
        except Exception:
            pass
    p = os.path.join(workdir, "paper_text.txt")
    if os.path.exists(p):
        return _read_text(p).split("\f")
    if paper and os.path.exists(paper):
        return [_read_text(paper)]
    return []


def draft(rec: dict, workdir: str, max_slides: int | None = None, language: str | None = None,
          force: bool = False) -> dict:
    spec_path = os.path.join(workdir, "slide_spec.json")
    if os.path.exists(spec_path) and not force:
        return _read_json(spec_path)
    structure = _reload_structure(workdir)
    if not structure:
        structure = analyze(rec, workdir)
    constraints = dict(rec.get("constraints") or {})
    if max_slides:
        constraints["max_slides"] = int(max_slides)
    if language:
        constraints["language"] = language
    crops = structure.get("crops") or []
    spec = S.draft_spec(structure, crops, constraints, rec.get("case_id") or "case-1",
                        paper_path=_rel(rec.get("paper") or "", os.path.abspath(os.path.join(workdir, ".."))) if rec.get("paper") else "",
                        language=language)
    spec["constraints"] = constraints
    _write_json(spec_path, spec)
    return spec


def _resolve_spec_figures(spec: dict, workdir: str) -> None:
    """Make figure png paths absolute/valid relative to workdir or spec dir."""
    for sl in spec.get("slides") or []:
        for key in ("figure", "table"):
            fig = sl.get(key)
            if not isinstance(fig, dict) or not fig.get("png"):
                continue
            p = fig["png"]
            if os.path.isabs(p) and os.path.exists(p):
                continue
            cands = [p, os.path.join(workdir, p), os.path.join(os.path.dirname(os.path.abspath(workdir)), p)]
            for c in cands:
                if os.path.exists(c):
                    fig["png"] = os.path.abspath(c)
                    break


# --------------------------------------------------------------------------
# outputs: outline, notes, uncertainties, sources
# --------------------------------------------------------------------------
def _slide_briefs(spec: dict) -> list[dict]:
    briefs = []
    for i, sl in enumerate(spec.get("slides") or [], 1):
        ev = sl.get("evidence") or []
        refs = [e.get("ref") or e.get("section") or "" for e in ev if (e.get("ref") or e.get("section"))]
        pages = sorted({e.get("page") for e in ev if e.get("page")})
        fig = sl.get("figure") or sl.get("table")
        bullets = [b.get("text", "") if isinstance(b, dict) else str(b) for b in (sl.get("bullets") or [])]
        briefs.append({
            "index": i, "id": sl.get("id", "S%02d" % i), "role": sl.get("role"),
            "claim_type": sl.get("claim_type", ""),
            "title": sl.get("title", ""),
            "bullets": bullets,
            "n_bullets": len(bullets),
            "figure_or_table": (fig or {}).get("label") if fig else None,
            "figure_page": (fig or {}).get("page") if fig else None,
            "native_table": bool(sl.get("table_data")),
            "source_refs": refs,
            "evidence_pages": pages,
            "has_notes": bool(sl.get("notes")),
        })
    return briefs


def _speaker_notes_md(spec: dict) -> str:
    lines = ["# Speaker notes - %s" % (spec.get("deck_title") or ""), ""]
    lines.append("- case_id: `%s` | slides: %d | duration: %s min | audience: %s" % (
        spec.get("case_id"), len(spec.get("slides") or []), spec.get("duration_minutes"),
        spec.get("audience") or "not specified"))
    lines.append("")
    for i, sl in enumerate(spec.get("slides") or [], 1):
        lines.append("## Slide %d - %s" % (i, sl.get("title", "")))
        lines.append("")
        txt = S.compose_notes_text(sl.get("notes"))
        lines.append(txt if txt.strip() else "(no notes)")
        lines.append("")
    return "\n".join(lines)


def _slide_outline_json(spec: dict, briefs: list[dict], evidence_map: dict | None) -> dict:
    by_idx = {s["slide"]: s for s in (evidence_map or {}).get("slides", [])}
    slides = []
    for b in briefs:
        ev = by_idx.get(b["index"], {})
        ent = []
        for e in ev.get("evidence", []):
            ent.append({"type": e.get("type"), "ref": e.get("ref") or e.get("section"),
                        "page": e.get("matched_page") or e.get("page"), "quote": e.get("quote", ""),
                        "verified": e.get("verified"), "match": e.get("match")})
        slides.append(dict(b, evidence=ent))
    return {
        "schema_version": "p2s-slide-outline/v1",
        "case_id": spec.get("case_id"),
        "deck_title": spec.get("deck_title"),
        "audience": spec.get("audience"),
        "duration_minutes": spec.get("duration_minutes"),
        "max_slides": spec.get("max_slides"),
        "n_slides": len(slides),
        "slides": slides,
    }


def _collect_uncertainties(spec: dict, evidence_map: dict | None, render_manifest: dict | None,
                           structure: dict, build_report: dict | None, rec: dict) -> list[dict]:
    out = []
    for w in (structure.get("extraction_warnings") or []):
        out.append({"kind": "extraction", "severity": "medium", "detail": w})
    for sl in (spec.get("slides") or []):
        if sl.get("figure_missing"):
            out.append({"kind": "figure_unavailable", "slide": sl.get("id"),
                        "severity": "medium", "detail": sl["figure_missing"]})
        notes = sl.get("notes")
        if isinstance(notes, dict) and notes.get("uncertain"):
            out.append({"kind": "slide_note", "slide": sl.get("id"), "severity": "low",
                        "detail": str(notes["uncertain"])})
    if evidence_map:
        for s in evidence_map.get("slides", []):
            for e in s.get("evidence", []):
                if not e.get("verified"):
                    out.append({"kind": "unverified_evidence", "slide": s["slide"],
                                "severity": "high",
                                "detail": "%s %s: quote not found in paper text (%s)" % (
                                    e.get("type"), e.get("ref"), e.get("match"))})
            for n in s.get("unverified_numbers", []):
                out.append({"kind": "number_not_in_paper", "slide": s["slide"], "severity": "high",
                            "detail": "number %s on slide %d was not found in the paper text" % (n["value"], s["slide"])})
    if render_manifest is not None and not render_manifest.get("ok"):
        out.append({"kind": "render_unavailable", "severity": "high",
                    "detail": "; ".join(render_manifest.get("errors") or ["no office renderer available"])})
    geom = (render_manifest or {}).get("geometry") or {}
    if geom.get("engine"):
        for key, kind, sev in (("overlaps", "render_text_overlap", "high"),
                               ("overflows", "render_text_outside_page", "high"),
                               ("keepout_hits", "render_keepout_collision", "high"),
                               ("blank_pages", "render_blank_page", "high"),
                               ("missing_glyphs", "render_missing_glyph", "high"),
                               ("small_font_lines", "render_small_font", "low")):
            items = geom.get(key) or []
            if not items:
                continue
            if key == "blank_pages":
                detail = "blank rendered page(s): %s" % items[:10]
            else:
                pages = sorted({x.get("page") for x in items if isinstance(x, dict) and x.get("page")})
                detail = "%d rendered-PDF issue(s) on page(s) %s; first=%s" % (
                    len(items), pages[:10], json.dumps(items[0], ensure_ascii=False)[:160])
            out.append({"kind": kind, "severity": sev, "detail": detail})
    if build_report:
        for e in build_report.get("slides", []):
            for w in e.get("warnings", []):
                out.append({"kind": "build_warning", "slide": e.get("index"), "severity": "low", "detail": w})
        for w in build_report.get("warnings", []):
            out.append({"kind": "build_warning", "severity": "low", "detail": w})
    cons = rec.get("constraints") or {}
    for k, src in (cons.get("sources") or {}).items():
        if src == "default" or src == "derived from duration":
            out.append({"kind": "constraint_default", "severity": "low",
                        "detail": "%s not stated by the task; used %s (%s)" % (k, cons.get(k), src)})
    out.append({"kind": "draft_note", "severity": "low",
                "detail": "The slide spec is a deterministic first draft from the paper structure; "
                          "titles/bullets should be reviewed (edit slide_spec.json and run build)."})
    return out


def _source_manifest(rec: dict) -> list[dict]:
    out = []
    keys = [("paper", rec.get("paper")), ("template", rec.get("template")),
            ("starting_deck", rec.get("starting_deck")), ("case_json", rec.get("case_json")),
            ("task_md", rec.get("task_md"))]
    base = rec.get("input_dir") or ""
    for role, p in keys:
        if p and os.path.exists(p):
            out.append({"role": role, "path": _rel(p, base), "bytes": os.path.getsize(p), "sha256": _sha256(p)})
    return out


def _audit_rendered_pdf(deck_path: str, pdf_path: str, build_report: dict | None) -> dict | None:
    """Rendered-PDF geometry audit (overlap / boundary / keep-out / blank / glyphs / min font)."""
    if not os.path.exists(pdf_path):
        return None
    try:
        pkg = E.Pptx.open(deck_path)
        ko = pkg.decorative_keepouts()
        per_page = [ko["by_layout"].get(e.get("layout_part"), []) for e in (build_report or {}).get("slides", [])]
        return PDFQA.audit_pdf(pdf_path, keepouts_per_page=per_page, template_texts=ko["template_texts"])
    except Exception as exc:  # noqa: BLE001
        return {"engine": None, "error": "%s: %s" % (type(exc).__name__, exc), "pages": 0, "counts": {}}


def _geometry_summary(g: dict | None) -> dict | None:
    if not g:
        return None
    c = g.get("counts") or {}
    return {"engine": g.get("engine"), "checked": bool(g.get("engine")),
            "pages": g.get("pages"), "keepouts_checked": bool(g.get("keepouts_checked")),
            "overlaps": c.get("overlaps", 0), "overflows": c.get("overflows", 0),
            "template_overflows": c.get("template_overflows", 0),
            "keepout_hits": c.get("keepout_hits", 0), "blank_pages": c.get("blank_pages", 0),
            "missing_glyphs": c.get("missing_glyphs", 0), "small_font_lines": c.get("small_font_lines", 0),
            "template_lines_whitelisted": c.get("template_lines_whitelisted", 0),
            "min_font_pt": g.get("min_font_pt")}


# --------------------------------------------------------------------------
# pipeline steps
# --------------------------------------------------------------------------
def _build_and_finish(rec: dict, spec: dict, workdir: str, output: str,
                      opts: dict) -> dict:
    os.makedirs(output, exist_ok=True)
    os.makedirs(workdir, exist_ok=True)
    _resolve_spec_figures(spec, workdir)
    deck_path = os.path.join(output, "deck.pptx")
    template = opts.get("template") or rec.get("template")
    starting = opts.get("starting_deck") or rec.get("starting_deck")
    if opts.get("template") is not None and not os.path.exists(opts["template"]):
        rec.setdefault("warnings", []).append("explicit template path not found: %s" % opts["template"])
        template = rec.get("template")
    if opts.get("starting_deck") is not None and not os.path.exists(opts["starting_deck"]):
        rec.setdefault("warnings", []).append("explicit starting deck path not found: %s" % opts["starting_deck"])
        starting = rec.get("starting_deck")

    build_opts = {"captions": not opts.get("no_captions", False)}
    build_report = B.build_deck(spec, deck_path, template_path=template,
                                starting_deck_path=starting, opts=build_opts)
    _write_json(os.path.join(workdir, "build_report.json"), build_report)
    _write_json(os.path.join(output, "build_report.json"), build_report)

    # render
    if opts.get("no_render"):
        render_manifest = {"ok": False, "renderer": None, "pdf": None, "previews": [], "pages": 0,
                           "errors": ["rendering skipped by --no-render"],
                           "deck_sha256": _sha256(deck_path), "pdf_sha256": None, "previews_count": 0}
    else:
        render_manifest = R.render_deck(deck_path, output, dpi=int(opts.get("dpi") or 110))
    if render_manifest.get("ok") and render_manifest.get("pdf"):
        geom = _audit_rendered_pdf(deck_path, os.path.join(output, render_manifest["pdf"]), build_report)
        if geom is not None:
            render_manifest["geometry"] = geom
    _write_json(os.path.join(workdir, "render_manifest.json"), render_manifest)
    _write_json(os.path.join(output, "render_manifest.json"), render_manifest)

    # evidence
    page_texts = _page_texts_for_verification(workdir, rec)
    structure = _reload_structure(workdir) or {}
    ev = EV.build_evidence_map(spec, structure, page_texts, paper_path=_rel(rec.get("paper") or "", rec.get("input_dir") or ""))
    _write_json(os.path.join(output, "evidence_map.json"), ev)
    with open(os.path.join(output, "evidence_map.md"), "w", encoding="utf-8") as fh:
        fh.write(EV.evidence_map_markdown(ev, spec))

    # outline + notes
    briefs = _slide_briefs(spec)
    outline = _slide_outline_json(spec, briefs, ev)
    _write_json(os.path.join(output, "slide_outline.json"), outline)
    with open(os.path.join(output, "speaker_notes.md"), "w", encoding="utf-8") as fh:
        fh.write(_speaker_notes_md(spec))
    notes_obj = []
    for i, sl in enumerate(spec.get("slides") or [], 1):
        notes_obj.append({"slide": i, "id": sl.get("id"), "title": sl.get("title", ""),
                          "notes": sl.get("notes"), "notes_text": S.compose_notes_text(sl.get("notes"))})
    _write_json(os.path.join(output, "speaker_notes.json"), {"schema_version": "p2s-notes/v1",
                                                             "case_id": spec.get("case_id"), "slides": notes_obj})

    # uncertainties + change log
    uncertainties = _collect_uncertainties(spec, ev, render_manifest, structure, build_report, rec)
    spec_check = S.validate_spec(spec)
    for e in spec_check["errors"]:
        uncertainties.append({"kind": "spec_error", "severity": "high", "detail": e})
    for w in spec_check["warnings"]:
        uncertainties.append({"kind": "spec_warning", "severity": "low", "detail": w})
    _write_json(os.path.join(output, "uncertainties.json"), {"items": uncertainties})
    change_log = _change_log(rec, spec, build_report, render_manifest, ev)
    with open(os.path.join(output, "change_log.jsonl"), "w", encoding="utf-8") as fh:
        for row in change_log:
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    sources = _source_manifest(rec)
    _write_json(os.path.join(output, "source_manifest.json"), {"sources": sources})

    # deck-level facts for result.json
    deck_outline = V.deck_outline(deck_path)
    constraints = dict(rec.get("constraints") or {})
    if spec.get("max_slides"):
        constraints.setdefault("max_slides", spec.get("max_slides"))
    if spec.get("exact_slides"):
        constraints["exact_slides"] = spec.get("exact_slides")

    # contract + result (first pass to compute status; contract check added before final validate)
    contract = C.find_contract(_read_json(rec.get("case_json")) if rec.get("case_json") else {}, _read_text(rec.get("task_md") or "") if rec.get("task_md") else "")
    canonical = _canonical(output, spec, deck_outline, outline, ev, render_manifest, build_report, sources,
                           uncertainties, change_log, constraints, briefs)
    # pass 1: validate without the contract so validation_report.json exists on disk first
    val0 = V.validate_all(deck_outline, spec, ev, render_manifest, build_report, constraints,
                          None, output)
    _write_json(os.path.join(output, "validation_report.json"), val0)
    with open(os.path.join(output, "self_check.md"), "w", encoding="utf-8") as fh:
        fh.write(V.self_check_markdown(val0, spec.get("case_id") or ""))
    contract_check, mirrored = C.materialize(contract, output, canonical)
    _write_json(os.path.join(output, "contract_check.json"), contract_check)
    # pass 2: final validation including the contract check
    val = V.validate_all(deck_outline, spec, ev, render_manifest, build_report, constraints,
                         contract_check, output)
    _write_json(os.path.join(output, "validation_report.json"), val)
    with open(os.path.join(output, "self_check.md"), "w", encoding="utf-8") as fh:
        fh.write(V.self_check_markdown(val, spec.get("case_id") or ""))

    # final change-log rows (validation + contract) are appended and rewritten
    change_log.append({"step": "validate",
                       "action": "validation passed" if val["n_failed"] == 0 else "validation found failed checks",
                       "status": val["status"], "n_checks": val["n_checks"], "n_failed": val["n_failed"],
                       "failed_ids": val["failed_ids"]})
    change_log.append({"step": "contract",
                       "action": "output_contract mirrored" if contract_check.get("ok") else "output_contract incomplete",
                       "ok": contract_check.get("ok"), "n_items": contract_check.get("n_items"),
                       "detail": contract_check.get("detail")})
    with open(os.path.join(output, "change_log.jsonl"), "w", encoding="utf-8") as fh:
        for row in change_log:
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")

    status, outcome = _status(val, build_report)
    change_log.append({"step": "result", "action": "result.json written",
                       "status": status, "outcome": outcome})
    with open(os.path.join(output, "change_log.jsonl"), "w", encoding="utf-8") as fh:
        for row in change_log:
            fh.write(json.dumps(row, ensure_ascii=False) + "\n")
    canonical["change_log"] = change_log
    canonical.update({"status": status, "outcome": outcome,
                      "validation": val, "validation_rel": "validation_report.json",
                      "validation_abs": os.path.join(output, "validation_report.json"),
                      "self_check_md_rel": "self_check.md", "self_check_md_abs": os.path.join(output, "self_check.md"),
                      "validation_summary": {"status": status, "n_checks": val["n_checks"],
                                             "n_failed": val["n_failed"], "failed_ids": val["failed_ids"]},
                      "summary": _summary_text(spec, val, render_manifest, ev, status)})
    result = C.build_result(spec.get("case_id") or rec.get("case_id") or "case-1", contract, mirrored, canonical)
    _write_json(os.path.join(output, "result.json"), result)
    return {"status": status, "outcome": outcome, "output": output, "result": result,
            "validation": val, "render": render_manifest, "build_report": build_report}


def _canonical(output, spec, deck_outline, outline, ev, render_manifest, build_report, sources,
               uncertainties, change_log, constraints, briefs) -> dict:
    prev = render_manifest.get("previews") or []
    artifacts = ["deck.pptx", "deck.pdf", "previews/", "slide_outline.json", "evidence_map.json",
                 "evidence_map.md", "speaker_notes.md", "speaker_notes.json", "validation_report.json",
                 "self_check.md", "render_manifest.json", "build_report.json", "uncertainties.json",
                 "change_log.jsonl", "source_manifest.json", "result.json"]
    for f in ("deck.pptx", "deck.pdf", "slide_outline.json", "evidence_map.json", "evidence_map.md",
              "speaker_notes.md", "speaker_notes.json", "validation_report.json", "self_check.md",
              "render_manifest.json", "build_report.json", "uncertainties.json", "change_log.jsonl",
              "source_manifest.json"):
        if not os.path.exists(os.path.join(output, f)):
            artifacts = [a for a in artifacts if a != f]
    short_notes = {}
    for i, sl in enumerate(spec.get("slides") or [], 1):
        short_notes[i] = S.compose_notes_text(sl.get("notes"))
    deck_sha = _sha256(os.path.join(output, "deck.pptx"))
    pdf_rel = render_manifest.get("pdf") if render_manifest.get("ok") else None
    pdf_sha = _sha256(os.path.join(output, pdf_rel)) if pdf_rel and os.path.exists(os.path.join(output, pdf_rel)) else None
    slide_list = spec.get("slides") or []
    rendering = {
        "ok": bool(render_manifest.get("ok")),
        "renderer": render_manifest.get("renderer"),
        "pages": render_manifest.get("pages"),
        "previews": len(prev),
        "dpi": render_manifest.get("dpi"),
        "pdf": pdf_rel,
        "deck_sha256": deck_sha,
        "pdf_sha256": pdf_sha,
        "geometry": _geometry_summary(render_manifest.get("geometry")),
    }
    notes_summary = {"file": "speaker_notes.md", "json": "speaker_notes.json",
                     "slides": len(slide_list),
                     "chars": sum(len(S.compose_notes_text(sl.get("notes"))) for sl in slide_list)}
    provenance = {"tool": "paper-to-academic-ppt (p2s)", "schema_version": "p2s-result/v1",
                  "source_manifest": "source_manifest.json", "sources": sources,
                  "deck_sha256": deck_sha, "pdf_sha256": pdf_sha}
    return {
        "case_id": spec.get("case_id"),
        "constraints": constraints,
        "language": spec.get("language"),
        "audience": spec.get("audience") or constraints.get("audience"),
        "duration_minutes": spec.get("duration_minutes") or constraints.get("duration_minutes"),
        "deck_title": spec.get("deck_title"),
        "slide_count": deck_outline.get("n_slides"),
        "deck_rel": "deck.pptx", "deck_abs": os.path.join(output, "deck.pptx"),
        "deck_sha256": deck_sha, "pdf_sha256": pdf_sha,
        "rendering": rendering,
        "notes": notes_summary,
        "provenance": provenance,
        "pdf_rel": pdf_rel,
        "pdf_abs": os.path.join(output, render_manifest.get("pdf") or "deck.pdf"),
        "previews_rel": prev,
        "previews_abs": [os.path.join(output, p) for p in prev],
        "outline_rel": "slide_outline.json", "outline_abs": os.path.join(output, "slide_outline.json"),
        "outline": outline,
        "evidence_map_rel": "evidence_map.json", "evidence_map_abs": os.path.join(output, "evidence_map.json"),
        "evidence_map": ev,
        "evidence_map_md_rel": "evidence_map.md", "evidence_map_md_abs": os.path.join(output, "evidence_map.md"),
        "speaker_notes_rel": "speaker_notes.md", "speaker_notes_md_abs": os.path.join(output, "speaker_notes.md"),
        "speaker_notes": {"schema_version": "p2s-notes/v1", "slides": short_notes},
        "validation_rel": "validation_report.json", "validation_abs": os.path.join(output, "validation_report.json"),
        "self_check_md_rel": "self_check.md", "self_check_md_abs": os.path.join(output, "self_check.md"),
        "render_manifest_rel": "render_manifest.json",
        "build_report_rel": "build_report.json",
        "sources": sources,
        "uncertainties": uncertainties,
        "change_log": change_log,
        "slide_briefs": briefs,
        "artifacts": artifacts,
    }


def _summary_text(spec: dict, val: dict, render_manifest: dict, ev: dict, status: str) -> str:
    n = len(spec.get("slides") or [])
    c = (ev or {}).get("counts", {})
    return ("%s: %d slides built from %s; evidence %s/%s quotes verified; renderer=%s; validation %s "
            "(%d checks, %d failed%s)." % (
                status, n, spec.get("paper", {}).get("path") or "paper", c.get("verified", 0), c.get("entries", 0),
                render_manifest.get("renderer") if render_manifest.get("ok") else "unavailable",
                "passed" if val.get("n_failed", 1) == 0 else "incomplete",
                val.get("n_checks", 0), val.get("n_failed", 0),
                (": " + ", ".join(val.get("failed_ids", []))) if val.get("failed_ids") else ""))


def _change_log(rec, spec, build_report, render_manifest, ev) -> list[dict]:
    rows = []
    rows.append({"step": "recon", "action": "discovered inputs",
                 "paper": os.path.basename(rec.get("paper") or "") or None,
                 "template": os.path.basename(rec.get("template") or "") or None,
                 "starting_deck": os.path.basename(rec.get("starting_deck") or "") or None,
                 "constraints_source": (rec.get("constraints") or {}).get("sources")})
    rows.append({"step": "analyze", "action": "extracted paper structure",
                 "n_slides_spec": None})
    rows.append({"step": "draft", "action": "slide spec drafted deterministically from paper structure",
                 "n_slides": len(spec.get("slides") or [])})
    if build_report:
        rows.append({"step": "build", "action": "deck built on %s" % build_report.get("base"),
                     "adapt_mode": build_report.get("adapt_mode"),
                     "n_slides": build_report.get("n_slides"),
                     "removed_base_slides": build_report.get("removed_base_slides"),
                     "template_sample_slides_removed": build_report.get("template_sample_slides_removed"),
                     "auto_shrunk_slides": [e.get("index") for e in build_report.get("slides", [])
                                            if any((e.get(k) or {}).get("shrunk") for k in ("title_fit", "body_fit", "subtitle_fit"))],
                     "native_tables": [e.get("index") for e in build_report.get("slides", [])
                                       if (e.get("table_placement") or {}).get("mode") == "native_table"],
                     "removed_placeholders": {e.get("index"): e.get("removed_placeholders") for e in build_report.get("slides", []) if e.get("removed_placeholders")}})
    if render_manifest:
        rows.append({"step": "render", "action": "deck rendered to PDF/PNG",
                     "ok": render_manifest.get("ok"), "renderer": render_manifest.get("renderer"),
                     "png_backend": render_manifest.get("png_backend"), "pages": render_manifest.get("pages"),
                     "errors": render_manifest.get("errors")})
    if ev:
        rows.append({"step": "evidence", "action": "quotes and numbers verified against the paper text",
                     "counts": ev.get("counts")})
    return rows


def _status(val: dict, build_report: dict) -> tuple[str, str]:
    if build_report and build_report.get("errors") and not build_report.get("n_slides"):
        return "blocked", "blocked"
    if val.get("n_failed", 1) == 0:
        return "complete", "success"
    return "partial", "partial"


# --------------------------------------------------------------------------
# commands
# --------------------------------------------------------------------------
def cmd_recon(args):
    rec = recon(args.input, template=args.template, starting_deck=args.starting_deck)
    if args.workdir:
        os.makedirs(args.workdir, exist_ok=True)
        _write_json(os.path.join(args.workdir, "recon.json"), rec)
    if args.json:
        slim = dict(rec)
        slim.pop("task_excerpt", None)
        print(json.dumps(slim, ensure_ascii=False, indent=1))
    else:
        print("case_id:", rec["case_id"])
        print("paper:", rec["paper"])
        print("template:", rec["template"])
        print("starting_deck:", rec["starting_deck"])
        print("constraints:", json.dumps(rec["constraints"], ensure_ascii=False))
        if rec.get("warnings"):
            print("warnings:", rec["warnings"])
    return rec


def cmd_run(args):
    opts = {"template": args.template, "starting_deck": args.starting_deck,
            "no_render": args.no_render, "no_captions": args.no_captions, "dpi": args.dpi}
    try:
        rec = recon(args.input, template=args.template, starting_deck=args.starting_deck)
        os.makedirs(args.workdir, exist_ok=True)
        _write_json(os.path.join(args.workdir, "recon.json"), rec)
        try:
            structure = analyze(rec, args.workdir)
        except AnalysisError as exc:
            return _write_blocked(rec, args, str(exc))
        # spec: explicit -> copy into workdir; existing -> reuse; else draft
        spec_path = os.path.join(args.workdir, "slide_spec.json")
        if args.spec:
            spec = _read_json(args.spec)
            if spec is None:
                return _write_blocked(rec, args, "cannot parse --spec file: %s" % args.spec)
            _write_json(spec_path, spec)
        elif os.path.exists(spec_path) and not args.redraft:
            spec = _read_json(spec_path) or {}
            if args.max_slides:
                spec["max_slides"] = int(args.max_slides)
            if args.language:
                spec["language"] = args.language
            _write_json(spec_path, spec)
        else:
            spec = draft(rec, args.workdir, max_slides=args.max_slides, language=args.language, force=True)
        v = S.validate_spec(spec)
        if not v["ok"]:
            rec.setdefault("warnings", []).extend(["spec error: " + e for e in v["errors"]])
        out = _build_and_finish(rec, spec, args.workdir, args.output, opts)
        _print_run_summary(out)
        return out
    except Exception as exc:  # noqa: BLE001
        if getattr(args, "debug", False):
            raise
        out = _write_blocked({"input_dir": args.input, "case_id": "unknown", "constraints": {}},
                             args, "unhandled pipeline error: %s: %s" % (type(exc).__name__, exc))
        _print_run_summary(out)
        return out


def _write_blocked(rec: dict, args, reason: str) -> dict:
    out_dir = getattr(args, "output", None) or "."
    os.makedirs(out_dir, exist_ok=True)
    result = {
        "schema_version": "p2s-result/v1",
        "case_id": rec.get("case_id") or "unknown",
        "status": "blocked",
        "outcome": "blocked",
        "summary": "blocked: " + reason,
        "status_reasons": [reason],
        "sources": _source_manifest(rec) if rec.get("input_dir") else [],
        "uncertainties": [{"kind": "blocked", "severity": "high", "detail": reason}],
        "change_log": [{"step": "run", "action": "blocked", "detail": reason}],
    }
    _write_json(os.path.join(out_dir, "result.json"), result)
    return {"status": "blocked", "outcome": "blocked", "output": out_dir, "result": result,
            "validation": {"status": "blocked", "n_checks": 0, "n_failed": 0, "failed_ids": [],
                           "detail": reason},
            "render": {"ok": False, "errors": [reason]}, "build_report": {}}


def _print_run_summary(out: dict) -> None:
    val = out.get("validation") or {}
    print("STATUS: %s (%s)" % (out.get("status"), out.get("outcome")))
    print("slides:", (out.get("result") or {}).get("slide_count"),
          "| failed checks:", val.get("failed_ids"))
    rm = out.get("render") or {}
    print("render:", rm.get("renderer"), "pdf:", rm.get("pdf"), "previews:", len(rm.get("previews") or []))
    print("output:", out.get("output"))
    print("result.json:", os.path.join(out.get("output") or "", "result.json"))


def cmd_draft(args):
    rec = recon(args.input, template=args.template, starting_deck=args.starting_deck)
    os.makedirs(args.workdir, exist_ok=True)
    _write_json(os.path.join(args.workdir, "recon.json"), rec)
    structure = analyze(rec, args.workdir)
    spec = draft(rec, args.workdir, max_slides=args.max_slides, language=args.language, force=True)
    v = S.validate_spec(spec)
    print(json.dumps({"spec": os.path.join(args.workdir, "slide_spec.json"),
                      "n_slides": len(spec.get("slides") or []),
                      "ok": v["ok"], "errors": v["errors"], "warnings": v["warnings"],
                      "titles": [s.get("title") for s in spec.get("slides") or []]},
                     ensure_ascii=False, indent=1))
    return spec


def cmd_spec_check(args):
    """Fast lint of slide_spec.json: structure warnings + quote / number verification.

    Lets an agent iterate on the content of the spec (titles, bullets, notes,
    table_data, evidence) without a full build / render cycle.  Exit code 0 when
    the spec is valid and every quote / number checks out, 1 otherwise.
    """
    workdir = args.workdir
    spec_path = args.spec or os.path.join(workdir, "slide_spec.json")
    spec = _read_json(spec_path)
    if spec is None:
        print("ERROR: cannot read spec:", spec_path)
        sys.exit(2)
    if workdir:
        _resolve_spec_figures(spec, workdir)
    v = S.validate_spec(spec)
    page_texts = []
    if workdir and os.path.exists(os.path.join(workdir, "paper_text.txt")):
        page_texts = _read_text(os.path.join(workdir, "paper_text.txt")).split("\f")
    elif args.input:
        try:
            rec = recon(args.input)
            page_texts = _page_texts_for_verification(workdir or ".", rec)
        except Exception:
            page_texts = []
    content = EV.check_spec_content(spec, page_texts) if page_texts else {"checked": False}
    ok = bool(v["ok"]) and not content.get("unverified_quotes") and not content.get("unverified_numbers")
    report = {
        "spec": spec_path, "ok": ok, "n_slides": len(spec.get("slides") or []),
        "errors": v["errors"], "warnings": v["warnings"],
        "content_checked": bool(content.get("checked")),
        "quotes": content.get("quotes"),
        "unverified_quotes": content.get("unverified_quotes", []),
        "unverified_numbers": content.get("unverified_numbers", []),
        "slides_without_evidence": content.get("slides_without_evidence", []),
        "native_table_slides": [i for i, sl in enumerate(spec.get("slides") or [], 1) if sl.get("table_data")],
    }
    print(json.dumps(report, ensure_ascii=False, indent=1))
    if not ok:
        sys.exit(1)
    return report


def cmd_build(args):
    rec = recon(args.input, template=args.template, starting_deck=args.starting_deck)
    os.makedirs(args.workdir, exist_ok=True)
    _write_json(os.path.join(args.workdir, "recon.json"), rec)
    spec_path = args.spec or os.path.join(args.workdir, "slide_spec.json")
    spec = _read_json(spec_path)
    if spec is None:
        print("ERROR: cannot read spec:", spec_path)
        sys.exit(2)
    opts = {"template": args.template, "starting_deck": args.starting_deck,
            "no_render": args.no_render, "no_captions": args.no_captions, "dpi": args.dpi}
    out = _build_and_finish(rec, spec, args.workdir, args.output, opts)
    _print_run_summary(out)
    return out


def cmd_render(args):
    os.makedirs(args.out, exist_ok=True)
    manifest = R.render_deck(args.pptx, args.out, dpi=args.dpi)
    _write_json(os.path.join(args.out, "render_manifest.json"), manifest)
    print(json.dumps(manifest, ensure_ascii=False, indent=1))
    return manifest


def cmd_check(args):
    out_dir = args.output
    result = _read_json(os.path.join(out_dir, "result.json")) or {}
    spec = _read_json(os.path.join(args.workdir, "slide_spec.json")) if args.workdir else None
    if spec is None and args.spec:
        spec = _read_json(args.spec)
    ev = _read_json(os.path.join(out_dir, "evidence_map.json"))
    rm = _read_json(os.path.join(out_dir, "render_manifest.json"))
    br = _read_json(os.path.join(out_dir, "build_report.json"))
    deck = os.path.join(out_dir, "deck.pptx")
    outline = V.deck_outline(deck) if os.path.exists(deck) else {"n_slides": 0, "slides": [], "layouts": []}
    constraints = (spec or {}).get("constraints") or {}
    cc = _read_json(os.path.join(out_dir, "contract_check.json"))
    val = V.validate_all(outline, spec, ev, rm, br, constraints, cc, out_dir)
    _write_json(os.path.join(out_dir, "validation_report.json"), val)
    with open(os.path.join(out_dir, "self_check.md"), "w", encoding="utf-8") as fh:
        fh.write(V.self_check_markdown(val, result.get("case_id") or ""))
    print("STATUS:", val["status"], "| checks:", val["n_checks"], "| failed:", val["failed_ids"])
    return val


def cmd_summary(args):
    r = _read_json(os.path.join(args.output, "result.json")) or {}
    print(json.dumps({k: r.get(k) for k in ("case_id", "status", "outcome", "summary", "slide_count",
                                              "deck", "pdf", "evidence_map", "speaker_notes",
                                              "validation_summary")}, ensure_ascii=False, indent=1))
    return r


def main(argv=None):
    ap = argparse.ArgumentParser(prog="p2s.py", description="paper-to-academic-ppt skill pipeline")
    sub = ap.add_subparsers(dest="cmd")

    def common(p, need_output=False):
        p.add_argument("--input", default="/input", help="input directory with case.json / task.md / materials")
        p.add_argument("--workdir", default="/app/work", help="working directory for intermediate artefacts")
        p.add_argument("--template", default=None, help="explicit template .pptx/.potx path")
        p.add_argument("--starting-deck", dest="starting_deck", default=None,
                       help="explicit starting deck .pptx to adapt in place")

    p = sub.add_parser("recon"); common(p); p.add_argument("--json", action="store_true"); p.set_defaults(fn=cmd_recon)
    p = sub.add_parser("draft"); common(p); p.add_argument("--max-slides", type=int, default=None)
    p.add_argument("--language", default=None); p.set_defaults(fn=cmd_draft)
    p = sub.add_parser("spec-check"); p.add_argument("--workdir", default="/app/work")
    p.add_argument("--spec", default=None); p.add_argument("--input", default=None)
    p.set_defaults(fn=cmd_spec_check)
    p = sub.add_parser("run"); common(p); p.add_argument("--output", default="/app/output")
    p.add_argument("--spec", default=None); p.add_argument("--redraft", action="store_true")
    p.add_argument("--max-slides", type=int, default=None); p.add_argument("--language", default=None)
    p.add_argument("--no-render", action="store_true"); p.add_argument("--no-captions", action="store_true")
    p.add_argument("--dpi", type=int, default=110); p.add_argument("--debug", action="store_true")
    p.set_defaults(fn=cmd_run)
    p = sub.add_parser("build"); common(p); p.add_argument("--output", default="/app/output")
    p.add_argument("--spec", default=None); p.add_argument("--no-render", action="store_true")
    p.add_argument("--no-captions", action="store_true"); p.add_argument("--dpi", type=int, default=110)
    p.set_defaults(fn=cmd_build)
    p = sub.add_parser("render"); p.add_argument("--pptx", required=True); p.add_argument("--out", required=True)
    p.add_argument("--dpi", type=int, default=110); p.set_defaults(fn=cmd_render)
    p = sub.add_parser("check"); p.add_argument("--output", default="/app/output")
    p.add_argument("--workdir", default=None); p.add_argument("--spec", default=None); p.set_defaults(fn=cmd_check)
    p = sub.add_parser("summary"); p.add_argument("--output", default="/app/output"); p.set_defaults(fn=cmd_summary)

    args = ap.parse_args(argv)
    if not getattr(args, "fn", None):
        ap.print_help()
        sys.exit(2)
    return args.fn(args)


if __name__ == "__main__":
    main()
