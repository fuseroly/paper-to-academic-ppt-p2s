#!/usr/bin/env python3
"""selftest.py - regression tests for the paper-to-academic-ppt skill.

Pure standard library required.  Tests that need optional pieces report SKIP:
  * reportlab                  -> synthetic paper PDF generation (end-to-end test)
  * python-pptx                -> independent readback cross-check
  * any office renderer        -> PDF/PNG render test

Run:  python3 selftest.py            (fast, no office renderer needed)
      python3 selftest.py --render   (also exercise the office renderer if present)
"""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import p2s_pptx as E
import p2s_spec as S
import p2s_build as B
import p2s_evidence as EV
import p2s_validate as V
import p2s_contract as C
import p2s_render as R

RESULTS = []


def check(name, fn):
    try:
        res = fn()
        if res == "skip":
            RESULTS.append((name, "SKIP", ""))
            print("[SKIP] %s" % name)
        else:
            RESULTS.append((name, "PASS", ""))
            print("[PASS] %s" % name)
    except SkipTest as exc:
        RESULTS.append((name, "SKIP", str(exc)))
        print("[SKIP] %s (%s)" % (name, exc))
    except Exception as exc:  # noqa: BLE001
        import traceback
        tb = traceback.format_exc().splitlines()[-3:]
        RESULTS.append((name, "FAIL", str(exc)))
        print("[FAIL] %s: %s\n       %s" % (name, exc, " | ".join(tb)))


class SkipTest(Exception):
    pass


def _tmp():
    return tempfile.mkdtemp(prefix="p2s_selftest_")


# --------------------------------------------------------------------------
# PPTX engine tests
# --------------------------------------------------------------------------
def test_default_template_and_engine():
    d = _tmp()
    try:
        tpl = E.default_template()
        tpl_path = os.path.join(d, "tpl.pptx")
        tpl.save(tpl_path)
        layouts = tpl.layouts()
        assert len(layouts) == 7, len(layouts)
        pkg = E.Pptx.open(tpl_path)
        # master footer: the 9 pt footer line must sit fully inside the slide (no clipped descenders)
        W, H = pkg.slide_size()
        mgeo = {}
        for sp in pkg.tree("ppt/slideMasters/slideMaster1.xml").iter(E.P("sp")):
            nm = sp.find(".//" + E.P("cNvPr"))
            if nm is not None and nm.get("name") in ("Footer Bar", "Footer Text"):
                off = sp.find(".//" + E.A("off"))
                ext = sp.find(".//" + E.A("ext"))
                rpr = sp.find(".//" + E.A("rPr"))
                mgeo[nm.get("name")] = (int(off.get("y")), int(ext.get("cy")),
                                        int(rpr.get("sz")) / 100.0 if rpr is not None and rpr.get("sz") else None)
        fy, fcy, fsz = mgeo["Footer Text"]
        line_emu = fsz * 1.22 * 12700.0
        assert fy + fcy / 2.0 + line_emu / 2.0 <= H - 12700.0, ("footer line clipped at slide bottom", mgeo, H)
        assert fy >= 0 and fy + fcy <= H and mgeo["Footer Bar"][0] + mgeo["Footer Bar"][1] <= H, mgeo
        s1 = pkg.add_slide("ppt/slideLayouts/slideLayout1.xml")
        t = pkg.find_placeholder_shape(s1, ("ctrTitle", "title"))
        b = pkg.find_placeholder_shape(s1, ("subTitle", "body", "obj"))
        pkg.set_paragraphs(s1, t["id"], ["Synthetic Title"])
        pkg.set_paragraphs(s1, b["id"], ["Subtitle line"])
        pkg.set_notes(s1, "note line 1\nnote line 2")
        s2 = pkg.add_slide("ppt/slideLayouts/slideLayout3.xml")
        t2 = pkg.find_placeholder_shape(s2, ("title",))
        b2 = pkg.find_placeholder_shape(s2, ("body", "obj"))
        pkg.set_paragraphs(s2, t2["id"], ["Bullet slide"])
        pkg.set_paragraphs(s2, b2["id"], [{"text": "**Bold** start", "level": 0}, {"text": "sub point", "level": 1}])
        # textbox, picture, table
        pkg.add_textbox(s2, 100000, 100000, 2000000, 300000, [{"text": "caption", "size": 10}])
        png = os.path.join(d, "img.png")
        _make_png(png, 64, 40)
        sid, geom = pkg.add_picture(s2, png, 5000000, 2000000, 4000000, 3000000)
        tid = pkg.add_table(s2, 500000, 5000000, 6000000, 900000, [["A", "B"], ["1", "2"]])
        out = os.path.join(d, "deck.pptx")
        pkg.save(out)

        pkg2 = E.Pptx.open(out)
        assert len(pkg2.slide_parts()) == 2
        assert pkg2.get_notes(s1) == "note line 1\nnote line 2"
        shapes2 = pkg2.slide_shapes(s2)
        assert any(s["kind"] == "pic" for s in shapes2)
        assert any(s["has_table"] for s in shapes2)
        # notes master must use its own theme part (PowerPoint corruption regression)
        nm_rels = pkg2.rels("ppt/notesMasters/notesMaster1.xml")
        theme_targets = [r[2] for r in nm_rels if r[1].endswith("/theme")]
        assert theme_targets and "theme2.xml" in theme_targets[0], theme_targets
        assert "ppt/theme/theme2.xml" in pkg2.parts
        return True
    finally:
        shutil.rmtree(d, ignore_errors=True)


def _make_png(path, w=64, h=40):
    """Write a tiny valid PNG using zlib only."""
    import struct
    import zlib
    raw = b"".join(b"\x00" + b"\x20\x60\xa0" * w for _ in range(h))
    def chunk(tag, data):
        c = struct.pack(">I", len(data)) + tag + data
        return c + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) \
          + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")
    with open(path, "wb") as fh:
        fh.write(png)


def test_clone_remove_slide():
    pkg = E.default_template()
    a = pkg.add_slide("ppt/slideLayouts/slideLayout3.xml")
    b = pkg.add_slide("ppt/slideLayouts/slideLayout3.xml")
    c = pkg.clone_slide(a)
    assert len(pkg.slide_parts()) == 3
    pkg.remove_slide(b)
    assert len(pkg.slide_parts()) == 2
    d = _tmp()
    try:
        out = os.path.join(d, "x.pptx")
        pkg.save(out)
        assert len(E.Pptx.open(out).slide_parts()) == 2
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_deterministic_output():
    d = _tmp()
    try:
        spec = _mini_spec()
        p1 = os.path.join(d, "a.pptx")
        p2 = os.path.join(d, "b.pptx")
        B.build_deck(spec, p1)
        B.build_deck(spec, p2)
        h1 = hashlib.sha256(open(p1, "rb").read()).hexdigest()
        h2 = hashlib.sha256(open(p2, "rb").read()).hexdigest()
        assert h1 == h2, "deck build is not byte-deterministic"
    finally:
        shutil.rmtree(d, ignore_errors=True)


def _mini_spec():
    return {
        "schema_version": "p2s-slide-spec/v1", "case_id": "selftest", "language": "en",
        "deck_title": "Selftest deck", "audience": "test", "duration_minutes": 5, "max_slides": 6,
        "slides": [
            {"id": "S01", "role": "title", "title": "A synthetic paper title",
             "subtitle": [{"text": "A. Author", "size": 20}],
             "bullets": [], "notes": {"say": "Open the talk and introduce the paper title.", "transition": "Next.", "qa": []},
             "evidence": [{"type": "section", "ref": "1. Introduction", "page": 1, "quote": "Cadmium is a heavy metal."}]},
            {"id": "S02", "role": "bullets", "title": "Key background claim",
             "bullets": [{"text": "First point with 42%", "level": 0}, {"text": "Second point", "level": 0}],
             "notes": {"say": "Explain the background claim in one minute.", "transition": "Next.", "qa": ["Q?"]},
             "evidence": [{"type": "section", "ref": "1. Introduction", "page": 1, "quote": "It accumulates in rice grains (Fig. 1)."}]},
            {"id": "S03", "role": "closing", "title": "Take-home message",
             "bullets": [{"text": "Conclusion point", "level": 0}],
             "notes": {"say": "Close with the take-home message and thank the audience.", "transition": "", "qa": []},
             "evidence": [{"type": "section", "ref": "Fig. 1", "page": 2, "quote": "We measured 0.21 mg/kg in the control."}]},
        ],
    }


# --------------------------------------------------------------------------
# spec / text utilities
# --------------------------------------------------------------------------
def test_sentence_split_and_shorten():
    sents = S.split_sentences("First sentence is here. Second sentence, e.g. with an abbreviation, follows. "
                              "Third one (Fig. 2) ends here.")
    assert len(sents) == 3, sents
    zh = S.split_sentences("这是第一句。这是第二句！第三句？")
    assert len(zh) == 3, zh
    long = "This is a very long sentence that keeps going with many words and should be shortened sensibly at a boundary, without breaking words."
    s = S.shorten(long, 60)
    assert len(s) <= 65 and s.endswith("\u2026"), s
    assert S.shorten("short text.", 50) == "short text"


def test_constraints():
    case = {"audience": "first-year PhD students", "duration_minutes": 12}
    task = "**听众**：本科生\n**时长**：8 分钟汇报\n**页数上限**：不超过 10 页（含封面）\n**语言**：英文\n"
    con = S.derive_constraints(case, task)
    assert con["audience"] == "first-year PhD students"
    assert con["duration_minutes"] == 12
    assert con["max_slides"] == 10
    assert con["language"] == "en"
    con2 = S.derive_constraints({}, "Audience: lab meeting\n15 minutes\nno more than 8 slides\nWrite in Chinese")
    assert con2["max_slides"] == 8 and con2["duration_minutes"] == 15
    assert con2["audience"].lower().startswith("lab meeting")
    assert con2["language"] == "zh"
    con3 = S.derive_constraints({}, "**语言**：中文\n**页数上限**：不超过 7 页\n", {"title": "中文标题"})
    assert con3["language"] == "zh" and con3["max_slides"] == 7


def test_spec_validation():
    spec = _mini_spec()
    v = S.validate_spec(spec)
    assert v["ok"], v["errors"]
    spec["max_slides"] = 2
    v = S.validate_spec(spec)
    assert not v["ok"] and any("exceeds" in e for e in v["errors"])
    spec["slides"][1]["figure"] = {"png": "/nonexistent/x.png"}
    spec["slides"][1]["role"] = "figure"
    spec["max_slides"] = 10
    v = S.validate_spec(spec)
    assert not v["ok"] and any("missing figure file" in e for e in v["errors"])


# --------------------------------------------------------------------------
# evidence
# --------------------------------------------------------------------------
def test_evidence_verification():
    pages = ["1. Introduction\nCadmium is a heavy metal. It accumulates in rice grains (Fig. 1).",
             "Fig. 1. Grain Cd concentration under four treatments. We measured 0.21 mg/kg in the control."]
    full = EV.norm_ws("\n".join(pages))
    r1 = EV.verify_quote("It accumulates in rice grains (Fig. 1).", pages, full)
    assert r1["verified"] and r1["match"] == "exact" and r1["matched_page"] == 1, r1
    r2 = EV.verify_quote("it accumulates in rice grains (fig. 1)", pages, full)  # case/punct diff -> normalized
    assert r2["verified"] and r2["match"] in ("normalized", "exact"), r2
    r3 = EV.verify_quote("This sentence was never written in the paper at all.", pages, full)
    assert not r3["verified"] and r3["match"] == "missing", r3
    nums = EV.paper_numbers(full)
    assert "0.21" in nums and "1" in nums
    spec = _mini_spec()
    spec["slides"][1]["bullets"][0]["text"] = "First point with 42%"
    for sl in spec["slides"]:
        sl.setdefault("notes", {"say": "speaker notes for the selftest slide", "transition": "", "qa": []})
    em = EV.build_evidence_map(spec, {"captions": [{"label": "Fig. 1", "number": "1", "page": 2, "caption": "Fig. 1. x"}],
                                      "sections": [{"heading": "1. Introduction"}, {"heading": "2. Conclusions"}]}, pages)
    assert em["slides"][1]["unverified_numbers"], "invented number 42% should be flagged"
    assert em["slides"][0]["evidence"][0]["verified"]
    assert em["slides"][2]["evidence"][0]["verified"]


# --------------------------------------------------------------------------
# contract
# --------------------------------------------------------------------------
def test_contract_shapes():
    shapes = [
        {"deck": {"file": "deck.pptx", "description": "editable deck"},
         "evidence_map": {"file": "evidence_map.json", "description": "map"},
         "case_id": "x"},
        [{"name": "deck", "file": "slides.pptx"}, {"file": "notes.md", "description": "speaker notes"}],
        {"type": "object", "required": ["deck", "evidence_map"],
         "properties": {"deck": {"file": "deck.pptx", "type": "string"},
                        "evidence_map": {"file": "evidence_map.json"},
                        "speaker_notes": {"file": "speaker_notes.md"}}},
        {"deck": "deck.pptx", "summary": "text summary"},
    ]
    for raw in shapes:
        con = C.find_contract({"output_contract": raw}, "")
        assert con["present"] and len(con["items"]) >= 1, raw
    con = C.find_contract({"output_contract": shapes[0]}, "")
    names = [i["name"] for i in con["items"]]
    assert names == ["deck", "evidence_map", "case_id"], names
    kinds = {i["name"]: C.classify_item(i) for i in con["items"]}
    assert kinds["deck"] == "deck" and kinds["evidence_map"] == "evidence_map", kinds
    # materialize in a temp output dir
    d = _tmp()
    try:
        for f in ("deck.pptx", "deck.pdf", "evidence_map.json", "evidence_map.md", "speaker_notes.md",
                  "slide_outline.json", "validation_report.json", "self_check.md"):
            open(os.path.join(d, f), "wb").write(b"x")
        canonical = {"deck_abs": os.path.join(d, "deck.pptx"), "pdf_abs": os.path.join(d, "deck.pdf"),
                     "evidence_map_abs": os.path.join(d, "evidence_map.json"),
                     "evidence_map_md_abs": os.path.join(d, "evidence_map.md"),
                     "speaker_notes_md_abs": os.path.join(d, "speaker_notes.md"),
                     "outline_abs": os.path.join(d, "slide_outline.json"),
                     "validation_abs": os.path.join(d, "validation_report.json"),
                     "self_check_md_abs": os.path.join(d, "self_check.md"),
                     "previews_abs": [], "outline": {"slides": []}, "status": "complete",
                     "case_id": "c1", "slide_count": 3, "evidence_map_rel": "evidence_map.json",
                     "speaker_notes_rel": "speaker_notes.md", "outline_rel": "slide_outline.json",
                     "validation_rel": "validation_report.json", "deck_rel": "deck.pptx"}
        cc, mirrored = C.materialize(con, d, canonical)
        assert cc["ok"], cc
        assert mirrored["deck"] == "deck.pptx"
        res = C.build_result("c1", con, mirrored, canonical)
        assert res["case_id"] == "c1" and res["deck"] == "deck.pptx" and "summary" in res
    finally:
        shutil.rmtree(d, ignore_errors=True)


# --------------------------------------------------------------------------
# validation
# --------------------------------------------------------------------------
def test_validation_and_crosscheck():
    d = _tmp()
    try:
        spec = _mini_spec()
        out = os.path.join(d, "deck.pptx")
        rep = B.build_deck(spec, out)
        assert not rep["errors"], rep["errors"]
        outline = V.deck_outline(out)
        val = V.validate_all(outline, spec, None, None, rep, {"max_slides": 6}, None, None)
        assert val["n_failed"] == 0, [c for c in val["checks"] if c["ok"] is False]
        assert any(c["id"] == "python_pptx_crosscheck" for c in val["checks"])
        md = V.self_check_markdown(val, "x")
        assert "PASS" in md
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_python_pptx_readback():
    try:
        import pptx  # noqa: F401
    except Exception:
        raise SkipTest("python-pptx not installed")
    d = _tmp()
    try:
        spec = _mini_spec()
        out = os.path.join(d, "deck.pptx")
        B.build_deck(spec, out)
        from pptx import Presentation
        prs = Presentation(out)
        assert len(prs.slides) == 3
        assert prs.slides[0].shapes.title.text == "A synthetic paper title"
        assert "Open the talk" in prs.slides[0].notes_slide.notes_text_frame.text
    finally:
        shutil.rmtree(d, ignore_errors=True)


# --------------------------------------------------------------------------
# end-to-end synthetic PDF case (needs reportlab + a PDF text backend)
# --------------------------------------------------------------------------
def _make_synth_pdf(path):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.graphics.shapes import Drawing, Rect, String

    body = ParagraphStyle("b", fontName="Times-Roman", fontSize=10.5, leading=14, spaceAfter=6)
    h1 = ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=13, leading=16, spaceBefore=8, spaceAfter=4)
    title = ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=17, leading=21, spaceAfter=8)
    cap = ParagraphStyle("c", fontName="Times-Roman", fontSize=9.2, leading=12, spaceBefore=3, spaceAfter=8)
    st = [
        Paragraph("Synthetic test paper: effect of compound X on yield Y", title),
        Paragraph("A. Author, B. Author", body),
        Paragraph("Abstract", h1),
        Paragraph("Compound X is widely used, but its effect on yield Y remains unclear. We tested four doses of "
                  "compound X in a controlled experiment. Yield Y increased from 10 t/ha to 14 t/ha at the highest "
                  "dose, a gain of 40%. We conclude that compound X improves yield Y (Fig. 1).", body),
        Paragraph("1. Introduction", h1),
        Paragraph("Yield Y is an important trait. However, the effect of compound X has not been tested in the "
                  "field. We hypothesised that compound X would increase yield Y in a dose-dependent manner.", body),
        Paragraph("2. Methods", h1),
        Paragraph("2.1 Experimental design", h1),
        Paragraph("The experiment used a randomised complete block design with four treatments (0, 10, 20 and "
                  "40 kg/ha compound X) and four replicates.", body),
        Paragraph("3. Results", h1),
        Paragraph("3.1 Yield response", h1),
        Paragraph("Yield Y increased from 10 t/ha in the control to 14 t/ha at the highest dose (Fig. 1). The "
                  "10 and 20 kg/ha treatments increased yield by 15% and 28%, respectively.", body),
        Spacer(1, 4),
        Drawing(300, 90, Rect(20, 20, 60, 40, fillColor=None), Rect(110, 20, 60, 56, fillColor=None),
                Rect(200, 20, 60, 80, fillColor=None)),
        Paragraph("Fig. 1. Yield Y (t/ha) under four doses of compound X. Bars are means of four replicates.", cap),
        Paragraph("4. Conclusions", h1),
        Paragraph("Compound X increased yield Y by up to 40% without adverse effects. Field validation across "
                  "sites is needed.", body),
    ]
    SimpleDocTemplate(path, pagesize=A4, leftMargin=56, rightMargin=56, topMargin=56, bottomMargin=56,
                      title="Synthetic test paper: effect of compound X on yield Y").build(st)


def test_end_to_end_synthetic():
    try:
        import reportlab  # noqa: F401
    except Exception:
        raise SkipTest("reportlab not installed")
    from pptx import Presentation
    if not (R.has_pypdfium2() or R.has_fitz() or R.find_soffice() or R.find_powerpoint() or shutil.which("pdftotext")):
        raise SkipTest("no PDF text/render backend available")
    d = _tmp()
    try:
        inp = os.path.join(d, "input"); mat = os.path.join(inp, "materials"); os.makedirs(mat)
        _make_synth_pdf(os.path.join(mat, "paper.pdf"))
        tpl = E.default_template(); tpl.save(os.path.join(mat, "template.pptx"))
        case = {"case_id": "selftest-synth", "audience": "lab meeting", "duration_minutes": 8, "max_slides": 8,
                "language": "en", "paper": "materials/paper.pdf", "template": "materials/template.pptx",
                "output_contract": {"deck": {"file": "deck.pptx", "description": "editable deck"},
                                    "evidence_map": {"file": "evidence_map.json", "description": "evidence"},
                                    "slide_outline": {"file": "slide_outline.json"},
                                    "speaker_notes": {"file": "speaker_notes.md"},
                                    "validation_report": {"file": "validation_report.json"}}}
        json.dump(case, open(os.path.join(inp, "case.json"), "w", encoding="utf-8"), ensure_ascii=False)
        open(os.path.join(inp, "task.md"), "w", encoding="utf-8").write("Audience: lab meeting. 8 minutes. No more than 8 slides.\n")
        out = os.path.join(d, "output"); work = os.path.join(d, "work")
        r = subprocess.run([sys.executable, os.path.join(HERE, "p2s.py"), "run", "--input", inp,
                            "--output", out, "--workdir", work, "--no-render"],
                           capture_output=True, text=True, timeout=300)
        assert r.returncode == 0, r.stderr[-500:]
        res = json.load(open(os.path.join(out, "result.json"), encoding="utf-8"))
        assert res["case_id"] == "selftest-synth"
        assert res["status"] in ("partial", "complete"), res["status"]
        assert os.path.exists(os.path.join(out, "deck.pptx"))
        for k in ("deck", "evidence_map", "slide_outline", "speaker_notes", "validation_report"):
            assert k in res and res[k], k
        # verifiable top-level aliases (P0-4): rendering hashes, notes summary, changes, provenance
        assert res["notes"]["file"] == "speaker_notes.md" and res["notes"]["slides"] == res["slide_count"]
        assert res["changes"] == res["change_log"] and res["provenance"]["sources"]
        assert res["rendering"]["deck_sha256"] == hashlib.sha256(open(os.path.join(out, "deck.pptx"), "rb").read()).hexdigest()
        ev = json.load(open(os.path.join(out, "evidence_map.json"), encoding="utf-8"))
        assert ev["counts"]["unverified"] == 0, ev["counts"]
        prs = Presentation(os.path.join(out, "deck.pptx"))
        assert 3 <= len(prs.slides) <= 8, len(prs.slides)
        val = json.load(open(os.path.join(out, "validation_report.json"), encoding="utf-8"))
        non_render_fails = [f for f in val["failed_ids"] if not f.startswith("render") and f != "output_contract"]
        assert not non_render_fails, non_render_fails
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_blocked_when_no_pdf():
    d = _tmp()
    try:
        inp = os.path.join(d, "input"); os.makedirs(inp)
        json.dump({"case_id": "blocked-case"}, open(os.path.join(inp, "case.json"), "w"))
        open(os.path.join(inp, "task.md"), "w").write("No paper provided.")
        out = os.path.join(d, "output"); work = os.path.join(d, "work")
        r = subprocess.run([sys.executable, os.path.join(HERE, "p2s.py"), "run", "--input", inp,
                            "--output", out, "--workdir", work, "--no-render"],
                           capture_output=True, text=True, timeout=120)
        res = json.load(open(os.path.join(out, "result.json"), encoding="utf-8"))
        assert res["status"] == "blocked" and res["status_reasons"], res
        assert res["case_id"] == "blocked-case"
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_markdown_input_fallback():
    d = _tmp()
    try:
        inp = os.path.join(d, "input"); os.makedirs(inp)
        open(os.path.join(inp, "paper.md"), "w", encoding="utf-8").write(
            "# A markdown study of Z\n\n## Abstract\n\nZ improves W by 25% in our tests.\n\n## 1. Introduction\n\n"
            "W is important. However, Z has rarely been measured.\n\n## 2. Methods\n\nWe measured W in 12 samples.\n\n"
            "## 3. Results\n\nW increased by 25% (Fig. 1).\n\nFig. 1. W under Z treatment.\n\n## 4. Conclusions\n\n"
            "Z improves W.\n")
        json.dump({"case_id": "md-case", "max_slides": 6}, open(os.path.join(inp, "case.json"), "w"))
        out = os.path.join(d, "output"); work = os.path.join(d, "work")
        r = subprocess.run([sys.executable, os.path.join(HERE, "p2s.py"), "run", "--input", inp,
                            "--output", out, "--workdir", work, "--no-render"],
                           capture_output=True, text=True, timeout=180)
        assert r.returncode == 0, r.stderr[-400:]
        res = json.load(open(os.path.join(out, "result.json"), encoding="utf-8"))
        assert res["status"] in ("partial", "complete")
        assert os.path.exists(os.path.join(out, "deck.pptx"))
        unc = json.load(open(os.path.join(out, "uncertainties.json"), encoding="utf-8"))["items"]
        assert any(u["kind"] == "figure_unavailable" for u in unc), unc
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_blocked_on_corrupt_pdf():
    d = _tmp()
    try:
        inp = os.path.join(d, "input"); mat = os.path.join(inp, "materials"); os.makedirs(mat)
        open(os.path.join(mat, "paper.pdf"), "wb").write(b"%PDF-1.4\nthis is not a real pdf body\x00\x01garbage")
        json.dump({"case_id": "corrupt-case"}, open(os.path.join(inp, "case.json"), "w"))
        out = os.path.join(d, "output"); work = os.path.join(d, "work")
        subprocess.run([sys.executable, os.path.join(HERE, "p2s.py"), "run", "--input", inp,
                        "--output", out, "--workdir", work, "--no-render"],
                       capture_output=True, text=True, timeout=180)
        res = json.load(open(os.path.join(out, "result.json"), encoding="utf-8"))
        assert res["status"] == "blocked", res.get("status")
        assert res["case_id"] == "corrupt-case"
        assert any("pdf" in r.lower() or "encrypt" in r.lower() or "extract" in r.lower()
                   for r in res["status_reasons"]), res["status_reasons"]
        assert res["uncertainties"] and res["change_log"]
    finally:
        shutil.rmtree(d, ignore_errors=True)


def _zh_structure():
    return {
        "title": "\u751f\u7269\u70ad\u964d\u4f4e\u7a3b\u7c73\u9549\u79ef\u7d2f\u7684\u4e24\u5b63\u7530\u95f4\u8bd5\u9a8c",
        "authors": ["\u5f20\u4e3d\u5a1c", "\u9648\u7f8e\u73b2"],
        "abstract": "\u751f\u7269\u70ad\u65bd\u7528\u53ef\u4ee5\u964d\u4f4e\u7a3b\u7c73\u9549\u542b\u91cf\u3002\u6211\u4eec\u5728\u4e24\u5b63\u7530\u95f4\u8bd5\u9a8c\u4e2d\u8bc4\u4f30\u4e86\u56db\u79cd\u65bd\u7528\u91cf\u3002"
                    "\u7ed3\u679c\u8868\u660e\u9ad8\u5242\u91cf\u751f\u7269\u70ad\u4f7f\u7c73\u7c92\u9549\u964d\u4f4e38%\u3002",
        "keywords": [], "references_present": True, "n_pages": 2, "n_chars": 400, "backend": "test",
        "sections": [
            {"heading": "1 \u5f15\u8a00", "level": 1, "page": 1,
             "text": "\u9549\u662f\u4e00\u79cd\u91cd\u91d1\u5c5e\u6c61\u67d3\u7269\u3002\u7136\u800c\uff0c\u5173\u4e8e\u751f\u7269\u70ad\u5728\u65b9\u6cd5\u5b66\u4e0a\u7684\u6548\u679c\u5c1a\u4e0d\u6e05\u695a\u3002\u672c\u7814\u7a76\u5047\u8bbe\u751f\u7269\u70ad\u53ef\u4ee5\u964d\u4f4e\u7c73\u7c92\u9549\u79ef\u7d2f\u3002"},
            {"heading": "2 \u6750\u6599\u4e0e\u65b9\u6cd5", "level": 1, "page": 1,
             "text": "\u8bd5\u9a8c\u5171\u8bbe\u7f6e\u56db\u4e2a\u5904\u7406\uff0c\u6bcf\u4e2a\u5904\u7406\u4e09\u6b21\u91cd\u590d\u3002"},
            {"heading": "3 \u7ed3\u679c", "level": 1, "page": 2,
             "text": "\u9ad8\u5242\u91cf\u751f\u7269\u70ad\u5904\u7406\u4e0b\u7c73\u7c92\u9549\u542b\u91cf\u964d\u4f4e\u4e8638%\uff08\u56fe1\uff09\u3002\u4f4e\u5242\u91cf\u5904\u7406\u7684\u964d\u5e45\u4e3a12%\u3002"},
            {"heading": "4 \u7ed3\u8bba", "level": 1, "page": 2,
             "text": "\u751f\u7269\u70ad\u65bd\u7528\u53ef\u4ee5\u964d\u4f4e\u7a3b\u7c73\u9549\u79ef\u7d2f\u3002\u957f\u671f\u7530\u95f4\u6548\u5e94\u9700\u8981\u8fdb\u4e00\u6b65\u9a8c\u8bc1\u3002"},
        ],
        "captions": [
            {"kind": "figure", "label": "\u56fe1", "number": "1", "page": 2,
             "caption": "\u56fe1 \u4e0d\u540c\u751f\u7269\u70ad\u5904\u7406\u4e0b\u7c73\u7c92\u9549\u542b\u91cf\u7684\u53d8\u5316\u3002"},
        ],
        "crops": [],
    }


def test_chinese_draft_and_exact_slides():
    st = _zh_structure()
    import p2s_spec as SP
    con = {"audience": "\u7814\u7a76\u751f\u7ec4\u4f1a", "duration_minutes": 6, "max_slides": 8, "language": "zh"}
    spec = SP.draft_spec(st, [], con, "zh-case", paper_path="materials/paper.pdf", language="zh")
    v = SP.validate_spec(spec)
    assert v["ok"], v["errors"]
    assert spec["language"] == "zh"
    assert any("\u751f\u7269\u70ad" in s["title"] for s in spec["slides"]), [s["title"] for s in spec["slides"]]
    bullets = sum(len(s.get("bullets") or []) for s in spec["slides"])
    assert bullets >= 4, bullets
    # exact slide count: the spec is padded / trimmed to exactly 5 slides
    con2 = dict(con, exact_slides=5, max_slides=5)
    spec2 = SP.draft_spec(st, [], con2, "zh-case-5", paper_path="p.pdf", language="zh")
    assert len(spec2["slides"]) == 5, len(spec2["slides"])
    v2 = SP.validate_spec(spec2)
    assert v2["ok"], v2["errors"]


# --------------------------------------------------------------------------
# P0 hardening: title hygiene / CJK EA fonts / contract bare fields /
# keep-out zones / rendered-PDF geometry audit / result.json aliases
# --------------------------------------------------------------------------
def test_title_hygiene():
    h = S.hygiene_title
    assert h("However, biochar reduced Cd by 38%.") == "Biochar reduced Cd by 38%"
    assert h("Moreover, the effect persisted in both seasons (Fig. 2).") == "The effect persisted in both seasons (Fig. 2)"
    assert h("\u6b64\u5916\uff0c\u751f\u7269\u70ad\u4f7f\u7a3b\u7c73\u9549\u542b\u91cf\u964d\u4f4e 38%\u3002") == "\u751f\u7269\u70ad\u4f7f\u7a3b\u7c73\u9549\u542b\u91cf\u964d\u4f4e 38%"
    assert h("\u603b\u4e4b\uff0c\u751f\u7269\u70ad\u53ef\u4ee5\u964d\u4f4e\u7a3b\u7c73\u9549\u79ef\u7d2f\u3002") == "\u751f\u7269\u70ad\u53ef\u4ee5\u964d\u4f4e\u7a3b\u7c73\u9549\u79ef\u7d2f"
    assert h("Overall, miR-21 was upregulated in tumours.") == "miR-21 was upregulated in tumours"
    long_en = ("However, this sentence keeps going and going with many words to describe the effect of biochar "
               "on cadmium accumulation in rice grains across two seasons and four doses")
    t = h(long_en)
    assert len(t) <= 95 and not t.endswith("\u2026") and t.startswith("This"), t
    long_zh = "\u7136\u800c\uff0c" + "\u9ad8\u5242\u91cf\u5904\u7406\u5728\u4e24\u6b21\u7530\u95f4\u8bd5\u9a8c\u4e2d\u90fd\u663e\u8457\u964d\u4f4e\u4e86\u7a3b\u7c73\u9549\u542b\u91cf\uff0c" * 4 + "\u3002"
    z = h(long_zh)
    assert len(z) <= 95 and not z.endswith(("\u2026", "\u3002", "\uff0c")), z
    assert S._claim_title_from_sentence("However, biochar reduced Cd by 38% (Fig. 1).") == "Biochar reduced Cd by 38%"
    c2 = S._claim_title_from_sentence("We hypothesised that " + "very long claim about biochar " * 8)
    assert len(c2) <= 95 and not c2.endswith("\u2026"), c2
    spec = _mini_spec()
    spec["slides"][1]["title"] = "However, this title was cut \u2026"
    v = S.validate_spec(spec)
    assert any("ellipsis" in w for w in v["warnings"]), v["warnings"]
    assert any("connective" in w for w in v["warnings"]), v["warnings"]


def test_contract_bare_field_shapes():
    con = C.find_contract({"output_contract": {"required_fields": ["deck", "evidence_map", "summary"]}}, "")
    assert [i["name"] for i in con["items"]] == ["deck", "evidence_map", "summary"], con["items"]
    assert all(i.get("field_only") for i in con["items"])
    con2 = C.find_contract({"output_contract": {"deck": True, "evidence_map": True, "summary": True,
                                                  "custom_metric": True}}, "")
    assert [i["name"] for i in con2["items"]] == ["deck", "evidence_map", "summary", "custom_metric"]
    con3 = C.find_contract({"output_contract": {"required_fields": ["deck", "summary"],
                                                  "fields": {"deck": {"file": "deck.pptx"}}}}, "")
    assert [(i["name"], i["file"]) for i in con3["items"]] == [("deck", "deck.pptx"), ("summary", None)]
    con4 = C.find_contract({"output_contract": {"summary": "contract prose is metadata, not a field",
                                                  "deck": {"file": "deck.pptx"}}}, "")
    assert [i["name"] for i in con4["items"]] == ["deck"], con4["items"]
    d = _tmp()
    try:
        for f in ("deck.pptx", "evidence_map.json", "evidence_map.md", "speaker_notes.md", "slide_outline.json",
                  "validation_report.json", "self_check.md"):
            open(os.path.join(d, f), "wb").write(b"x")
        canonical = {"deck_abs": os.path.join(d, "deck.pptx"), "evidence_map_abs": os.path.join(d, "evidence_map.json"),
                     "evidence_map_md_abs": os.path.join(d, "evidence_map.md"),
                     "speaker_notes_md_abs": os.path.join(d, "speaker_notes.md"),
                     "outline_abs": os.path.join(d, "slide_outline.json"),
                     "validation_abs": os.path.join(d, "validation_report.json"),
                     "self_check_md_abs": os.path.join(d, "self_check.md"),
                     "previews_abs": [], "outline": {"slides": []}, "status": "complete", "case_id": "c1",
                     "summary": "a summary", "evidence_map_rel": "evidence_map.json",
                     "speaker_notes_rel": "speaker_notes.md", "outline_rel": "slide_outline.json",
                     "validation_rel": "validation_report.json", "deck_rel": "deck.pptx",
                     "rendering": {"renderer": "x", "pages": 3}, "slide_briefs": [{"index": 1}]}
        cc, mirrored = C.materialize(con2, d, canonical)
        assert cc["ok"], cc
        assert mirrored["deck"] == "deck.pptx" and mirrored["summary"] == "a summary"
        assert mirrored["custom_metric"] is None and cc["warnings"], (mirrored, cc["warnings"])
        res = C.build_result("c1", con2, mirrored, canonical)
        assert res["custom_metric"] is None and res["deck"] == "deck.pptx"
        assert res["rendering"] == {"renderer": "x", "pages": 3}
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_ea_font_injection():
    spec = {"schema_version": "p2s-slide-spec/v1", "case_id": "zh-ea", "language": "zh", "deck_title": "\u4e2d\u6587\u6d4b\u8bd5",
            "max_slides": 2, "slides": [
                {"id": "S01", "role": "title", "title": "\u4e2d\u6587\u6d4b\u8bd5\u6807\u9898",
                 "subtitle": [{"text": "\u5f20\u4e09 2026"}], "bullets": [],
                 "notes": {"say": "\u5f00\u573a\u5148\u4ecb\u7ecd\u8bba\u6587\u9898\u76ee\u4e0e\u7814\u7a76\u95ee\u9898\uff0c\u5e76\u7ed9\u51fa\u6c47\u62a5\u8def\u7ebf\u3002", "transition": "", "qa": []},
                 "evidence": []},
                {"id": "S02", "role": "closing", "title": "\u7ed3\u8bba\u4e0e\u8981\u70b9",
                 "bullets": [{"text": "\u9ad8\u5242\u91cf\u5904\u7406\u4f7f\u9549\u964d\u4f4e 38%\uff08\u56fe1\uff09", "level": 0}],
                 "notes": {"say": "\u603b\u7ed3\u552f\u4e00\u7684\u8981\u70b9\u5e76\u9080\u8bf7\u63d0\u95ee\uff0c\u56de\u7b54\u53ef\u80fd\u7684\u7591\u95ee\u3002", "transition": "", "qa": []},
                 "evidence": []}]}
    d = _tmp()
    try:
        out = os.path.join(d, "deck.pptx")
        rep = B.build_deck(spec, out)
        assert rep.get("ea_font"), rep.get("ea_font_source")
        pkg = E.Pptx.open(out)
        n_cjk = n_ea = 0
        for part in pkg.slide_parts():
            for r in pkg.tree(part).iter(E.A("r")):
                t = r.find(E.A("t"))
                txt = (t.text or "") if t is not None else ""
                if not E._has_cjk(txt):
                    continue
                n_cjk += 1
                rpr = r.find(E.A("rPr"))
                ea = rpr.find(E.A("ea")) if rpr is not None else None
                if ea is not None and ea.get("typeface"):
                    n_ea += 1
                assert rpr is not None and rpr.get("lang") == "zh-CN", (txt, None if rpr is None else rpr.attrib)
        assert n_cjk == n_ea and n_cjk >= 3, (n_cjk, n_ea)
        ol = V.deck_outline(out)
        assert ol["cjk"]["cjk_runs"] == n_cjk and ol["cjk"]["cjk_runs_with_ea"] == n_ea, ol["cjk"]
        val = V.validate_all(ol, spec, None, None, rep, {"max_slides": 2}, None, None)
        assert any(c["id"] == "ea_font_present" and c["ok"] is True for c in val["checks"]), val["checks"]
        # an English-only deck reports the check as skipped
        en = _mini_spec()
        en_out = os.path.join(d, "en.pptx")
        B.build_deck(en, en_out)
        val_en = V.validate_all(V.deck_outline(en_out), en, None, None, None, {"max_slides": 6}, None, None)
        assert any(c["id"] == "ea_font_present" and c["ok"] == "skip" for c in val_en["checks"])
        # a CJK run stripped of its <a:ea> must fail the check
        pkg2 = E.Pptx.open(out)
        part = pkg2.slide_parts()[1]
        removed = False
        for r in pkg2.tree(part).iter(E.A("r")):
            rpr = r.find(E.A("rPr"))
            ea = rpr.find(E.A("ea")) if rpr is not None else None
            if ea is not None:
                rpr.remove(ea)
                removed = True
                break
        assert removed
        pkg2.touch(part)
        bad = os.path.join(d, "bad.pptx")
        pkg2.save(bad)
        val2 = V.validate_all(V.deck_outline(bad), spec, None, None, rep, {"max_slides": 2}, None, None)
        assert any(c["id"] == "ea_font_present" and c["ok"] is False for c in val2["checks"]), val2["checks"]
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_decorative_keepouts():
    tpl = E.default_template()
    mp = tpl.master_parts()[0]
    xml = tpl.parts[mp].decode("utf-8")
    shapes = ('<p:sp><p:nvSpPr><p:cNvPr id="900" name="Footer Bar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
              '<p:spPr><a:xfrm><a:off x="0" y="6720000"/><a:ext cx="12192000" cy="138000"/></a:xfrm>'
              '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
              '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
              '<p:sp><p:nvSpPr><p:cNvPr id="901" name="Full Background"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
              '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm>'
              '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>')
    assert "</p:spTree>" in xml
    tpl.set_part(mp, xml.replace("</p:spTree>", shapes + "</p:spTree>"))
    d = _tmp()
    try:
        p = os.path.join(d, "tpl.pptx")
        tpl.save(p)
        ko = E.Pptx.open(p).decorative_keepouts()
        assert set(ko["by_layout"]) == set(E.Pptx.open(p).layout_parts())
        for lp, zones in ko["by_layout"].items():
            names = [z["name"] for z in zones]
            assert "Footer Bar" in names and "Full Background" not in names, (lp, names)
            zb = [z for z in zones if z["name"] == "Footer Bar"][0]
            assert zb["rect_pt"] == [0.0, 529.1, 960.0, 540.0], zb
    finally:
        shutil.rmtree(d, ignore_errors=True)


def _geom_pages():
    return [
        {"width": 400.0, "height": 300.0, "lines": [
            {"bbox": (50, 40, 200, 56), "text": "Claim line alpha", "block": 0, "size": 12.0},
            {"bbox": (150, 40, 260, 56), "text": "Claim line beta", "block": 1, "size": 12.0},
            {"bbox": (50, 41, 140, 57), "text": "Second line same block", "block": 0, "size": 12.0},
            {"bbox": (50, 200, 120, 210), "text": "tiny footnote", "block": 2, "size": 6.0},
            {"bbox": (360, 150, 420, 162), "text": "runs off the edge", "block": 3, "size": 10.0},
            {"bbox": (50, 250, 220, 262), "text": "bad \ufffd glyph", "block": 4, "size": 10.0},
            {"bbox": (50, 294, 150, 306), "text": "ACME footer text", "block": 5, "size": 9.0},
            {"bbox": (60, 270, 200, 290), "text": "text over the footer bar", "block": 6, "size": 10.0},
        ]},
        {"width": 400.0, "height": 300.0, "lines": []},
    ]


def test_pdf_geometry_audit():
    """Pure-logic audit test: geometry comes from a fabricated page list (no PDF backend needed)."""
    import p2s_pdfqa as Q
    orig = Q.extract_pages
    keepouts = [[{"name": "Footer Bar", "rect_pt": [0.0, 280.0, 400.0, 296.0]}], []]
    try:
        Q.extract_pages = lambda path: ("pymupdf", _geom_pages())
        rec = Q.audit_pdf("fake.pdf", keepouts_per_page=keepouts, template_texts=["ACME footer text"])
        c = rec["counts"]
        assert rec["engine"] == "pymupdf" and rec["pages"] == 2 and rec["page_size_pt"] == [400.0, 300.0]
        # alpha (block 0) overlaps beta (block 1); "same block" line does not overlap others
        assert c["overlaps"] == 1 and rec["overlaps"][0]["a"] == "Claim line alpha", rec["overlaps"]
        assert c["overflows"] == 1 and "runs off" in rec["overflows"][0]["text"], rec["overflows"]
        # the template's own footer sits below the page edge: whitelisted, not an overflow
        assert c["template_overflows"] == 1 and c["template_lines_whitelisted"] == 1
        assert c["missing_glyphs"] == 1 and "\ufffd" in rec["missing_glyphs"][0]["text"]
        assert c["small_font_lines"] == 1 and rec["small_font_lines"][0]["pt"] == 6.0 and rec["min_font_pt"] == 6.0
        assert c["blank_pages"] == 1 and rec["blank_pages"] == [2]
        assert rec["keepouts_checked"] and c["keepout_hits"] == 1 and rec["keepout_hits"][0]["keepout"] == "Footer Bar"
        # poppler-bbox mode has no font sizes -> min_font_pt stays None
        Q.extract_pages = lambda path: ("poppler-bbox", _geom_pages())
        rec2 = Q.audit_pdf("fake.pdf", keepouts_per_page=keepouts, template_texts=["ACME footer text"])
        assert rec2["engine"] == "poppler-bbox" and rec2["min_font_pt"] is None and not rec2["small_font_lines"]
        # no backend -> empty record, never an exception
        Q.extract_pages = lambda path: (None, [])
        rec3 = Q.audit_pdf("fake.pdf")
        assert rec3["engine"] is None and rec3["counts"] == {}
    finally:
        Q.extract_pages = orig


def test_poppler_bbox_parser():
    import p2s_pdfqa as Q
    xml = ('<?xml version="1.0" encoding="UTF-8"?><html xmlns="http://www.w3.org/1999/xhtml"><body><doc>'
           '<page width="960.000" height="540.000"><flow><block xMin="50" yMin="40" xMax="200" yMax="60">'
           '<line xMin="50" yMin="40" xMax="200" yMax="58"><word xMin="50" yMin="40" xMax="80" yMax="58">Hello</word>'
           '<word xMin="85" yMin="40" xMax="120" yMax="58">world</word></line>'
           '<line xMin="50" yMin="62" xMax="150" yMax="78"><word xMin="50" yMin="62" xMax="150" yMax="78">Second</word></line>'
           '</block></flow></page></doc></body></html>')
    pages = Q.parse_poppler_bbox(xml)
    assert len(pages) == 1 and pages[0]["width"] == 960.0 and pages[0]["height"] == 540.0
    lines = pages[0]["lines"]
    assert len(lines) == 2 and lines[0]["text"] == "Hello world" and lines[1]["text"] == "Second"
    assert lines[0]["bbox"] == (50.0, 40.0, 200.0, 58.0) and lines[0]["block"] == 0 == lines[1]["block"]
    assert lines[0]["size"] is None


def test_pdf_geometry_reportlab():
    try:
        from reportlab.pdfgen import canvas
    except Exception:
        raise SkipTest("reportlab not installed")
    import p2s_pdfqa as Q
    if Q._fitz_module() is None:
        raise SkipTest("PyMuPDF not installed")
    d = _tmp()
    try:
        p = os.path.join(d, "geom.pdf")
        c = canvas.Canvas(p, pagesize=(400, 300))
        c.setFont("Helvetica", 10); c.drawString(360, 100, "runs off the right edge of the page")
        c.setFont("Helvetica", 6); c.drawString(50, 200, "tiny footnote text")
        c.setFont("Helvetica", 10); c.drawString(50, 0.5, "ACME footer text")
        c.showPage()
        c.showPage()
        c.save()
        rec = Q.audit_pdf(p, template_texts=["ACME footer text"])
        assert rec["engine"] == "pymupdf" and rec["pages"] == 2
        assert rec["counts"]["overflows"] == 1 and rec["counts"]["template_overflows"] == 1, rec["counts"]
        assert rec["counts"]["small_font_lines"] == 1 and rec["counts"]["blank_pages"] == 1, rec["counts"]
        assert rec["min_font_pt"] == 6.0
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_geometry_validation_checks():
    d = _tmp()
    try:
        spec = _mini_spec()
        out = os.path.join(d, "deck.pptx")
        rep = B.build_deck(spec, out)
        outline = V.deck_outline(out)
        clean_geom = {"engine": "pymupdf", "pages": 3, "page_size_pt": [960.0, 540.0], "keepouts_checked": True,
                      "min_font_pt": 12.0, "overlaps": [], "overflows": [], "template_overflows": [],
                      "keepout_hits": [], "blank_pages": [], "missing_glyphs": [], "small_font_lines": [],
                      "counts": {"lines": 20, "overlaps": 0, "overflows": 0, "template_overflows": 0,
                                 "keepout_hits": 0, "blank_pages": 0, "missing_glyphs": 0,
                                 "small_font_lines": 0, "template_lines_whitelisted": 0}}
        rm_ok = {"ok": True, "renderer": "test", "pdf": "deck.pdf", "previews": ["a.png"] * 3, "pages": 3,
                 "png_backend": "test", "geometry": clean_geom}
        val = V.validate_all(outline, spec, None, rm_ok, rep, {"max_slides": 6}, None, None)
        ids = {c["id"]: c["ok"] for c in val["checks"]}
        for cid in ("render_no_text_overlap", "render_no_boundary_overflow", "render_keepout_clear",
                    "render_pages_nonblank", "render_page_count", "render_no_missing_glyphs", "render_min_font_ok"):
            assert ids.get(cid) is True, (cid, ids.get(cid))
        bad = dict(clean_geom, overlaps=[{"page": 1, "ratio": 0.4, "a": "x", "b": "y"}],
                   overflows=[{"page": 2, "text": "z"}], keepout_hits=[{"page": 1, "text": "t", "keepout": "Footer Bar"}],
                   blank_pages=[3], missing_glyphs=[{"page": 1, "text": "?"}],
                   small_font_lines=[{"page": 1, "pt": 6.0, "text": "tiny"}],
                   counts={"lines": 20, "overlaps": 1, "overflows": 1, "template_overflows": 0, "keepout_hits": 1,
                           "blank_pages": 1, "missing_glyphs": 1, "small_font_lines": 1, "template_lines_whitelisted": 0})
        rm_bad = dict(rm_ok, geometry=bad)
        val2 = V.validate_all(outline, spec, None, rm_bad, rep, {"max_slides": 6}, None, None)
        failed = set(val2["failed_ids"])
        for cid in ("render_no_text_overlap", "render_no_boundary_overflow", "render_keepout_clear",
                    "render_pages_nonblank", "render_no_missing_glyphs", "render_min_font_ok"):
            assert cid in failed, (cid, failed)
        assert val2["status"] == "partial"
        # page-count mismatch fails render_page_count
        rm_pages = dict(rm_ok, geometry=dict(clean_geom, pages=2))
        val3 = V.validate_all(outline, spec, None, rm_pages, rep, {"max_slides": 6}, None, None)
        assert "render_page_count" in val3["failed_ids"]
    finally:
        shutil.rmtree(d, ignore_errors=True)


# --------------------------------------------------------------------------
# P1: content-bearing notes / evidence semantic fields / native tables /
# agent content-pass loop (spec-check)
# --------------------------------------------------------------------------
def _p1_structure():
    return {
        "title": "Synthetic biochar field trial",
        "authors": ["A. Author"],
        "abstract": "Biochar may reduce cadmium in rice. We tested four rates.",
        "keywords": [], "references_present": False, "n_pages": 2, "n_chars": 900, "backend": "test",
        "sections": [
            {"heading": "1. Introduction", "level": 1, "page": 1,
             "text": "Cadmium is a heavy metal. However, the effect of biochar remains unclear. "
                     "We hypothesised that biochar would lower grain Cd."},
            {"heading": "2. Methods", "level": 1, "page": 1,
             "text": "The experiment used a randomised complete block design with four treatments and four replicates."},
            {"heading": "3. Results", "level": 1, "page": 2, "text": ""},
            {"heading": "3.1 Grain Cd concentration", "level": 2, "page": 2,
             "text": "Grain Cd decreased from 0.21 mg/kg in the control to 0.115 mg/kg at 20 t/ha (Fig. 1). "
                     "The reduction was 45% relative to the control."},
            {"heading": "3.2 Soil pH", "level": 2, "page": 2,
             "text": "Soil pH rose from 5.4 to 6.6 (Table 1)."},
            {"heading": "4. Conclusions", "level": 1, "page": 2,
             "text": "Biochar lowered grain Cd without reducing yield."},
        ],
        "captions": [
            {"kind": "figure", "label": "Fig. S1", "number": "S1", "page": 1, "bbox": None,
             "caption": "Fig. S1. Schematic of the field design (not to scale). It is a schematic and not experimental data."},
            {"kind": "figure", "label": "Fig. 1", "number": "1", "page": 2, "bbox": None,
             "caption": "Fig. 1. Grain Cd (mg/kg) in the first season. Bars are means of four replicates and error bars show SD."},
            {"kind": "table", "label": "Table 1", "number": "1", "page": 2, "bbox": None,
             "caption": "Table 1. Soil pH at harvest in the first season (mean, n = 4)."},
        ],
        "crops": [],
    }


def test_notes_content():
    st = _p1_structure()
    crops = [{"kind": c["kind"], "label": c["label"], "number": c["number"], "page": c["page"],
              "caption": c["caption"], "png": "figs/%s.png" % c["number"]} for c in st["captions"]]
    spec = S.draft_spec(st, crops, {"duration_minutes": 10, "max_slides": 12, "language": "en"},
                        "p1", paper_path="paper.pdf")
    fig = [s for s in spec["slides"] if s["role"] == "figure" and s.get("figure", {}).get("label") == "Fig. 1"][0]
    say = fig["notes"]["say"]
    assert say.startswith("Lead with the claim: Grain Cd decreased from 0.21 mg/kg"), say
    assert "0.21 mg/kg" in say and "0.115 mg/kg" in say and "20 t/ha" in say, say
    assert "State the caveat: Bars are means of four replicates and error bars show SD." in say, say
    assert fig["notes"]["qa"][0] == "What exactly does Fig. 1 plot? Grain Cd (mg/kg) in the first season", fig["notes"]["qa"]
    assert fig["notes"]["qa"][1] == "How solid is the comparison? Bars are means of four replicates and error bars show SD", fig["notes"]["qa"]
    tab = [s for s in spec["slides"] if s["role"] == "table"][0]
    tsay = tab["notes"]["say"]
    assert "Point to Table 1" in tsay and "5.4" in tsay and "6.6" in tsay, tsay
    assert "State the caveat: (mean, n = 4)." in tsay, tsay
    assert tab["notes"]["qa"][0] == "What exactly does Table 1 report? Soil pH at harvest in the first season", tab["notes"]["qa"]
    assert tab["notes"]["qa"][1] == "How solid is the comparison? (mean, n = 4)", tab["notes"]["qa"]
    sch = [s for s in spec["slides"] if s["role"] == "figure" and s.get("figure", {}).get("label") == "Fig. S1"][0]
    assert "use the schematic only to explain the design - it is not experimental data" in sch["notes"]["say"], sch["notes"]
    assert any(q.startswith("Is this experimental data?") for q in sch["notes"]["qa"]), sch["notes"]["qa"]
    for sl in spec["slides"]:
        n = sl.get("notes")
        if isinstance(n, dict) and n.get("say"):
            assert n["say"].strip() != (sl.get("title") or "").strip()
    # caption parts / key quantities helpers
    assert S.caption_parts("Table 1. Soil pH at harvest (mean, n = 4).") == ("Soil pH at harvest", "(mean, n = 4)")
    shown, stats = S.caption_parts("Fig. 2. Grain Cd (mg/kg, dry weight) in season one. Bars are means of four replicates.")
    assert shown == "Grain Cd (mg/kg, dry weight) in season one" and stats == "Bars are means of four replicates", (shown, stats)
    q = S.key_quantities(["Yield rose from 10 t/ha to 14 t/ha at 40% (p = 0.41), 5 and 10 kg/ha; 1000-grain weight"])
    assert q == ["10 t/ha", "14 t/ha", "40%", "0.41", "10 kg/ha"], q
    # Chinese notes
    specz = S.draft_spec(_zh_structure(), [], {"audience": "\u7814\u7a76\u751f\u7ec4\u4f1a", "duration_minutes": 6,
                                               "max_slides": 8, "language": "zh"},
                         "zh", paper_path="p.pdf", language="zh")
    zfig = [s for s in specz["slides"] if s["role"] == "figure"][0]
    zsay = zfig["notes"]["say"]
    assert zsay.startswith("\u672c\u9875\u7ed3\u8bba\uff1a") and "\u6307\u5411\u56fe1" in zsay, zsay
    assert any(q.startswith("\u56fe1 \u5177\u4f53\u5c55\u793a\u4e86\u4ec0\u4e48\uff1f") for q in zfig["notes"]["qa"]), zfig["notes"]["qa"]
    zn = S._notes_for("figure", "\u9ad8\u5242\u91cf\u751f\u7269\u70ad\u4f7f\u7c73\u7c92\u9549\u964d\u4f4e38%",
                      "\u56fe2. \u7c73\u7c92\u9549\u542b\u91cf\uff08mg/kg\uff09\u3002\u8bef\u5dee\u7ebf\u4e3a\u6807\u51c6\u5dee\u3002", lang="zh",
                      bullets=[{"text": "\u4f4e\u5242\u91cf\u5904\u7406\u7684\u964d\u5e45\u4e3a12%"}], label="\u56fe2")
    assert zn["say"] == ("\u672c\u9875\u7ed3\u8bba\uff1a\u9ad8\u5242\u91cf\u751f\u7269\u70ad\u4f7f\u7c73\u7c92\u9549\u964d\u4f4e38%\u3002"
                         "\u6307\u5411\u56fe2\uff0c\u7528\u5173\u952e\u6570\u5b57\u628a\u7ed3\u8bba\u8bb2\u5b9e\uff1a38%\u300112%\u3002"
                         "\u6ce8\u610f\u8bf4\u660e\uff1a\u8bef\u5dee\u7ebf\u4e3a\u6807\u51c6\u5dee\u3002"), zn["say"]
    assert zn["qa"][1] == "\u8fd9\u4e2a\u6bd4\u8f83\u53ef\u9760\u5417\uff1f\u8bef\u5dee\u7ebf\u4e3a\u6807\u51c6\u5dee", zn["qa"]
    zmot = [s for s in specz["slides"] if s.get("subtitle_role") == "motivation"][0]
    assert zmot["notes"]["say"].startswith("\u5148\u7528\u80cc\u666f\u94fa\u57ab\u95ee\u9898\uff1a\u9549\u662f\u4e00\u79cd\u91cd\u91d1\u5c5e\u6c61\u67d3\u7269\u3002"), zmot["notes"]["say"]


def test_evidence_semantic_fields():
    pages = ["1. Introduction\nCadmium is a heavy metal. However, the effect of biochar remains unclear.",
             "3. Results\nGrain Cd decreased from 0.21 mg/kg in the control to 0.115 mg/kg at 20 t/ha (Fig. 1). "
             "Soil pH rose from 5.4 to 6.6 (Table 1)."]
    spec = {"case_id": "ev", "slides": [
        {"id": "S01", "role": "table", "title": "Soil pH rose with biochar",
         "bullets": [{"text": "pH rose from 5.4 to 6.6", "level": 0}],
         "table_data": {"headers": ["Treatment", "pH"], "rows": [["Control", "5.4"], ["Biochar", "6.6"]]},
         "evidence": [
             {"type": "figure", "ref": "Fig. 1", "page": 2, "kind": "figure", "confidence": "high",
              "supports": "Soil pH rose with biochar", "caveat": "Bars are means of four replicates",
              "quote": "Grain Cd decreased from 0.21 mg/kg in the control to 0.115 mg/kg at 20 t/ha (Fig. 1)."},
             {"type": "section", "ref": "1. Introduction", "page": 1, "quote": "Cadmium is a heavy metal."},
             {"type": "section", "ref": "3. Results", "page": 2, "quote": "This sentence is not in the paper at all."},
         ]},
        {"id": "S02", "role": "table", "title": "Invented table value",
         "table_data": {"headers": ["Treatment", "pH"], "rows": [["Control", "9.9"]]},
         "evidence": [{"type": "section", "ref": "3. Results", "page": 2, "quote": "Grain Cd decreased from 0.21 mg/kg"}]},
    ]}
    em = EV.build_evidence_map(spec, {"captions": [{"label": "Fig. 1", "number": "1", "page": 2, "caption": "Fig. 1. x"}],
                                      "sections": [{"heading": "1. Introduction"}, {"heading": "3. Results"}]}, pages)
    e = em["slides"][0]["evidence"]
    assert e[0]["kind"] == "figure" and e[0]["confidence"] == "high" and e[0]["supports"] == "Soil pH rose with biochar", e[0]
    assert e[0]["caveat"] == "Bars are means of four replicates"
    assert e[1]["kind"] == "text" and e[1]["confidence"] == "high", e[1]
    assert e[2]["confidence"] == "low" and not e[2]["verified"], e[2]
    assert "9.9" in [x["value"] for x in em["slides"][1]["unverified_numbers"]], em["slides"][1]["unverified_numbers"]
    assert "5.4" in [x["value"] for x in em["slides"][0]["numbers_on_slide"]], em["slides"][0]["numbers_on_slide"]
    md = EV.evidence_map_markdown(em, spec)
    assert "confidence=high" in md and "supports: Soil pH rose with biochar" in md and "caveat: Bars are means" in md
    assert "9.9" in EV.slide_text(spec["slides"][1])          # table cells feed the number check
    chk = EV.check_spec_content(spec, pages)
    assert len(chk["unverified_quotes"]) == 1 and chk["quotes"]["quotes"] == 4, chk
    assert [(x["slide"], x["value"]) for x in chk["unverified_numbers"]] == [(2, "9.9")], chk["unverified_numbers"]


def test_validate_spec_warnings():
    spec = {"max_slides": 5, "slides": [
        {"role": "title", "title": "Paper", "notes": {"say": "Open the talk.", "qa": []},
         "evidence": [{"type": "section", "ref": "Title", "page": 1, "quote": "Paper"}]},
        {"role": "bullets", "title": "Biochar raised soil pH",
         "bullets": [{"text": "pH rose from 5.4 to 6.6", "level": 0}],
         "notes": {"say": "Biochar raised soil pH", "qa": []},
         "evidence": [{"type": "section", "ref": "3. Results", "page": 2, "quote": "x"}]},
        {"role": "table", "title": "Soil pH by treatment", "bullets": [],
         "table_data": {"headers": ["Treatment", "pH"], "rows": [["Control", "5.4"], ["Biochar", "6.6"]]},
         "notes": {"say": "", "qa": []},
         "evidence": [{"type": "table", "ref": "Table 1", "page": 2, "quote": ""}]},
        {"role": "table", "title": "Broken table grid", "bullets": [],
         "table_data": {"headers": ["A", "B", "C"], "rows": [["1", "2"]]},
         "notes": {"say": "Explain the broken grid.", "qa": []},
         "evidence": [{"type": "table", "ref": "Table 2", "page": 2, "quote": ""}]},
    ]}
    v = S.validate_spec(spec)
    assert v["ok"], v["errors"]
    w = " | ".join(v["warnings"])
    assert "slide 2 notes.say repeats the slide title verbatim" in w, v["warnings"]
    assert "slide 3 notes have no 'say' text" in w, v["warnings"]
    assert "slide 4 table_data is not a rectangular headers/rows grid" in w, v["warnings"]
    assert "slide 3 is a table slide without a figure image" not in w, v["warnings"]  # native table, not a missing image


def test_native_table_build():
    spec = {
        "schema_version": "p2s-slide-spec/v1", "case_id": "tbl", "language": "en", "deck_title": "T",
        "max_slides": 4, "slides": [
            {"id": "S01", "role": "title", "title": "A synthetic paper title", "subtitle": [{"text": "A. Author", "size": 20}],
             "bullets": [], "notes": {"say": "Open the talk and name the paper.", "transition": "Next.", "qa": []},
             "evidence": [{"type": "section", "ref": "Title", "page": 1, "quote": "A synthetic paper title"}]},
            {"id": "S02", "role": "table", "title": "Biochar raised soil pH in a dose-dependent manner",
             "bullets": [{"text": "pH rose from 5.4 in the control to 6.6 at 20 t/ha", "level": 0}],
             "table": {"label": "Table 1", "png": None, "caption": "Table 1. Soil pH at harvest (mean, n = 4).",
                       "page": 2, "credit": "Table 1, p. 2"},
             "table_data": {"headers": ["Treatment", "pH", "CaCl2-Cd (mg/kg)", "Organic C (g/kg)"],
                            "rows": [["Control", "5.4", "0.140", "18.2"], ["Biochar 5 t/ha", "5.8", "0.118", "20.1"],
                                     ["Biochar 20 t/ha", "6.6", "0.073", "25.9"]]},
             "caption_on_slide": True,
             "notes": {"say": "Point to Table 1 and quote the decisive pH values 5.4 and 6.6.", "transition": "", "qa": []},
             "evidence": [{"type": "table", "ref": "Table 1", "page": 2, "quote": "Table 1. Soil pH at harvest (mean, n = 4)."}]},
        ]}
    d = _tmp()
    try:
        out = os.path.join(d, "deck.pptx")
        rep = B.build_deck(spec, out)
        assert not rep["errors"], rep["errors"]
        tp = rep["slides"][1].get("table_placement") or {}
        assert tp.get("mode") == "native_table" and tp.get("rows") == 4 and tp.get("cols") == 4, tp
        assert tp.get("font_pt", 0) >= B.TABLE_MIN_FONT_PT, tp
        outline = V.deck_outline(out)
        s2 = outline["slides"][1]
        assert s2["n_tables"] == 1 and s2["n_pictures"] == 0, (s2["n_tables"], s2["n_pictures"])
        assert any("Treatment | pH | CaCl2-Cd (mg/kg)" in t for t in s2["texts"]), s2["texts"]
        val = V.validate_all(outline, spec, None, None, rep, {"max_slides": 4}, None, None)
        assert val["n_failed"] == 0, [c for c in val["checks"] if c["ok"] is False]
        pkg = E.Pptx.open(out)
        tbl = pkg.tree(pkg.slide_parts()[1]).find(".//" + E.A("tbl"))
        assert tbl is not None and len(tbl.findall(E.A("tr"))) == 4
        assert tbl.find(".//" + E.A("tableStyleId")) is not None
        try:
            from pptx import Presentation
            prs = Presentation(out)
            assert any(getattr(sh, "has_table", False) for sh in prs.slides[1].shapes)
        except ImportError:
            pass
        # invalid table_data (rows off the grid) -> falls back to the cropped image when a PNG exists
        png = os.path.join(d, "t.png")
        _make_png(png, 80, 60)
        spec2 = json.loads(json.dumps(spec))
        spec2["slides"][1]["table_data"] = {"headers": ["A", "B"], "rows": [["1"]]}
        spec2["slides"][1]["table"]["png"] = png
        out2 = os.path.join(d, "deck2.pptx")
        rep2 = B.build_deck(spec2, out2)
        assert rep2["slides"][1].get("figure_placement", {}).get("mode") != "native_table", rep2["slides"][1]
        assert V.deck_outline(out2)["slides"][1]["n_pictures"] == 1
        # CJK table cells get an <a:ea> typeface like every other CJK run
        spec3 = json.loads(json.dumps(spec))
        spec3["language"] = "zh"
        spec3["slides"][1]["table_data"] = {"headers": ["\u5904\u7406", "pH"],
                                            "rows": [["\u5bf9\u7167", "5.4"], ["\u751f\u7269\u70ad", "6.6"]]}
        out3 = os.path.join(d, "deck3.pptx")
        B.build_deck(spec3, out3)
        cjk = V.deck_outline(out3)["cjk"]
        assert cjk["cjk_runs"] == 3 and cjk["cjk_runs_with_ea"] == 3, cjk
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_spec_check_cli():
    d = _tmp()
    try:
        work = os.path.join(d, "work")
        os.makedirs(work)
        open(os.path.join(work, "paper_text.txt"), "w", encoding="utf-8").write(
            "1. Introduction\nCadmium is a heavy metal.\n\n\f\n\n3. Results\nYield rose from 10 t/ha to 14 t/ha at the highest dose.")
        spec = {"max_slides": 4, "slides": [
            {"id": "S01", "role": "bullets", "title": "Yield rose from 10 t/ha to 14 t/ha",
             "bullets": [{"text": "Yield rose from 10 t/ha to 14 t/ha", "level": 0}],
             "notes": {"say": "Point out that the yield rose with the dose.", "qa": []},
             "evidence": [{"type": "section", "ref": "3. Results", "page": 2,
                           "quote": "Yield rose from 10 t/ha to 14 t/ha at the highest dose."}]}]}
        sp = os.path.join(work, "slide_spec.json")
        json.dump(spec, open(sp, "w", encoding="utf-8"))
        cmd = [sys.executable, os.path.join(HERE, "p2s.py"), "spec-check", "--workdir", work]
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        rep = json.loads(r.stdout)
        assert r.returncode == 0 and rep["ok"] and rep["content_checked"], (r.returncode, r.stdout[-400:], r.stderr[-300:])
        assert rep["quotes"]["verified"] == 1 and not rep["unverified_numbers"], rep
        # invented number + quote that is not in the paper -> exit 1 with both flagged
        spec["slides"][0]["bullets"].append({"text": "Yield reached 99 t/ha", "level": 0})
        spec["slides"][0]["evidence"].append({"type": "section", "ref": "3. Results", "page": 2,
                                              "quote": "Yield tripled in every trial."})
        json.dump(spec, open(sp, "w", encoding="utf-8"))
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        rep = json.loads(r.stdout)
        assert r.returncode == 1 and not rep["ok"]
        assert [q["quote"] for q in rep["unverified_quotes"]] == ["Yield tripled in every trial."], rep["unverified_quotes"]
        assert [n["value"] for n in rep["unverified_numbers"]] == ["99"], rep["unverified_numbers"]
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_table_grid_detection():
    try:
        import reportlab  # noqa: F401
    except Exception:
        raise SkipTest("reportlab not installed")
    import p2s_pdf as PDF
    if PDF._fitz_module() is None:
        raise SkipTest("PyMuPDF not installed")
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    d = _tmp()
    try:
        pdf = os.path.join(d, "t.pdf")
        body = ParagraphStyle("b", fontName="Times-Roman", fontSize=10.5, leading=14)
        cap = ParagraphStyle("c", fontName="Times-Roman", fontSize=9.2, leading=12)
        data = [["Treatment", "pH", "CaCl2-Cd (mg/kg)"], ["Control", "5.4", "0.140"], ["Biochar 20 t/ha", "6.6", "0.073"]]
        t = Table(data, colWidths=[110, 60, 110])
        t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
        st = [Paragraph("A synthetic paper on biochar", ParagraphStyle("t", fontName="Helvetica-Bold", fontSize=16)),
              Paragraph("3. Results", ParagraphStyle("h", fontName="Helvetica-Bold", fontSize=13)),
              Paragraph("Soil pH rose from 5.4 in the control to 6.6 at 20 t/ha and CaCl2-Cd fell from 0.140 to 0.073 mg/kg.", body),
              Paragraph("Table 1. Soil pH and CaCl2-extractable Cd at harvest (mean, n = 3).", cap),
              Spacer(1, 6), t]
        SimpleDocTemplate(pdf, pagesize=A4, leftMargin=56, rightMargin=56, topMargin=56, bottomMargin=56).build(st)
        doc = PDF.extract_document(pdf)
        structure = PDF.analyze_paper(doc)
        crops = PDF.crop_figures(doc, structure, pdf, os.path.join(d, "figs"), dpi=90)
        grids = PDF.extract_table_grids(pdf, structure, crops)
        assert "Table 1" in grids, grids
        g = grids["Table 1"]
        assert g["headers"] == ["Treatment", "pH", "CaCl2-Cd (mg/kg)"], g["headers"]
        assert g["rows"] == [["Control", "5.4", "0.140"], ["Biochar 20 t/ha", "6.6", "0.073"]], g["rows"]
        assert g["source"] == "pymupdf-find_tables"
        # numbers not in the paper reject the grid; degenerate shapes are rejected
        assert PDF.normalize_table_rows([["A", "B"], ["1", "99.9"]], {"1"}) is None
        assert PDF.normalize_table_rows([["A", "B"], ["1", "2"]], {"1", "2"})["rows"] == [["1", "2"]]
        assert PDF.normalize_table_rows([["only one row"]]) is None
        assert PDF.normalize_table_rows([["A", ""], ["1", ""]]) is None
    finally:
        shutil.rmtree(d, ignore_errors=True)


def test_render_helpers():
    assert R.find_soffice() is None or isinstance(R.find_soffice(), str)
    assert R.find_powerpoint() is None or isinstance(R.find_powerpoint(), str)
    pngs, backend = R.pdf_pages_to_pngs("/nonexistent/file.pdf", _tmp(), prefix="x", dpi=50)
    assert pngs == [] and backend == "none"


def test_render_if_available(enable_render=False):
    if not enable_render:
        raise SkipTest("use --render to exercise the office renderer")
    d = _tmp()
    try:
        spec = _mini_spec()
        out = os.path.join(d, "deck.pptx")
        B.build_deck(spec, out)
        m = R.render_deck(out, d, dpi=60)
        if not m["ok"]:
            raise SkipTest("no office renderer available: %s" % (m.get("errors") or [])[:1])
        assert m["pages"] == 3 and len(m["previews"]) == 3
        assert os.path.exists(os.path.join(d, m["pdf"]))
        assert m["previews_count"] == 3 and m["deck_sha256"] and m["pdf_sha256"]
        assert m["deck_sha256"] == hashlib.sha256(open(out, "rb").read()).hexdigest()
    finally:
        shutil.rmtree(d, ignore_errors=True)


def main():
    enable_render = "--render" in sys.argv
    check("pptx engine: default template + placeholders + notes + picture + table", test_default_template_and_engine)
    check("pptx engine: clone / remove slides", test_clone_remove_slide)
    check("pptx engine: byte-deterministic rebuild", test_deterministic_output)
    check("spec: sentence split + shorten", test_sentence_split_and_shorten)
    check("spec: constraints from case.json / task.md (zh+en)", test_constraints)
    check("spec: validation catches over-limit and missing figures", test_spec_validation)
    check("evidence: quote match (exact/normalized/missing) + invented number", test_evidence_verification)
    check("contract: 4 shapes + materialize + result mirroring", test_contract_shapes)
    check("validate: checks + self-check markdown", test_validation_and_crosscheck)
    check("validate: python-pptx independent readback", test_python_pptx_readback)
    check("e2e: synthetic PDF case (reportlab) -> deck, evidence, contract", test_end_to_end_synthetic)
    check("e2e: missing PDF -> honest blocked result.json", test_blocked_when_no_pdf)
    check("e2e: markdown fallback input (no PDF) -> partial deck", test_markdown_input_fallback)
    check("e2e: corrupt PDF -> honest blocked result.json", test_blocked_on_corrupt_pdf)
    check("spec: Chinese paper draft + exact slide count", test_chinese_draft_and_exact_slides)
    check("spec: title hygiene (connectives, ellipsis, length, zh punctuation)", test_title_hygiene)
    check("contract: bare required_fields / boolean flags + null mirroring", test_contract_bare_field_shapes)
    check("build: CJK runs get <a:ea> typeface + zh-CN lang; validator fails when stripped", test_ea_font_injection)
    check("pptx engine: master/layout decorative keep-out zones", test_decorative_keepouts)
    check("pdfqa: overlap / overflow / keep-out / blank / glyph / min-font logic", test_pdf_geometry_audit)
    check("pdfqa: poppler-notation bbox XML parser", test_poppler_bbox_parser)
    check("pdfqa: real PDF audit with PyMuPDF (optional)", test_pdf_geometry_reportlab)
    check("validate: rendered-PDF geometry checks pass / fail as expected", test_geometry_validation_checks)
    check("spec: content-bearing notes (claim + numbers + caption caveat, en/zh)", test_notes_content)
    check("evidence: semantic fields (kind/confidence/supports/caveat) + table cells in number check", test_evidence_semantic_fields)
    check("spec: warnings for notes / table_data (validate_spec)", test_validate_spec_warnings)
    check("build: native editable table (a:tbl) from table_data + fallback + CJK", test_native_table_build)
    check("cli: spec-check fast content lint (quotes + numbers)", test_spec_check_cli)
    check("pdf: table grid detection via PyMuPDF find_tables (optional)", test_table_grid_detection)
    check("render: backend detection helpers", test_render_helpers)
    check("render: office renderer end-to-end (optional)", lambda: test_render_if_available(enable_render))

    n_pass = sum(1 for _, s, _ in RESULTS if s == "PASS")
    n_fail = sum(1 for _, s, _ in RESULTS if s == "FAIL")
    n_skip = sum(1 for _, s, _ in RESULTS if s == "SKIP")
    print("\n%d passed, %d failed, %d skipped" % (n_pass, n_fail, n_skip))
    sys.exit(1 if n_fail else 0)


if __name__ == "__main__":
    main()
