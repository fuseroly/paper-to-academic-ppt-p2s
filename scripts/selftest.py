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
    check("render: backend detection helpers", test_render_helpers)
    check("render: office renderer end-to-end (optional)", lambda: test_render_if_available(enable_render))

    n_pass = sum(1 for _, s, _ in RESULTS if s == "PASS")
    n_fail = sum(1 for _, s, _ in RESULTS if s == "FAIL")
    n_skip = sum(1 for _, s, _ in RESULTS if s == "SKIP")
    print("\n%d passed, %d failed, %d skipped" % (n_pass, n_fail, n_skip))
    sys.exit(1 if n_fail else 0)


if __name__ == "__main__":
    main()
