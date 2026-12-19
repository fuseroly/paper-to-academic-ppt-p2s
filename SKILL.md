---
name: paper-to-academic-ppt
description: Turn a research paper PDF (optionally with an organizer template .pptx and a starting deck .pptx) into an editable academic presentation - a real .pptx built inside the template, rendered PDF/PNG previews, a page-level evidence map whose quotes and numbers are verified against the paper text, speaker notes that do not repeat the slides, a slide outline, a validation report and a result.json that mirrors the case output_contract. Use when asked to make slides / a talk / a journal-club or seminar deck from a paper, adapt a draft deck to a paper, or when the input is a case.json + task.md + materials directory with audience / duration / slide-count / language constraints.
---

# Paper to academic PPT (paper-to-academic-ppt)

Convert one research paper into a presentation that (a) follows the paper's own
argument rather than the paragraph order, (b) puts every slide claim on a
locatable piece of evidence in the paper, (c) lives inside the given template /
starting deck instead of overwriting it, (d) ships speaker notes that add
transitions and Q&A backup rather than repeating the slide text, and (e) comes
with honest render, validation, uncertainty and change records.

Everything is deterministic and works with the Python standard library only.
Optional accelerators (PyMuPDF / pypdfium2 / poppler / python-pptx /
LibreOffice / PowerPoint) are detected at run time and only improve extraction
or rendering quality.

## When to use

Trigger this skill when the user asks for any of the following:

* "make a PPT / slides / talk / seminar or journal-club deck from this paper"
  (Chinese: "把这篇论文做成学术 PPT / 汇报幻灯片 / 组会讲稿");
* a working directory containing `case.json` + `task.md` + `materials/`
  (paper PDF, template `.pptx`, optional starting deck `.pptx`);
* "adapt this draft deck to the paper", "fit the slides into this template",
  "add speaker notes and evidence per slide";
* auditing an existing paper deck: evidence map, quote / number traceability,
  text overflow, placeholder clean-up, template preservation.

Do not use it for writing the paper itself, for making new scientific figures,
or for free-form slide design that ignores a supplied template.

## Quick start

```bash
# one command, default evaluator paths (/input -> /app/output, work in /app/work)
python3 /skills/weekly-skill/scripts/p2s.py run \
    --input /input --output /app/output --workdir /app/work
```

Useful variants:

```bash
p2s.py recon   --input DIR                 # what was detected (paper / template / starting deck / constraints)
p2s.py draft   --input DIR --workdir WORK  # write WORK/slide_spec.json for inspection or hand editing
p2s.py run     --input DIR --output OUT --workdir WORK --spec WORK/slide_spec.json   # rebuild with an edited spec
p2s.py run     --input DIR --output OUT --workdir WORK --no-render                    # skip office rendering (fast, partial)
p2s.py check   --output OUT --workdir WORK # re-run validation only (rewrites validation_report.json / self_check.md)
p2s.py summary --output OUT                # print the key fields of result.json
```

Explicit overrides when the automatic detection is wrong:
`--template path.pptx`, `--starting-deck path.pptx`, `--max-slides N`,
`--language zh|en`, `--dpi 150`.

## Inputs

| Input | Required | Meaning |
|---|---|---|
| `/input/case.json` | recommended | case id, audience, duration, slide limit, language, material paths and `output_contract` (any of the shapes handled by `p2s_contract.py`: dict of specs, list, JSON-schema-like, plain mapping). |
| `/input/task.md` | recommended | work order; constraints such as audience / duration / slide limit / language are parsed from it (Chinese or English). Explicit `case.json` values win. |
| paper PDF | yes (or a `.md/.txt/.tex` paper) | The actual paper; discovered by `case.json` reference or file-name score. |
| template `.pptx/.potx` | optional | Real master / layouts / theme / footers. If absent, an embedded 16:9 default template (7 layouts) is used. |
| starting deck `.pptx` | optional | Draft slides to adapt in place: existing slides are rewritten in order, design shapes outside placeholders are kept, extra trailing slides are removed. |
| other materials | optional | Listed in `source_manifest.json`; never assumed. |

The paper is the single source of truth. Nothing on a slide is invented: every
bullet comes from a sentence of the paper, every number must occur in the paper
text, every quote is verified against the extracted text.

## Pipeline (what `run` does)

1. **recon** - walk the input directory, read `case.json` / `task.md`, resolve
   material references, classify paper / template / starting deck, derive
   constraints (audience, duration, max / exact / min slides, language) and
   record where each constraint came from.
2. **analyze** - extract the PDF page by page (PyMuPDF -> poppler `pdftotext
   -bbox-layout` -> pypdfium2 -> xpdf `pdftotext -layout` -> pypdf), detect
   title, authors, abstract, numbered headings, figure/table captions; crop
   each figure/table region to `work/figures/*.png` using the caption
   position (captions are excluded from the crop). Encrypted or corrupt PDFs
   raise a clean error -> honest `blocked` result.
3. **draft** - build `work/slide_spec.json`: title, outline, motivation,
   methods, results in document order (one claim per figure/table/section,
   caption used only when no unused citing sentence exists), discussion,
   limitations, conclusion; the slide budget follows `max_slides` /
   `exact_slides`. Drafted headlines are normalised: no leading connectives
   ("However,", "此外，"), no trailing ellipsis or sentence punctuation, at
   most 95 characters, no duplicated titles. Each slide carries its evidence
   entries (type, ref, page, quote) and structured notes (`say`, `transition`,
   `qa`).
4. **build** - fill the template: pick the best layout by role and placeholder
   classes, fill title / subtitle / bullets / picture / caption, shrink text
   only when it would overflow (down to 12 pt, recorded), remove unused
   placeholders, adapt starting-deck slides in place, write speaker notes
   through a notes master with its own theme copy. Runs that contain CJK
   characters get `lang="zh-CN"` and an explicit `<a:ea typeface="..."/>`
   (theme EA font -> installed Microsoft YaHei / SimSun / Noto Sans CJK SC /
   ... -> warning), also on untouched starting-deck runs.
5. **render** - export `deck.pdf` and `previews/slide-NN.png` through
   PowerPoint COM (Windows), LibreOffice `soffice --headless`, or by
   rasterising an existing PDF; record deck/PDF sha256. When a PDF exists it
   is audited for geometry (`render_manifest.json["geometry"]`): text
   overlapping text from another text block, text beyond the page edges,
   slide text colliding with master/layout decorative shapes (keep-out zones),
   blank pages, replacement glyphs, and the smallest rendered font size.
   Text the template draws itself (footer) is whitelisted. If no renderer
   exists the run stays honest: status `partial`, render checks failed,
   reason recorded in `uncertainties.json` / `result.json`.
6. **evidence** - verify every quote (exact / normalized / fuzzy / missing) and
   every number on the slides (must occur in the paper text; the title-slide
   meta line is excluded) -> `evidence_map.json` + `evidence_map.md`.
7. **validate** - deterministic checks (deck readable, slide count vs spec
   and limit, titles, notes presence and notes-not-slide-copy, CJK `<a:ea>`
   fonts, placeholder prompts, empty placeholders, figures embedded, overflow
   estimate, evidence, numbers, render PDF + previews + rendered-PDF geometry
   (overlap / boundary / keep-out / blank page / page count / missing glyphs /
   min font 8 pt), template preserved, starting deck adapted, fonts available,
   python-pptx independent readback, output contract, deliverable files) ->
   `validation_report.json` + `self_check.md`.
8. **contract + result** - mirror every `output_contract` item to the exact
   file name and field it asks for, write `result.json` with `case_id`,
   `status`, `summary`, `sources`, `uncertainties`, `change_log`, verifiable
   top-level `rendering` (`renderer`, `pages`, `previews`, `deck_sha256`,
   `pdf_sha256`, geometry counts), `notes`, `changes`, `provenance`, all
   contract fields and artifact paths (contract fields with the same name win).

## Outputs (in `--output`, default `/app/output`)

| File | Content |
|---|---|
| `deck.pptx` | editable presentation built from the template / starting deck |
| `deck.pdf`, `previews/slide-NN.png` | rendered previews for inspection (when a renderer is available) |
| `evidence_map.json` / `evidence_map.md` | per-slide claim -> paper locator (figure/table/section/page), quote, verification match |
| `slide_outline.json` | per-slide briefs: role, claim type, title, bullets, source refs, notes summary |
| `speaker_notes.md` / `speaker_notes.json` | SAY / TRANSITION / IF ASKED / SOURCE per slide |
| `validation_report.json` / `self_check.md` | the checks with PASS/FAIL/SKIP and details |
| `result.json` | `case_id`, `status` (complete / partial / blocked), `summary`, `sources`, `uncertainties`, `change_log`, `rendering` (hashes + geometry), `notes`, `changes`, `provenance`, contract fields, artifacts |
| `render_manifest.json`, `build_report.json`, `contract_check.json`, `uncertainties.json`, `change_log.jsonl`, `source_manifest.json` | renderer + hashes + rendered-PDF geometry audit, per-slide build record (incl. CJK EA font), contract mirroring, honest limits, change log, sha256 of inputs |

Working files in `--workdir` (default `/app/work`): `paper_text.json/.txt`,
`paper_structure.json`, `figures/`, `slide_spec.json`.

## Refining the result

The deterministic draft is intentionally a first draft that is already valid,
verifiable and inside the template. To improve it, edit
`<workdir>/slide_spec.json` (schema in `references/slide_spec_schema.md`) and
re-run with `--spec`:

* change a `title` into a claim-style headline (say what the slide shows); keep
  it under ~95 characters as a complete phrase - no leading "However," / "此外，"
  and no trailing "..." (drafted titles are already normalised this way);
* merge / drop bullets, keep at most 4-5 per slide; move details to notes;
* reorder slides by changing the `slides` list order;
* add `{"role": "figure", "figure": {"png": ..., "label": "Fig. 2", "caption": ...}}`
  to attach another cropped figure, or delete a figure to get a text slide;
* keep the `evidence` quote pointing at a real sentence of the paper - the
  evidence check will tell you if a quote or a number cannot be found.

After editing, `p2s.py run ... --spec <file>` re-runs build, render, evidence,
validation and contract in one pass. Spec problems (more slides than
`max_slides`, wrong exact count, missing figure PNG) are reported in
`self_check.md` / `validation_report.json` / `uncertainties.json` and the run
ends `partial` instead of `complete`.

## Full-source, honesty and uncertainty rules

* Every evidence entry records whether its quote was found in the extracted
  paper text (`verified`, `match`, `matched_page`). Unverified quotes and
  numbers that do not occur in the paper are listed in `uncertainties.json`
  (kinds `quote_not_found`, `number_not_in_paper`) and fail validation checks
  `evidence_quotes_verified` / `numbers_traceable_to_paper`.
* Missing figures (no crop, no renderer, text-only input) are reported as
  `figure_unavailable`; the slide keeps the caption text and a warning instead
  of a fake image.
* No renderer -> status `partial`, never silently `complete`.
* No paper / unreadable or encrypted PDF -> status `blocked` with a written
  `result.json` (`status_reasons`, `uncertainties`, `change_log`).
* Derived constraints (e.g. `max_slides` derived from duration) are recorded
  with their source in `slide_spec.json["constraints"]["sources"]` and in
  `uncertainties.json` when a default was needed.
* `change_log.jsonl` lists every step actually executed.

## Failure modes and handling

| Situation | What the skill does |
|---|---|
| no paper / only unrelated files | `blocked` result.json with reason |
| encrypted or corrupt PDF | `blocked` result.json with reason (never fabricates text) |
| scanned PDF (no text layer) | extraction warning, text-less structure -> review `self_check.md`, status partial/blocked as appropriate |
| paper is markdown / plain text | text fallback structure, no figure crops, `figure_unavailable` recorded |
| template has no suitable placeholder | falls back to textboxes inside content margins; warning in `build_report.json` |
| template lacks picture layout | two-column bullets/picture layout, else textbox picture + caption below |
| starting deck has more slides than spec | extra trailing slides removed; design shapes on kept slides preserved |
| text too long for its box | shrink to 12 pt minimum, then overflow flagged in validation |
| rendered PDF has overlapping text, text off-page, text over a master footer bar, a blank page, a missing glyph or text below 8 pt | the matching `render_*` check fails -> `partial`; page and snippet go to `uncertainties.json` |
| template footer itself sits on the page edge / in a keep-out band | recognised through the master/layout text and whitelisted, not a failure |
| CJK text and no CJK font installed | theme EA font -> installed CJK font (`Microsoft YaHei`, `SimSun`, `Noto Sans CJK SC`, ...) -> theme font kept with a `build_report` warning |
| no office renderer | `partial`, render checks failed, `render_manifest.json` explains |
| no PDF geometry backend (no PyMuPDF / poppler `-bbox-layout`) | geometry checks are omitted; render checks still apply |
| python-pptx not installed | cross-check skipped (not failed) |
| `output_contract` missing | canonical outputs are still written, `contract.present=false` |

## Validation checklist (what `self_check.md` contains)

`deck_readable`, `slide_count_matches_spec`, `slide_count_within_limit`,
`slide_count_exact`, `every_slide_has_title`, `speaker_notes_present`,
`notes_not_slide_copy`, `ea_font_present`, `no_placeholder_prompts`,
`no_empty_placeholders`, `figures_embedded`, `no_text_overflow_estimate`,
`evidence_quotes_verified`, `numbers_traceable_to_paper`, `render_pdf`,
`render_previews`, `render_no_text_overlap`, `render_no_boundary_overflow`,
`render_keepout_clear`, `render_pages_nonblank`, `render_page_count`,
`render_no_missing_glyphs`, `render_min_font_ok`, `template_preserved`,
`starting_deck_adapted`, `fonts_available`, `python_pptx_crosscheck`,
`output_contract`, `deliverable_files`. `status` is `complete` only when no
check failed; otherwise `partial` (skipped checks do not fail).

## Requirements and compatibility

* Python 3.8+ standard library for the whole pipeline (zipfile + ElementTree
  OOXML engine, no lxml, no PyYAML).
* Optional: `pymupdf` or `pypdfium2` or poppler-utils (`pdftotext -bbox-layout`)
  for best layout-aware extraction; `PIL`/`python-pptx` for cross-check;
  LibreOffice or PowerPoint for PDF/PNG rendering. The skill works without any
  of them (degraded, and says so).
* Fonts: the template's theme fonts are kept; `fonts_available` reports whether
  they are installed on the current machine. CJK runs use the theme EA font
  when present, otherwise an installed CJK font is written as `<a:ea>`.
* Rendered-PDF geometry audit needs PyMuPDF or poppler `pdftotext -bbox-layout`
  (font sizes only with PyMuPDF); without either the geometry checks are
  skipped honestly.

## Files

```
SKILL.md                    this file
README.md                   install, requirements, test, scope and limitations
SUBMISSION.md               task / work / effect statement for the challenge
references/workflow.md      stage-by-stage behaviour and the refinement loop
references/case_interface.md  input discovery, case.json fields, constraints, output_contract, result.json
references/slide_spec_schema.md  editable slide_spec.json schema and refinement tips
references/evidence_schema.md    evidence map, quote/number verification, uncertainties, change log
references/template_rules.md     layout scoring, placeholders, fitting, notes, starting-deck adaptation
examples/minimal_example.md runnable text-only example with illustrative output
examples/minimal/input/     its input files (synthetic, plain text)
scripts/p2s.py              CLI entry point (recon, draft, run, build, render, check, summary)
scripts/p2s_pptx.py         dependency-free OOXML PPTX engine (template / deck editing)
scripts/p2s_pdf.py          PDF extraction, section / caption analysis, figure crops
scripts/p2s_spec.py         constraint parsing, deterministic slide-spec drafting
scripts/p2s_build.py        text fitting, layout scoring, slide filling, deck build
scripts/p2s_render.py       PDF/PNG rendering via PowerPoint COM / LibreOffice / PDF rasterisers
scripts/p2s_pdfqa.py        rendered-PDF geometry audit (overlap, boundary, keep-out, blank, glyphs, font size)
scripts/p2s_evidence.py     quote and number verification, evidence map
scripts/p2s_validate.py     checks (incl. rendered-PDF geometry), python-pptx cross-check, self-check markdown
scripts/p2s_contract.py     output_contract parsing (incl. bare field lists/flags), file mirroring, result.json assembly
scripts/selftest.py         regression suite (24 tests + optional renderer test)
```
