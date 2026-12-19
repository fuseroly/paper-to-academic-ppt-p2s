---
name: paper-to-academic-ppt
description: Turn a research paper PDF (optionally with an organizer template .pptx and a starting deck .pptx) into an editable academic presentation - a real .pptx built inside the template with native editable tables, rendered PDF/PNG previews, a page-level evidence map whose quotes and numbers are verified against the paper text, content-bearing speaker notes (claim, key numbers, caption caveat, Q&A backup), a slide outline, a validation report and a result.json that mirrors the case output_contract. The deterministic draft is a valid floor; an optional agent content pass edits slide_spec.json (claim titles, bullets, notes, table_data, evidence) and lints it in seconds with spec-check before a deterministic rebuild. Use when asked to make slides / a talk / a journal-club or seminar deck from a paper, adapt a draft deck to a paper, or when the input is a case.json + task.md + materials directory with audience / duration / slide-count / language constraints.
---

# Paper to academic PPT (paper-to-academic-ppt)

Convert one research paper into a presentation that (a) follows the paper's own
argument rather than the paragraph order, (b) puts every slide claim on a
locatable piece of evidence in the paper, (c) lives inside the given template /
starting deck instead of overwriting it, (d) ships speaker notes that carry
the claim, its key numbers and the caption's caveat instead of repeating the
slide text, and (e) comes with honest render, validation, uncertainty and
change records.

Two layers work together:

* **Deterministic engine** (scripts, Python standard library only) - extracts
  the paper, drafts a valid slide spec, fills the template, renders, verifies
  every quote and number, validates and mirrors the output contract. One
  command (`run`) always produces a complete, traceable deck. Exactly the
  same inputs give byte-identical output.
* **Agent content pass** (optional, usually where the quality is won) - read
  `work/slide_spec.json`, rewrite titles into claims, tighten bullets,
  rewrite speaker notes, add `table_data` for small numeric tables, attach
  `supports` / `confidence` / `caveat` to evidence; lint in seconds with
  `spec-check`, then rebuild with `run --spec`. The engine re-checks every
  edited quote and number against the paper and re-fits the layout. Rules:
  `references/authoring_rules.md`.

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
p2s.py recon      --input DIR                 # what was detected (paper / template / starting deck / constraints)
p2s.py draft      --input DIR --workdir WORK  # write WORK/slide_spec.json for inspection or hand editing
p2s.py spec-check --workdir WORK              # fast lint of the spec: structure + quotes + numbers (exit 0 = clean)
p2s.py run        --input DIR --output OUT --workdir WORK --spec WORK/slide_spec.json   # rebuild with an edited spec
p2s.py run        --input DIR --output OUT --workdir WORK --no-render                    # skip office rendering (fast, partial)
p2s.py check      --output OUT --workdir WORK # re-run validation only (rewrites validation_report.json / self_check.md)
p2s.py summary    --output OUT                # print the key fields of result.json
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
   position (captions are excluded from the crop). When PyMuPDF is available,
   ruled tables are also read as a cell grid (`page.find_tables()`); a grid is
   kept only if its numbers all occur in the paper text. Encrypted or corrupt
   PDFs raise a clean error -> honest `blocked` result.
3. **draft** - build `work/slide_spec.json`: title, outline, motivation,
   methods, results in document order (one claim per figure/table/section,
   caption used only when no unused citing sentence exists), discussion,
   limitations, conclusion; the slide budget follows `max_slides` /
   `exact_slides`. Drafted headlines are normalised: no leading connectives
   ("However,", "此外，"), no trailing ellipsis or sentence punctuation, at
   most 95 characters, no duplicated titles. Each slide carries its evidence
   entries (type, ref, page, quote, plus `kind`, `confidence`, `supports`,
   `caveat`) and content-bearing notes: `say` names the claim, the key
   number+unit expressions and the caption's statistic/condition; `qa`
   answers what the figure/table shows and how solid it is, built from the
   caption; schematic captions are flagged as not experimental data. A
   detected table grid is stored as `table_data` (headers + rows).
4. **build** - fill the template: pick the best layout by role and placeholder
   classes, fill title / subtitle / bullets / picture / caption, shrink text
   only when it would overflow (down to 12 pt, recorded), remove unused
   placeholders, adapt starting-deck slides in place, write speaker notes
   through a notes master with its own theme copy. A table slide with valid
   `table_data` gets a native, editable PowerPoint table (`a:tbl`, theme
   accent-1 header, banded rows) at the largest font from 16 pt down to 9 pt
   that fits the box without breaking a word in a cell; if none fits, the
   cropped PNG is used. Runs that contain CJK characters get `lang="zh-CN"`
   and an explicit `<a:ea typeface="..."/>` (theme EA font -> installed
   Microsoft YaHei / SimSun / Noto Sans CJK SC / ... -> warning), also on
   untouched starting-deck runs and inside table cells.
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
   every number on the slides - including native-table cells - against the
   paper text (the title-slide meta line is excluded) -> `evidence_map.json` +
   `evidence_map.md` (per-quote confidence, `supports` and `caveat` lines).
7. **validate** - deterministic checks (deck readable, slide count vs spec
   and limit, titles, notes presence and notes-not-slide-copy, CJK `<a:ea>`
   fonts, placeholder prompts, empty placeholders, figures embedded (a native
   table counts), overflow estimate, evidence, numbers, render PDF + previews
   + rendered-PDF geometry (overlap / boundary / keep-out / blank page / page
   count / missing glyphs / min font 8 pt), template preserved, starting deck
   adapted, fonts available, python-pptx independent readback, output
   contract, deliverable files) -> `validation_report.json` + `self_check.md`.
   Spec errors and warnings (over the slide limit, notes repeating the title,
   invalid `table_data`, ...) are also listed in `uncertainties.json` as
   `spec_error` / `spec_warning`.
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
| `evidence_map.json` / `evidence_map.md` | per-slide claim -> paper locator (figure/table/section/page), quote, verification match, `kind` / `confidence` / `supports` / `caveat` |
| `slide_outline.json` | per-slide briefs: role, claim type, title, bullets, source refs, `native_table`, notes summary |
| `speaker_notes.md` / `speaker_notes.json` | SAY / TRANSITION / IF ASKED / SOURCE per slide |
| `validation_report.json` / `self_check.md` | the checks with PASS/FAIL/SKIP and details |
| `result.json` | `case_id`, `status` (complete / partial / blocked), `summary`, `sources`, `uncertainties`, `change_log`, `rendering` (hashes + geometry), `notes`, `changes`, `provenance`, contract fields, artifacts |
| `render_manifest.json`, `build_report.json`, `contract_check.json`, `uncertainties.json`, `change_log.jsonl`, `source_manifest.json` | renderer + hashes + rendered-PDF geometry audit, per-slide build record (incl. CJK EA font), contract mirroring, honest limits, change log, sha256 of inputs |

Working files in `--workdir` (default `/app/work`): `paper_text.json/.txt`,
`paper_structure.json`, `figures/`, `slide_spec.json`.

## Agent content pass (raising the quality of the draft)

The deterministic draft is a valid floor: it is verifiable, inside the
template and already carries content-bearing notes. The content pass is the
optional agent step that makes the deck read like a good talk. It edits one
file - `<workdir>/slide_spec.json` - and the engine re-applies every
deterministic guarantee afterwards.

```bash
python3 scripts/p2s.py run --input /input --output /app/output --workdir /app/work   # or: draft
#   read work/slide_spec.json, work/paper_text.txt (page text, \f separated), work/paper_structure.json
#   edit titles / bullets / notes / table_data / evidence
python3 scripts/p2s.py spec-check --workdir /app/work        # seconds; JSON; exit 0 = clean
python3 scripts/p2s.py run --input /input --output /app/output --workdir /app/work \
        --spec /app/work/slide_spec.json                     # rebuild + render + evidence + validate
#   read /app/output/self_check.md and /app/output/evidence_map.md
```

What to change (full rules and examples: `references/authoring_rules.md`):

* **titles** - a claim, not a topic: what changed, by how much ("Biochar
  raised soil pH in a dose-dependent manner"); <= 95 characters, no leading
  "However," / "此外，", no trailing "...";
* **bullets** - 2-5 per slide, <= 120 characters, keep `full_text`; every
  number must occur in the paper;
* **notes** - `say` gives the claim, the number and the caption's caveat
  without repeating the title or a bullet; `transition` bridges to the next
  claim; `qa` answers likely questions from the caption and paper;
* **`table_data`** - for a small numeric table slide, add
  `{"headers": [...], "rows": [[...], ...]}` (2-8 columns, 1-16 rows, values
  copied from the paper) and the builder renders a native editable PowerPoint
  table; if it cannot fit at >= 9 pt the cropped PNG is used automatically;
* **evidence** - verbatim `quote` copied from the paper text, plus `supports`
  (claim it backs), `confidence` (`high` / `medium` / `low`) and `caveat`
  (statistic or condition from the caption);
* **order** - move slides by editing the list order; stay within `max_slides`.

`spec-check` reports structure errors and warnings plus every quote that is
not in the paper and every number that does not occur in it, so the loop
needs no build or render. A full `run` repeats those checks
(`evidence_quotes_verified`, `numbers_traceable_to_paper`, including numbers
inside native-table cells) and ends `partial` if any quote or number is
unverified or the spec breaks a constraint (more slides than `max_slides`,
wrong exact count, missing figure PNG); the reasons are in `self_check.md`,
`validation_report.json` and `uncertainties.json` (`spec_error` /
`spec_warning`).

## Full-source, honesty and uncertainty rules

* Every evidence entry records whether its quote was found in the extracted
  paper text (`verified`, `match`, `matched_page`). Unverified quotes and
  numbers that do not occur in the paper are listed in `uncertainties.json`
  (kinds `unverified_evidence`, `number_not_in_paper`) and fail validation checks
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
| `table_data` is malformed (ragged rows, > 8 columns, > 16 rows, cell > 80 chars, mostly empty) | warning `spec_warning`; the table slide uses its cropped PNG (or is reported as `figure_unavailable`) |
| `table_data` does not fit its box even at 9 pt, or would break a word inside a cell | the builder falls back to the cropped PNG; `build_report.slides[i].table_placement` is `picture` (native table: `mode: native_table`, rows, cols, font_pt, fits) |
| table grid detected in the PDF contains a number not in the paper text | grid rejected, the table stays a cropped image |
| edited note repeats the title or a bullet verbatim | `spec-check` / `run` warning; fix the note text |
| edited quote / number is not in the paper | `spec-check` exits 1; `run` ends `partial` with `evidence_quotes_verified` / `numbers_traceable_to_paper` failed and the items in `uncertainties.json` |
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
check failed; otherwise `partial` (skipped checks do not fail). On top of the
checks, `validate_spec` warnings (notes repeating the title or a bullet,
malformed `table_data`, over-long or connective-led titles) are recorded as
`spec_warning` uncertainties; `figures_embedded` accepts a native table in
place of a picture.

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
references/authoring_rules.md  agent content pass: what to edit in slide_spec.json and the spec-check loop
references/workflow.md      stage-by-stage behaviour and the content-pass loop
references/case_interface.md  input discovery, case.json fields, constraints, output_contract, result.json
references/slide_spec_schema.md  editable slide_spec.json schema (incl. table_data, notes, evidence fields)
references/evidence_schema.md    evidence map, semantic fields, quote/number verification, uncertainties, change log
references/template_rules.md     layout scoring, placeholders, fitting, native tables, notes, starting-deck adaptation
examples/minimal_example.md runnable text-only example with illustrative output
examples/minimal/input/     its input files (synthetic, plain text)
scripts/p2s.py              CLI entry point (recon, draft, spec-check, run, build, render, check, summary)
scripts/p2s_pptx.py         dependency-free OOXML PPTX engine (template / deck editing, native tables)
scripts/p2s_pdf.py          PDF extraction, section / caption analysis, figure crops, table-grid detection
scripts/p2s_spec.py         constraint parsing, deterministic slide-spec drafting, content notes, spec validation
scripts/p2s_build.py        text fitting, layout scoring, slide filling, native-table fitting, deck build
scripts/p2s_render.py       PDF/PNG rendering via PowerPoint COM / LibreOffice / PDF rasterisers
scripts/p2s_pdfqa.py        rendered-PDF geometry audit (overlap, boundary, keep-out, blank, glyphs, font size)
scripts/p2s_evidence.py     quote and number verification, evidence map, spec content lint
scripts/p2s_validate.py     checks (incl. rendered-PDF geometry), python-pptx cross-check, self-check markdown
scripts/p2s_contract.py     output_contract parsing (incl. bare field lists/flags), file mirroring, result.json assembly
scripts/selftest.py         regression suite (30 tests + optional renderer test)
```
