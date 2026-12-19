# Workflow reference

The skill is a deterministic pipeline driven by one CLI (`scripts/p2s.py`).
`run` executes every stage; each stage can also be called on its own.

```
/input (case.json, task.md, materials/)
   |
   v  recon      classify paper / template / starting deck, parse constraints
   v  analyze    PDF text + headings + captions + crops + table grids -> WORK/paper_structure.json, WORK/figures/
   v  draft      deterministic slide spec + evidence + content notes   -> WORK/slide_spec.json  [spec-check lints it]
   v  build      fill template / adapt starting deck              -> OUT/deck.pptx, build_report.json
   v  render     PDF + one PNG per slide + geometry audit         -> OUT/deck.pdf, OUT/previews/, render_manifest.json
   v  evidence   quote + number verification                      -> OUT/evidence_map.json/.md
   v  validate   checks (PDF geometry, CJK fonts, python-pptx...) -> OUT/validation_report.json, OUT/self_check.md
   v  contract   mirror output_contract items / fields            -> OUT/contract_check.json, OUT/result.json
```

## Stage 1 - recon

`p2s.py recon --input DIR [--json]` prints what was detected.

* **task file**: `task.md` / `task.txt` / `instruction.md` / `README.md`; otherwise a
  markdown file whose name hints at a task (`task`, `instruction`, `brief`,
  `requirement`, `任务`, `要求`, `说明`) or, when several markdown files exist,
  the one that is not named like a paper.
* **paper**: a `case.json` string reference whose key contains `paper`, `article`,
  `manuscript`, `论文` or `文章`; otherwise the best-scoring PDF (name hints +
  size, excluding template/slide names). When the input has no PDF at all, a
  text material (`.md/.txt/.rst/.tex/.html`) named like a paper is used through
  the text fallback.
* **template**: `case.json` reference (`template`, `模板`, `母版`, `theme`), a
  `.potx`, a file named like a template/master/theme, or any `.pptx` with zero
  slides and at least one layout.
* **starting deck**: `case.json` reference (`starting_deck`, `starting`,
  `draft_deck`, `初稿`, `起始`, `草稿`, `deck`), a file named like
  start/draft/skeleton, or any `.pptx` with one or more slides.
* **constraints** (`p2s_spec.derive_constraints`): `case.json` fields
  `audience`, `duration_minutes`, `max_slides`, `exact_slides`, `language` win;
  otherwise parsed from `task.md` (Chinese and English patterns such as
  `听众：`, `时长：10 分钟`, `不超过 12 页`, `语言：英文`, `Audience: ...`,
  `15 minutes`, `no more than 8 slides`, `write in Chinese`). When no slide
  limit is stated it is derived from the duration (`round(minutes * 1.2) + 1`,
  clamped to 4..20) and marked `derived from duration` in
  `slide_spec.json["constraints"]["sources"]`.

## Stage 2 - analyze

`p2s.py analyze` is not a separate subcommand; it runs inside `draft`/`run`.

* PDF backends are tried in order until one returns text: PyMuPDF, poppler
  `pdftotext -bbox-layout` (layout aware: blocks with bounding boxes), pypdfium2,
  xpdf `pdftotext -layout`, pypdf.
* Encrypted / password-protected PDFs and unreadable files raise `PdfError`,
  which becomes an honest `blocked` result.
* Structure output: `title`, `authors`, `abstract`, `sections` (heading, level,
  page, text), `captions` (kind, label, number, page, caption, bbox),
  `n_pages`, `n_chars`, `references_present`, `backend`, `extraction_warnings`.
* Running headers/footers (lines repeated at the page edges), caption text,
  URL lines and the text inside figure/table regions are removed from section
  bodies, so bullets only come from real prose.
* Figure / table crops: the caption position defines the region (figure: above
  the caption; table: below the caption until the next heading or body block),
  the page is rendered to PNG (pypdfium2 -> pdftoppm -> PyMuPDF -> ghostscript)
  and cropped with PIL (fallbacks: PyMuPDF clip, pypdfium2 crop). Captions are
  excluded from the crop. Crops go to `WORK/figures/fig_2.png`, `tab_1.png`, ...
* Table grids (optional accelerator, PyMuPDF only): `page.find_tables()` is
  asked for the ruled table overlapping each table crop; the result is
  normalised (`normalize_table_rows`: rectangular, 2-8 columns, 2-17 rows
  with header, cells <= 80 chars, >= 60% filled, header reasonably filled)
  and every number in the cells must occur in the paper text. A grid that
  passes is attached to the crop record as `table_data` and ends up in the
  slide spec; tables without ruling lines (or without PyMuPDF) simply stay
  cropped images. `spec-check`/`run` re-verify the numbers like any other
  slide number.

## Stage 3 - draft

`p2s.py draft --input DIR --workdir WORK [--max-slides N] [--language zh|en]`
writes `WORK/slide_spec.json` (unless it already exists, so an edited spec is
never overwritten by accident; use `--redraft` to force a new draft).

Order of slides: title, roadmap/outline (when budget >= 7), motivation
(introduction: first sentence, contrast sentence, aim sentence), methods
(one bullet per sub-heading), results in document order (one slide per
figure/table section, caption used only when no unused sentence cites it),
discussion, limitations, conclusion. If `exact_slides` requires more slides a
"Thank you - questions and discussion" slide and backup slides are added; if
fewer, later sections are dropped in reverse priority order.

Every slide gets:
* `evidence`: list of `{type, ref, page, section, quote, kind, confidence,
  supports, caveat}` - the exact paper sentence(s) behind the bullets, the
  figure/table/section locator, and the semantic fields: `kind`
  (`figure`/`table`/`abstract`/`text`), `supports` (the claim or bullet it
  backs), `confidence` (`high` by default; `medium` for the schematic
  figure), `caveat` (the caption's statistics or conditions);
* `notes`: `{say, transition, qa, evidence}` built from the slide's own
  content (`p2s_spec._notes_for`): `say` names the claim, the key
  number+unit expressions found in the title and bullets (or the no-quantity
  variant), and the caption's statistic/condition as a caveat; a schematic
  is described as a schematic, not data. `qa` is built from the caption
  (`caption_parts`: first sentence = what is shown, trailing statistics
  sentences / "(mean, n = 4)"-type parentheses = how solid), with a general
  fallback. Transition is filled from the next slide's title after the order
  is final; the last slide closes the talk. Notes never copy the title or a
  bullet verbatim.
* a table slide whose crop record carries a detected grid also gets
  `table_data = {headers, rows, source}` (see `analyze`).

Drafted titles pass through `p2s_spec.hygiene_title` (the paper title on the
title slide is kept literally): sentence-initial connectives ("However,",
"Moreover,", "此外，", "然而，", ...) are removed, trailing ellipsis and
sentence punctuation are stripped, the headline is cut at a clause / word
boundary to at most 95 characters, and duplicates get a figure label or a
numeric suffix. `validate_spec` warns about hand-edited titles that are too
long, end with "..." or start with a connective.

## Stage 4 - build

`p2s.py build` (or inside `run`) builds `OUT/deck.pptx` from
`WORK/slide_spec.json`. See `template_rules.md` for layout choice, placeholder
handling, overflow shrinking, notes and starting-deck adaptation.

`build_report.json` records for each slide: index, id, role, title, action
(`adapted` / `added`), layout, layout part, mode (`title`, `section`,
`pic_caption`, `two_col`, `single`), font_pt, shrunk, fits, warnings,
removed_placeholders, notes_chars, `figure_placement` and - for native
tables - `table_placement` (`mode: native_table`, `rows`, `cols`, `font_pt`,
`fits`; `mode: picture` when the cropped image was used instead); plus
`template_preserved` (layouts, masters, slide size, theme fonts), `ea_font` /
`ea_font_source` / `ea_font_runs_fixed` (CJK typeface: theme EA font ->
installed CJK font -> warning) and global warnings/errors. The change-log
`build` row lists `native_tables` (slide indices built as native tables).

## Stage 5 - render

`p2s.py render --pptx OUT/deck.pptx --out OUT [--dpi 110]` tries
**PowerPoint COM** (Windows, `Presentation.ExportAsFixedFormat` + per-slide PNG
export), then **LibreOffice** (`soffice --headless --convert-to pdf`, then the
PDF is rasterised), otherwise reports `renderer: none`.
`render_manifest.json`: `ok`, `renderer`, `pdf`, `previews`, `previews_count`,
`png_backend`, `pages`, `dpi`, `deck_sha256`, `pdf_sha256`, `errors` and - when
a PDF exists - `geometry` from `p2s_pdfqa.py`: `engine` (`pymupdf` /
`poppler-bbox`), `pages`, `page_size_pt`, `keepouts_checked`, `min_font_pt`,
`overlaps`, `overflows`, `template_overflows`, `keepout_hits`, `blank_pages`,
`missing_glyphs`, `small_font_lines`, `counts`.
If rendering fails the pipeline continues: status becomes `partial`, render
checks fail, and the reason is recorded in `uncertainties.json`.

## Stage 6 - evidence

`p2s_evidence.py` builds `evidence_map.json` / `evidence_map.md`. See
`evidence_schema.md`.

## Stage 7 - validate

`validation_report.json` holds `status` (`complete` iff `n_failed == 0`),
`n_checks`, `n_failed`, `n_skipped`, `failed_ids` and the list of checks with
`id`, `desc`, `ok` (`true`/`false`/`null` for skipped), `detail`.
`self_check.md` is the same report as a markdown table. The run validates
twice: a first pass without the contract (so `validation_report.json` exists
and can itself be mirrored), then contract materialisation, then the final
pass that includes the `output_contract` check.

`p2s.py check --output OUT --workdir WORK` re-runs validation only (it reads
`render_manifest.json["geometry"]`, so the geometry checks are reproduced
without rendering again).

Rendered-PDF geometry checks (`render_manifest.geometry`, only when rendering
succeeded and a backend ran): `render_no_text_overlap`, `render_no_boundary_overflow`,
`render_keepout_clear`, `render_pages_nonblank`, `render_page_count`,
`render_no_missing_glyphs`, `render_min_font_ok` (>= 8 pt). Master/layout
non-placeholder shapes (below 60% of the slide area) are keep-out zones; text
drawn by the master/layout itself (footer) is whitelisted via the layout text.
`ea_font_present` is skipped when the deck has no CJK runs.

## Stage 8 - contract and result

`p2s_contract.py` parses `output_contract`, mirrors canonical outputs to the
exact file names requested, writes `contract_check.json`, and assembles
`result.json`. See `case_interface.md`.

## Content-pass loop (agent refinement)

Rules for the editor: `authoring_rules.md`.

1. `python3 scripts/p2s.py run --input /input --output /app/output --workdir /app/work`
   (or `draft`) produces `WORK/slide_spec.json`; `WORK/paper_text.txt` holds
   the extracted paper text page by page (`\f` separated).
2. Edit `slide_spec.json`: claim headlines, fewer/tighter bullets, rewritten
   `notes`, `table_data` for a small table, `evidence` semantic fields,
   slide order.
3. `python3 scripts/p2s.py spec-check --workdir /app/work` - no build, no
   render: runs `validate_spec` plus quote and number verification (table
   cells included) and prints JSON (`ok`, `errors`, `warnings`,
   `unverified_quotes`, `unverified_numbers`, `slides_without_evidence`,
   `native_table_slides`). Exit code 0 = clean, 1 = fix and repeat.
4. `python3 scripts/p2s.py run --input /input --output /app/output --workdir /app/work --spec /app/work/slide_spec.json`
   rebuilds, renders, re-verifies evidence and validates. When
   `WORK/paper_text.txt` does not exist yet (no prior run), pass
   `--input DIR` (and `--spec` if the spec is not at `WORK/slide_spec.json`)
   so `spec-check` extracts the paper itself for verification.
5. Read `OUT/self_check.md` and `OUT/evidence_map.md`; any `UNVERIFIED`
   quote or `numbers not found in paper` entry is fixed in the spec (a
   `run` with unverified items ends `partial`: `evidence_quotes_verified` /
   `numbers_traceable_to_paper` fail and the items are in
   `uncertainties.json`).
