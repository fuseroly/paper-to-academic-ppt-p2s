# `slide_spec.json` schema (p2s-slide-spec/v1)

`<workdir>/slide_spec.json` is the single editable source of truth between
"what the paper says" and "what the deck shows". `draft` writes it; `build` /
`run --spec` reads it. Edit it to improve the deck, then rebuild.

## Top level

| Key | Type | Meaning |
|---|---|---|
| `schema_version` | str | `p2s-slide-spec/v1` |
| `case_id` | str | copied into result / evidence map |
| `language` | `en` \| `zh` | language of generated (non paper-derived) strings |
| `deck_title` | str | paper title |
| `audience`, `duration_minutes`, `max_slides`, `exact_slides` | echo of constraints | |
| `paper` | obj | `{path, title, authors, n_pages, n_sections, n_captions}` |
| `constraints` | obj | resolved constraints incl. `sources` (where each value came from) |
| `draft` | obj | generator info, sections used, note that it is a deterministic first draft |
| `slides` | list | ordered slides (see below) |

## Slide object

| Key | Required | Meaning |
|---|---|---|
| `id` | recommended | `S01`, `S02`, ... (stable slide id) |
| `role` | yes | `title`, `outline`, `bullets`, `figure`, `table`, `closing`, `section` |
| `title` | yes | claim-style headline shown in the title placeholder |
| `subtitle_role` | no | for `bullets`: `motivation`, `methods`, `limitations`, `conclusion` (hint only) |
| `subtitle` | title slide only | list of `{text, size}` lines: authors, then `"<N>-minute academic presentation | <audience>"` |
| `bullets` | no | list of `{text, level}` (level 0 = main, 1 = sub). `text` may contain `**bold**`; `full_text` keeps the untruncated source sentence |
| `figure` | no | `{label, png, caption, page, credit}` - a picture attached to the slide; `caption` is shown with the figure, `credit` is printed as `Source: <credit>` |
| `table` | no | same shape as `figure`, for table crops |
| `table_data` | no | `{headers: [str], rows: [[str], ...], source?}` - turns a `table` slide into a native, editable PowerPoint table (`a:tbl`) instead of the cropped picture. Limits: 2-8 columns, 1-16 data rows, cells <= 80 characters, >= 60% of cells non-empty, header with >= max(2, cols//2) non-empty cells, every row the same length as `headers`. Numbers in the cells are checked against the paper text. Invalid data is ignored with a warning and the cropped PNG is used; a valid table that cannot fit its box at >= 9 pt (or would break a word inside a cell) also falls back to the PNG. Keep the `table` object for label, caption and credit |
| `caption_on_slide` | no | `true` when the caption is rendered under the figure/table |
| `notes` | yes | `{say, transition, qa[], evidence, timing?}` or a plain string. `say` = what to tell: the claim, the key numbers, the caption caveat - not a copy of the title or a bullet; `transition` = bridge to the next slide; `qa` = backup answers ("IF ASKED"); `evidence` = `SOURCE:` line; `timing` = optional `TIMING:` line |
| `evidence` | yes (>= 1) | list of `{type, ref, page, section, quote, kind?, confidence?, supports?, caveat?}` - `type`: `figure` / `table` / `section` / `abstract` / `equation`; `ref`: caption label (`Fig. 2`, `Table 1`, `图1`, `表1`) or section heading; `page`: 1-based page number of the paper; `quote`: a verbatim sentence from the paper (empty string = reference-only entry, verified through the ref). Semantic fields (drafted, editable): `kind` (`figure` / `table` / `abstract` / `text`), `confidence` (`high` / `medium` / `low`), `supports` (the claim or bullet it backs), `caveat` (statistic or condition from the caption) |
| `claim_type` | no | `context`, `supporting`, `main`, `limitation` |

## Roles and how the builder treats them

| role | layout preference | typical content |
|---|---|---|
| `title` | Title Slide (ctrTitle + subTitle) | paper title + authors + talk meta |
| `outline` | Title and Content (single column) | roadmap bullets (section names) |
| `bullets` | Title and Content | 2-4 short bullets; `**Heading:** text` supported |
| `figure` / `table` | Picture with Caption, else Two Content (bullets left, picture right), else Title Only | bullets + cropped figure or native table (`table_data`) + caption |
| `closing` | Title and Content / Section Header | take-home message(s) |
| `section` | Section Header / Title Only | divider / backup slides |

The actual layout is chosen by scoring the template's layouts on placeholder
classes (title, body, picture, subtitle, two content) - see `template_rules.md`.

## Rules enforced by `p2s_spec.validate_spec` (before building)

* at least one slide; `len(slides) <= max_slides`; `len(slides) == exact_slides` when set;
* every slide has a non-empty `title`;
* every `figure.png` / `table.png` path exists (absolute or relative to the
  workdir) - a missing crop must be removed from the spec or re-drafted (a
  valid `table_data` satisfies the figure requirement without a PNG);
* warnings for duplicate titles, titles longer than 95 characters, titles that
  end with an ellipsis, titles that start with a sentence connective
  (`However,`, `此外，`, ...), and missing evidence or notes;
* notes warnings: a slide without notes, notes without `say`, or `say`
  repeating the slide title or a bullet verbatim;
* `table_data` warning: not a rectangular headers/rows grid within the limits
  above (the cropped image is used instead); a `table` slide with neither a
  PNG nor valid `table_data` is reported as a missing figure.

Drafted titles are normalised by `p2s_spec.hygiene_title`: connectives removed,
trailing ellipsis / sentence punctuation stripped, over-long headlines cut at a
clause or word boundary (never with "..."), duplicates disambiguated. The paper
title on the literally quoted title slide is left untouched.

`run` does not abort on spec errors: it records them as warnings, still
writes the deck, and the validation checks fail so the run ends `partial`.
Errors and warnings from `validate_spec` are listed in `uncertainties.json`
as `spec_error` / `spec_warning`. `p2s.py spec-check --workdir WORK` runs
`validate_spec` plus quote and number verification without building; content
guidelines are in `authoring_rules.md`.

## Example (synthetic demo, after an agent content pass)

A table slide rewritten by the content pass: claim title, two bullets, notes
that carry the caveat, evidence with semantic fields, and `table_data` so the
builder renders an editable native table instead of the cropped picture.

```json
{
  "id": "S08", "role": "table",
  "title": "Biochar addition left grain yield and yield components unaffected (p = 0.41)",
  "bullets": [
    {"text": "Grain yield ranged from 7.8 to 8.3 t/ha across treatments and seasons", "level": 0,
     "full_text": "Grain yield did not differ significantly among treatments (p = 0.41), ranging from 7.8 to 8.3 t/ha across treatments and seasons (Fig. 3; Table 2)."},
    {"text": "Panicles per m2, filled grain rate and 1000-grain weight were also unaffected", "level": 0}
  ],
  "table": {"label": "Table 2", "png": ".../figures/tab_2.png", "caption": "Table 2. Rice grain yield and yield components in the first season (mean, n = 4).", "page": 3, "credit": "Table 2, p. 3"},
  "table_data": {
    "headers": ["Treatment", "Grain yield (t/ha)", "Panicles per m2", "Filled grain rate (%)", "1000-grain weight (g)"],
    "rows": [["Control", "8.0", "268", "84.2", "25.1"], ["Biochar 5 t/ha", "8.1", "271", "85.0", "25.3"],
             ["Biochar 10 t/ha", "8.3", "276", "85.6", "25.4"], ["Biochar 20 t/ha", "8.1", "270", "84.8", "25.2"]]
  },
  "notes": {
    "say": "Biochar did not cost yield: grain yield ranged from 7.8 to 8.3 t/ha with no significant difference among treatments (p = 0.41), and panicles per m2, filled grain rate and 1000-grain weight were unaffected. Point to Table 2 and stress that the values are means of four replicates.",
    "transition": "Transition to the next slide: A single biochar application reduced grain Cd accumulation by up to 45% in the first season.",
    "qa": ["How solid is the comparison? Values are means of four replicates (n = 4); the difference among treatments was not significant (p = 0.41)."],
    "evidence": "Table 2 | p. 3"
  },
  "evidence": [
    {"type": "table", "ref": "Table 2", "page": 3, "section": "",
     "quote": "Table 2. Rice grain yield and yield components in the first season (mean, n = 4).",
     "kind": "table", "confidence": "high",
     "supports": "Biochar addition left grain yield and yield components unaffected (p = 0.41)", "caveat": "(mean, n = 4)"},
    {"type": "section", "ref": "Table 2", "page": 3, "section": "",
     "quote": "Grain yield did not differ significantly among treatments (p = 0.41), ranging from 7.8 to 8.3 t/ha across treatments and seasons (Fig. 3; Table 2).",
     "kind": "text", "confidence": "high", "supports": "Grain yield ranged from 7.8 to 8.3 t/ha across treatments and seasons"}
  ],
  "claim_type": "supporting"
}
```

The deterministic draft of the same slide instead carries the caption-derived
title "Rice grain yield and yield components in the first season" and notes
built from the caption: `"Lead with the claim: Rice grain yield and yield
components in the first season. Point to Table 2 and name the row or column
that supports it; do not read the table aloud. State the caveat: (mean,
n = 4)."` with Q&A `"What exactly does Table 2 report? Rice grain yield and
yield components in the first season"` and `"How solid is the comparison?
(mean, n = 4)"`.

## Refinement tips

The full checklist is in `authoring_rules.md`; the short version:

* Titles state the claim ("Biochar raised soil pH"), not the topic
  ("Results"); under ~95 characters.
* 2-5 bullets per slide, each under ~120 characters; put the long version in
  `full_text`; numbers in the slide text must exist in the paper.
* Do not attach experimental-data wording to a schematic figure; the draft
  marks such credits with `(schematic - not data)` and describes it in the
  notes as a schematic, not data.
* Keep at least one `evidence` entry per slide; use `quote: ""` only for
  structural slides (roadmap) where the `ref` is the section heading.
