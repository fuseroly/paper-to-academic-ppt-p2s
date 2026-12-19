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
| `caption_on_slide` | no | `true` when the caption is rendered under the figure/table |
| `notes` | yes | `{say, transition, qa[], evidence, timing?}` or a plain string. `say` = what to tell, `transition` = bridge to the next slide, `qa` = backup answers ("IF ASKED"), `evidence` = `SOURCE:` line, `timing` = optional `TIMING:` line |
| `evidence` | yes (>= 1) | list of `{type, ref, page, section, quote}` - `type`: `figure` / `table` / `section` / `abstract` / `equation`; `ref`: caption label (`Fig. 2`, `Table 1`, `图1`, `表1`) or section heading; `page`: 1-based page number of the paper; `quote`: a verbatim sentence from the paper (empty string = reference-only entry, verified through the ref) |
| `claim_type` | no | `context`, `supporting`, `main`, `limitation` |

## Roles and how the builder treats them

| role | layout preference | typical content |
|---|---|---|
| `title` | Title Slide (ctrTitle + subTitle) | paper title + authors + talk meta |
| `outline` | Title and Content (single column) | roadmap bullets (section names) |
| `bullets` | Title and Content | 2-4 short bullets; `**Heading:** text` supported |
| `figure` / `table` | Picture with Caption, else Two Content (bullets left, picture right), else Title Only | bullets + cropped figure + caption |
| `closing` | Title and Content / Section Header | take-home message(s) |
| `section` | Section Header / Title Only | divider / backup slides |

The actual layout is chosen by scoring the template's layouts on placeholder
classes (title, body, picture, subtitle, two content) - see `template_rules.md`.

## Rules enforced by `p2s_spec.validate_spec` (before building)

* at least one slide; `len(slides) <= max_slides`; `len(slides) == exact_slides` when set;
* every slide has a non-empty `title`;
* every `figure.png` / `table.png` path exists (absolute or relative to the
  workdir) - a missing crop must be removed from the spec or re-drafted;
* warnings for duplicate titles, titles longer than 95 characters, titles that
  end with an ellipsis, titles that start with a sentence connective
  (`However,`, `此外，`, ...), and missing evidence or notes.

Drafted titles are normalised by `p2s_spec.hygiene_title`: connectives removed,
trailing ellipsis / sentence punctuation stripped, over-long headlines cut at a
clause or word boundary (never with "..."), duplicates disambiguated. The paper
title on the literally quoted title slide is left untouched.

`run` does not abort on spec errors: it records them as warnings, still
writes the deck, and the validation checks fail so the run ends `partial`.

## Example (from a synthetic demo draft)

```json
{
  "id": "S05", "role": "table",
  "title": "Biochar addition increased soil pH in a dose-dependent manner",
  "bullets": [
    {"text": "In parallel, 0.01 M CaCl2-extractable Cd decreased from 0.140 mg/kg in the control to 0.073 mg/kg at 20 t/ha ...", "level": 0},
    {"text": "Soil organic carbon increased from 18.2 g/kg in the control to 25.9 g/kg at 20 t/ha", "level": 0}
  ],
  "table": {"label": "Table 1", "png": ".../figures/tab_1.png", "caption": "Table 1. Soil pH, CaCl2-extractable Cd and organic carbon at harvest in the first season (mean, n = 4).", "page": 2, "credit": "Table 1, p. 2"},
  "notes": {
    "say": "Do not read the table. Point to the row or column that supports the claim and quote only the decisive numbers.",
    "transition": "Transition to the next slide: Grain Cd concentrations decreased from 0.21 mg/kg in the control to 0.115 mg/kg at 20 t/ha.",
    "qa": ["What exactly does the comparison show, and which uncertainty is shown? (Table 1. Soil pH, CaCl2-extractable Cd ...)"],
    "evidence": "Table 1 | p. 2"
  },
  "evidence": [
    {"type": "table", "ref": "Table 1", "page": 2, "section": "", "quote": "Table 1. Soil pH, CaCl2-extractable Cd and organic carbon at harvest in the first season (mean, n = 4)."},
    {"type": "section", "ref": "Table 1", "page": 2, "section": "", "quote": "In parallel, 0.01 M CaCl2-extractable Cd decreased from 0.140 mg/kg in the control to 0.073 mg/kg at 20 t/ha, a reduction of 48% (Table 1)."}
  ],
  "claim_type": "supporting"
}
```

## Refinement tips

* Titles should state the claim ("Biochar raised soil pH"), not the topic
  ("Results"); keep them under ~90 characters.
* 2-4 bullets per slide, each under ~120 characters; put the long version in
  `full_text`, the numbers in the slide text must exist in the paper.
* Do not attach experimental-data wording to a schematic figure; the draft
  marks such credits with `(schematic - not data)`.
* Keep at least one `evidence` entry per slide; use `quote: ""` only for
  structural slides (roadmap) where the `ref` is the section heading.
