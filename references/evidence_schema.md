# Evidence map, verification and uncertainty records

## `evidence_map.json` (p2s-evidence-map/v1)

```jsonc
{
  "schema_version": "p2s-evidence-map/v1",
  "case_id": "...",
  "paper": "materials/paper.pdf",              // relative to the input directory
  "n_slides": 11,
  "captions_in_paper": [{"label": "Fig. 2", "page": 3}, ...],
  "counts": {"entries": 31, "verified": 31, "unverified": 0,
             "by_match": {"exact": 25, "reference_only": 6}},
  "all_verified": true,
  "slides": [
    {
      "slide": 6, "id": "S06", "role": "figure",
      "title": "Grain Cd concentrations decreased from 0.21 mg/kg ...",
      "claim_type": "supporting",
      "figure_or_table": "Fig. 2",
      "evidence": [
        {"type": "figure", "ref": "Fig. 2", "page": 3, "section": "",
         "quote": "Fig. 2. Grain Cd concentration ...",
         "kind": "figure", "confidence": "high",
         "supports": "Grain Cd concentrations decreased from 0.21 mg/kg ...",
         "caveat": "Bars are means of four replicates and error bars show SD",
         "label_exists": true, "caption_page": 3,
         "verified": true, "match": "exact", "matched_page": 3, "score": 1.0},
        {"type": "section", "ref": "Fig. 2", "page": 3, "section": "",
         "quote": "Grain Cd concentrations decreased from 0.21 mg/kg ...",
         "kind": "text", "confidence": "high",
         "supports": "Grain Cd concentrations decreased from 0.21 mg/kg ...",
         "verified": true, "match": "exact", "matched_page": 3, "score": 1.0}
      ],
      "numbers_on_slide": [{"value": "0.21", "normalized": "0.21", "found_in_paper": true}, ...],
      "unverified_numbers": [],
      "numbers_ok": true,
      "evidence_ok": true,
      "n_entries": 2, "n_verified": 2
    }
  ]
}
```

Semantic fields (drafted in the spec, copied through, defaulted by the verifier):

| Field | Meaning |
|---|---|
| `kind` | `figure` / `table` / `abstract` / `text`; default from `type` (`section` and `equation` -> `text`) |
| `confidence` | `high` / `medium` / `low`. An explicit spec value wins; otherwise `low` when the quote is unverified, `medium` for a `fuzzy` match, `high` for exact / normalized / reference-only |
| `supports` | the claim or bullet text this entry backs (drafted; optional) |
| `caveat` | statistic or condition from the caption ("(mean, n = 4)", "Bars are means of four replicates and error bars show SD", schematic note; drafted from `caption_parts`; optional) |

Entry fields added by the verifier:

| Field | Meaning |
|---|---|
| `verified` | `true` when the quote was found in the extracted paper text (or, for a reference-only entry with an empty `quote`, when the reference exists) |
| `match` | `exact` / `normalized` / `fuzzy` / `reference_only` / `missing` / `empty` |
| `matched_page` | 1-based page where the quote was found (for `fuzzy`: best matching page) |
| `score` | 1.0 for exact / normalized, shingle overlap fraction for fuzzy, `null` for reference-only |
| `label_exists`, `caption_page` | for `figure` / `table` entries: whether `ref` is a caption label detected in the paper |
| `ref_exists` | for `section` entries: whether the heading exists in the detected sections (or is `Title` / `Abstract`) |
| `evidence_ok` | slide has at least one entry and all entries are verified |
| `numbers_ok` | every number displayed on the slide occurs in the paper text |

### Quote matching (`p2s_evidence.verify_quote`)

1. **exact** - the quote, after whitespace normalisation (NFKC, dash and quote
   normalisation, collapsed spaces), is a substring of the normalised paper text.
2. **normalized** - after additionally lower-casing and dropping all
   non-alphanumeric characters, the quote is still a substring (tolerates
   punctuation and case differences).
3. **fuzzy** - at least 80 % of the quote's token 5-shingles occur in the paper
   text (tolerates small OCR spacing differences).
4. **missing** - none of the above; the entry fails verification and is listed
   as `unverified_evidence` in `uncertainties.json`.

### Number checking

Numbers are matched with `(?<![A-Za-z])[-+]?\d+(?:[,\u00a0]\d{3})*(?:\.\d+)?%?`.
Both the raw form and the normalised forms (commas removed, `+` dropped,
trailing zeros / integer floats normalised, with and without `%`) are looked up
in the set of numbers extracted from the paper text. The numbers checked on a
slide are those in its title, bullets, figure/table label and credit, and - for
native tables - the `table_data` headers and cells (`slide_text`). The
title-slide subtitle (authors / talk length / audience) is excluded because it
is presentation metadata, not a paper claim. Any other number that does not
occur in the paper is listed in `unverified_numbers` and in
`uncertainties.json` as `number_not_in_paper`, and the validation check
`numbers_traceable_to_paper` fails.

### `evidence_map.md`

Human-readable twin: a summary table (slide claim, type, source ref, page,
match, status) plus per-slide lists of every quote with its status, match and
`confidence=`, followed by `supports:` / `caveat:` lines when present, and any
numbers not found in the paper. `UNVERIFIED` rows are bold.

### Fast content lint (`p2s.py spec-check`)

`p2s_evidence.check_spec_content(spec, page_texts)` runs the same quote and
number verification on a hand-edited spec without building: it returns
`{checked, quotes: {entries, quotes, verified, unverified}, unverified_quotes:
[{slide, ref, match, score, quote}], unverified_numbers: [{slide, value}],
slides_without_evidence: [slide]}`. `p2s.py spec-check --workdir WORK` adds
`validate_spec` errors/warnings, `native_table_slides` and `ok`, and exits 1
when anything is unverified or invalid (see `authoring_rules.md`).

## `uncertainties.json`

`{"items": [{"kind": ..., "severity": ..., "detail": ..., ...}]}`

| kind | severity | when |
|---|---|---|
| `extraction` | medium | extraction warning: no title detected, no headings, no captions, ... |
| `figure_unavailable` | medium | a slide expected a figure/table but neither a PNG crop nor valid `table_data` exists (missing renderer, text input, crop failure) |
| `slide_note` | low | the spec is the deterministic first draft; titles/bullets should be reviewed |
| `unverified_evidence` | high | a quote could not be found in the paper text |
| `number_not_in_paper` | high | a number on a slide was not found in the paper text |
| `spec_error` | high | `validate_spec` error in the spec (over `max_slides`, wrong exact count, missing title, missing figure PNG, ...) |
| `spec_warning` | low | `validate_spec` warning (notes repeating the title or a bullet, malformed `table_data`, over-long or connective-led title, duplicate title, ...) |
| `render_unavailable` | high | no PDF/PNG preview could be produced (no renderer, or `--no-render`) |
| `render_text_overlap` | high | rendered PDF: a text line overlaps text from another text block (`overlaps`) |
| `render_text_outside_page` | high | rendered PDF: slide text extends past a page edge (`overflows`) |
| `render_keepout_collision` | high | rendered PDF: slide text touches a master/layout decorative shape (`keepout_hits`) |
| `render_blank_page` | high | rendered PDF: a page has no text (`blank_pages`) |
| `render_missing_glyph` | high | rendered PDF: U+FFFD or U+25A1 in the text layer (`missing_glyphs`) |
| `render_small_font` | low | rendered PDF: slide text below 8 pt (`small_font_lines`) |
| `build_warning` | low | layout/placeholder/overflow warning from the builder |
| `constraint_default` | low | a constraint had to be defaulted or derived (e.g. max slides from duration) |
| `draft_note` | low | reminder that the spec is a deterministic draft |
| `blocked` | high | no usable paper; run stopped honestly |

## `change_log.jsonl`

One JSON object per executed step: `recon`, `analyze`, `draft`, `build`,
`render`, `evidence`, `validate`, `contract`, `result`. Each row has `step` and
`action` plus step-specific facts (constraint sources, slide counts, renderer,
evidence counts, failed check ids, contract status). The same list is in
`result.json["change_log"]`.

## `source_manifest.json`

`{"sources": [{"role", "path", "bytes", "sha256"}]}` - sha256 of `case.json`,
`task.md`, the paper, template and starting deck, so a rerun can be checked
against the exact inputs.
