# Case interface

How the skill reads an evaluation case and what it writes back.

## Directory layout (input)

```
/input/
  case.json            # machine-readable case description (recommended)
  task.md              # natural-language work order (recommended, zh or en)
  materials/
    paper.pdf          # the paper (or paper.md / paper.txt / article.pdf / manuscript.pdf ...)
    template.pptx      # optional real master/layout template (.potx also accepted)
    starting_deck.pptx # optional draft deck to adapt
    ...                # any other materials are listed in source_manifest.json
```

Nothing is hard-coded to these names: `recon` resolves `case.json` string
references (relative to `/input`) first and falls back to name / structure
heuristics (see `workflow.md`).

## `case.json` fields understood

| Field | Aliases accepted | Effect |
|---|---|---|
| `case_id` | `caseId`, `id`, `task_id`, `taskId`, `name` | written to `result.json["case_id"]`, `slide_spec.json`, `evidence_map.json` |
| `audience` | `target_audience`, `listeners`, `听众` | title-slide meta line, `slide_spec.json["audience"]` |
| `duration_minutes` | `duration`, `time_minutes`, `talk_length`, `minutes` | derives `max_slides` when no limit is given |
| `max_slides` | `slide_limit`, `slide_count`, `max_pages`, `pages`, `slide_count_limit` | hard upper bound, validated |
| `exact_slides` | `slide_count_exact` | exact slide count (spec is filled / trimmed to it) |
| `language` | `lang`, `语言` | `en` / `zh` for generated (non paper-derived) text: notes, roadmap, closing, backup slides |
| paper path | any key containing `paper`, `article`, `manuscript`, `论文`, `文章` | which PDF / text file is the paper |
| template path | any key containing `template`, `模板`, `母版`, `theme` | template deck |
| starting deck path | any key containing `starting_deck`, `starting`, `start_deck`, `draft_deck`, `初稿`, `起始`, `草稿`, `deck` | starting deck |
| `output_contract` | `outputContract`, `contract`, `outputs`, `deliverables`, `required_outputs`, `expected_outputs` | mirrored outputs and `result.json` fields (see below). A fenced ```json block named `output_contract` inside `task.md` is used when `case.json` has none. |

A string value is treated as a file reference only when it resolves to an
existing file under the input directory (so free-text values such as a long
`audience` sentence are never mistaken for paths).

## Constraint patterns parsed from `task.md`

| Constraint | Chinese examples | English examples |
|---|---|---|
| audience | `听众：本科生` | `Audience: lab meeting` |
| duration | `时长：10 分钟`, `10 分钟汇报` | `15 minutes`, `duration: 12 min` |
| max slides | `不超过 12 页`, `最多 10 页`, `页数上限：12`, `页数：≤ 10` | `no more than 8 slides`, `at most 12 pages`, `slide limit: 10`, `up to 6 slides` |
| exact slides | `恰好 10 页`, `正好 8 页`, `固定 12 页` | `exactly 10 slides` |
| min slides | `至少 6 页` | `at least 6 slides` |
| language | `语言：英文`, `用中文`, `输出中文` | `language: English`, `write in Chinese`, `present in English` |

Precedence: `case.json` fields > explicit `task.md` lines > free-text phrasing
> auto-detection from the paper title language. Every resolved constraint
records its origin in `slide_spec.json["constraints"]["sources"]`.

Defaults when nothing is stated: duration 10 min, max slides
`round(duration * 1.2) + 1` (clamped 4..20), language from the paper title.
Defaults and derived values are reported in `uncertainties.json`.

## `output_contract` shapes

`p2s_contract.find_contract` normalises all of these to a list of items
`{name, file, kind, description, ...}`:

```jsonc
// 1. dict of specs (the usual shape)
{"output_contract": {
   "deck":          {"file": "deck.pptx", "description": "editable presentation"},
   "evidence_map":  {"file": "evidence_map.json", "description": "page-level evidence"},
   "speaker_notes": {"file": "speaker_notes.md"},
   "slide_outline": {"file": "slide_outline.json"},
   "validation_report": {"file": "validation_report.json"},
   "preview_pdf":   {"file": "deck.pdf"},
   "result":        {"file": "result.json"}
}}
// 2. list of items
{"output_contract": [{"name": "deck", "file": "slides.pptx"}, {"file": "notes.md", "description": "speaker notes"}]}
// 3. JSON-schema-like
{"output_contract": {"type": "object", "required": ["deck"], "properties": {"deck": {"file": "deck.pptx"}}}}
// 4. plain mapping name -> file name or description
{"output_contract": {"deck": "deck.pptx", "summary": "one-paragraph summary"}}
// 5. bare field-name lists
{"output_contract": {"required_fields": ["deck", "evidence_map", "summary"]}}
// 6. boolean flags
{"output_contract": {"deck": true, "evidence_map": true, "summary": true}}
```

Item kinds (`p2s_contract.classify_item`, two-pass on name/file then
description): `deck`, `preview_pdf`, `previews`, `evidence_map`,
`speaker_notes`, `outline`, `validation`, `result`, `generic`.

Shapes 5 and 6 produce `field_only` items: each name is mapped to the matching
canonical value (deck path, summary text, ...); a name that maps to nothing is
mirrored as `null` with a warning in `contract_check.json["warnings"]` and
does not fail the contract check. Metadata keys (`summary`, `description`,
`notes`) are only treated as metadata when their value is text, not a boolean.

`materialize(contract, out_dir, canonical)`:

* for file kinds: copies the canonical file to the contract file name inside
  the output directory (e.g. `slides.pptx`, `deck.pdf`) when it differs;
* for unknown kinds: writes a JSON file with the best available value;
* fills `result.json` fields: every contract item becomes a key (contract
  name wins on conflict), plus aliases for common names (`case_id`, `status`,
  `summary`, `sources`, `uncertainties`, `change_log`, `deck`,
  `preview_pdf`/`pdf`, `previews`, `evidence_map`, `speaker_notes`,
  `slide_outline`/`outline`, `slides`, `slide_count`, `audience`,
  `duration_minutes`, `language`, `title`, `validation_report`,
  `render_manifest`, `artifacts`).
* `contract_check.json` records `{present, source, n_items, ok, items:[{name, file, kind, satisfied, ...}]}`.
  The `output_contract` validation check mirrors that result.

If no contract is present the canonical outputs are still written and
`result.json["contract"]["present"]` is `false`.

## `result.json`

| Field | Meaning |
|---|---|
| `schema_version` | `p2s-result/v1` |
| `case_id` | input case identifier |
| `status` | `complete` (all checks pass) / `partial` (some check failed or a limit is documented) / `blocked` (no usable paper) |
| `outcome` | `success` / `partial` / `blocked` |
| `summary` | one paragraph: slides built, evidence verified ratio, renderer, validation counts |
| `status_reasons` | list explained when status != complete |
| `sources` | input files with role, path, bytes, sha256 |
| `uncertainties` | list of `{kind, severity, detail, ...}` (see `evidence_schema.md`) |
| `change_log` | list of `{step, action, detail, ...}` (also in `change_log.jsonl`) |
| `artifacts` | relative paths of every produced file |
| `rendering` | `{ok, renderer, pages, previews, dpi, pdf, deck_sha256, pdf_sha256, geometry:{engine, checked, overlaps, overflows, template_overflows, keepout_hits, blank_pages, missing_glyphs, small_font_lines, min_font_pt, ...}}` |
| `notes` | `{file, json, slides, chars}` - pointer + size of the speaker notes |
| `changes` | alias of `change_log` |
| `provenance` | `{tool, schema_version, source_manifest, sources, deck_sha256, pdf_sha256}` |
| `validation_summary` | `{status, n_checks, n_failed, failed_ids}` |
| `contract` | `{present, source, n_items, ok}` |
| contract fields | every item from `output_contract` (deck, evidence_map, ...) |
| `slide_count`, `audience`, `duration_minutes`, `language`, `deck_title` | echo of the resolved constraints |

`partial` is never silently upgraded: a missing renderer, a missing figure or
an unverified quote keeps the run honest and lists its reason.

## Blocked runs

When no paper exists, the PDF is encrypted/corrupt, or an unexpected error
occurs, `result.json` is still written:

```json
{"schema_version": "p2s-result/v1", "case_id": "...", "status": "blocked",
 "outcome": "blocked", "summary": "blocked: <reason>", "status_reasons": ["<reason>"],
 "sources": [...], "uncertainties": [{"kind": "blocked", "severity": "high", "detail": "<reason>"}],
 "change_log": [{"step": "run", "action": "blocked", "detail": "<reason>"}]}
```

## Environment assumptions

* The skill is installed at `/skills/weekly-skill`; `scripts/` sits next to
  `SKILL.md`. Scripts are invoked by absolute path and add their own directory
  to `sys.path`, so the current working directory does not matter.
* Default paths: `--input /input`, `--output /app/output`,
  `--workdir /app/work`.
* The skill never writes outside `--workdir` and `--output`, never needs
  network access, and never reads credentials.
