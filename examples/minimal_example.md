# Minimal example (runnable, illustrative output)

This example is synthetic and only shows the interface and output shape. It is
not an official case result. All input files are plain text in
[`examples/minimal/input/`](minimal/input/):

```
examples/minimal/input/
  case.json                 case_id, audience, 5 minutes, max 7 slides, output_contract
  task.md                   work order (same constraints, in prose)
  materials/paper.md        tiny synthetic manuscript with headings, one figure caption, numbers
```

## Run

```bash
python3 scripts/p2s.py run \
    --input examples/minimal/input \
    --output /tmp/p2s_example/output \
    --workdir /tmp/p2s_example/work \
    --no-render
```

(Without `--no-render` the same command also exports `deck.pdf` and
`previews/slide-NN.png` when PowerPoint or LibreOffice is installed; on a
machine with neither, the status stays `partial` with a recorded reason.)

## Illustrative output (EXAMPLE, from the run above)

```
STATUS: partial (partial)
slides: 5 | failed checks: ['render_pdf', 'render_previews']
```

`/tmp/p2s_example/output/`: `deck.pptx`, `deck.pdf` (when rendered),
`previews/` (when rendered), `evidence_map.json`, `evidence_map.md`,
`slide_outline.json`, `speaker_notes.md`, `speaker_notes.json`,
`validation_report.json`, `self_check.md`, `build_report.json`,
`render_manifest.json`, `contract_check.json`, `uncertainties.json`,
`change_log.jsonl`, `source_manifest.json`, `result.json`.

`result.json` (excerpt):

```json
{
  "case_id": "example-zinc-foliar-2026",
  "status": "partial",
  "outcome": "partial",
  "summary": "partial: 5 slides built from .../materials/paper.md; evidence 9/9 quotes verified; renderer=unavailable; validation incomplete (20 checks, 2 failed: render_pdf, render_previews).",
  "slide_count": 5,
  "deck": "deck.pptx",
  "evidence_map": "evidence_map.json",
  "speaker_notes": "speaker_notes.md",
  "slide_outline": "slide_outline.json",
  "validation_report": "validation_report.json",
  "rendering": {"ok": false, "renderer": null, "pages": 0, "previews": 0, "deck_sha256": "c0abcbd5...", "pdf_sha256": null, "geometry": null},
  "notes": {"file": "speaker_notes.md", "json": "speaker_notes.json", "slides": 5, "chars": 2449},
  "contract": {"present": true, "source": "case.json:output_contract", "n_items": 5, "satisfied": 5}
}
```

Slides drafted from `materials/paper.md` (no PDF, so the figure is reported as
unavailable rather than drawn):

| # | role | title |
|---|---|---|
| S01 | title | Foliar zinc spraying increases grain zinc concentration in wheat: a pot experiment |
| S02 | bullets | Foliar zinc spraying would increase grain zinc concentration in a dose-dependent manner |
| S03 | bullets | Approach: Wheat plants were grown in pots arranged in a randomised complete block design |
| S04 | figure | Grain zinc concentration increased from 28 mg/kg in the control to 41 mg/kg at the 0.4 ... |
| S05 | closing | Foliar zinc spraying increased grain zinc concentration by up to 46% in this pot experiment |

`evidence_map.json` entry for slide 4 (excerpt; `kind` / `confidence` /
`supports` / `caveat` are drafted into the spec and carried through):

```json
{"slide": 4, "id": "S04", "role": "figure",
 "evidence": [
   {"type": "figure", "ref": "Fig. 1", "page": 1,
    "quote": "Fig. 1. Grain zinc concentration (mg/kg) under three foliar zinc spray rates. Bars are means of five replicates.",
    "kind": "figure", "confidence": "high",
    "supports": "Grain zinc concentration increased from 28 mg/kg in the control to 41 mg/kg at the 0.4",
    "caveat": "Bars are means of five replicates",
    "label_exists": true, "verified": true, "match": "exact", "matched_page": 1, "score": 1.0},
   {"type": "section", "ref": "Fig. 1", "page": 1,
    "quote": "The 0.2 percent rate increased grain zinc concentration by 21%.",
    "kind": "text", "confidence": "high",
    "supports": "The 0.2 percent rate increased grain zinc concentration by 21%",
    "ref_exists": true, "verified": true, "match": "exact", "matched_page": 1, "score": 1.0}],
 "numbers_on_slide": [{"value": "28", "found_in_paper": true}, {"value": "41", "found_in_paper": true},
                      {"value": "0.4", "found_in_paper": true}, {"value": "0.2", "found_in_paper": true},
                      {"value": "21%", "found_in_paper": true}],
 "numbers_ok": true, "evidence_ok": true}
```

`speaker_notes.md` entry for slide 4 (excerpt; the draft notes are built from
the slide's own claim, its key number+unit expressions and the caption):

```
SAY: Lead with the claim: Grain zinc concentration increased from 28 mg/kg in the control to 41 mg/kg at the 0.4. Point to Fig. 1 and make the decisive numbers land: 28 mg/kg, 41 mg/kg, 0.4, 0.2 percent, 21%. State the caveat: Bars are means of five replicates.
TRANSITION: Transition to the next slide: Foliar zinc spraying increased grain zinc concentration by up to 46% in this pot experiment.
IF ASKED: What exactly does Fig. 1 plot? Grain zinc concentration (mg/kg) under three foliar zinc spray rates
IF ASKED: How solid is the comparison? Bars are means of five replicates
SOURCE: Fig. 1 | p. 1
```

`uncertainties.json` records why the result is partial and what is missing:

```json
{"items": [
  {"kind": "figure_unavailable", "slide": "S04", "severity": "medium", "detail": "figure/table image could not be cropped from the PDF (no crop record)"},
  {"kind": "render_unavailable", "severity": "high", "detail": "rendering skipped by --no-render"},
  {"kind": "build_warning", "slide": 4, "severity": "low", "detail": "figure image unavailable for this slide: ..."},
  {"kind": "build_warning", "severity": "low", "detail": "no organizer template/deck found: used the embedded default template"},
  {"kind": "draft_note", "severity": "low", "detail": "The slide spec is a deterministic first draft from the paper structure; titles/bullets should be reviewed (edit slide_spec.json and run build)."}
]}
```

## Content pass

The draft is the floor. An agent (or a person) can then edit
`/tmp/p2s_example/work/slide_spec.json` - claim headlines, tighter bullets,
rewritten notes, `table_data` for a table slide, evidence semantic fields -
and lint it without rebuilding:

```bash
python3 scripts/p2s.py spec-check --workdir /tmp/p2s_example/work
```

prints JSON (`ok`, `errors`, `warnings`, `quotes`, `unverified_quotes`,
`unverified_numbers`, `slides_without_evidence`, `native_table_slides`) and
exits 0 only when the spec is valid and every quote and number is found in
the paper. Rules: `references/authoring_rules.md`. Then
`run ... --spec /tmp/p2s_example/work/slide_spec.json` rebuilds.

With a PDF paper, a template `.pptx` and a renderer the same command yields
`"status": "complete"` with `deck.pdf` and one PNG per slide in `previews/`.
