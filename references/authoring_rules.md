# Content pass: what an agent edits in `slide_spec.json`

The deterministic draft is the floor: it is valid, inside the template and
traceable to the paper. A content pass by an agent raises the ceiling on the
things rules cannot judge - claim headlines, concise bullets, speaker notes
that sound like a presenter, and editable tables. The engine stays the
source of truth for layout, fitting, fonts, evidence and rendering.

Field-by-field shapes are in `slide_spec_schema.md`; this page is the
checklist for editing content.

## Loop

```bash
p2s.py run    --input IN --output OUT --workdir WORK          # or: draft
# read WORK/slide_spec.json, WORK/paper_text.txt (page text, \f separated), WORK/paper_structure.json
# edit WORK/slide_spec.json
p2s.py spec-check --workdir WORK                              # fast lint, seconds, no build: exit 0 = clean
p2s.py run    --input IN --output OUT --workdir WORK --spec WORK/slide_spec.json
# read OUT/self_check.md, OUT/evidence_map.md
```

`spec-check` prints JSON: `ok`, `errors`, `warnings`, `unverified_quotes`
(`slide`, `quote`, `score`), `unverified_numbers` (`slide`, `value`),
`slides_without_evidence`, `native_table_slides`. Fix and repeat until it
exits 0, then rebuild. A full `run` re-checks the same content (the
`evidence_quotes_verified` / `numbers_traceable_to_paper` checks) and adds
layout, render and contract checks.

## What to edit

### 1. Titles - one claim per slide

* State the finding, not the topic: "Biochar raised soil pH in a
  dose-dependent manner", not "Results" or "Table 1".
* Put the outcome first and, when the slide has one, the decisive number:
  "Grain Cd fell from 0.21 to 0.115 mg/kg at 20 t/ha". Use the paper's own
  units, never round or convert.
* One phrase, at most ~95 characters; no leading "However," / "此外，", no
  trailing "..." or full stop. (The validator warns about these.)
* The title slide keeps the paper title verbatim.

### 2. Bullets - evidence, not prose

* 2-5 bullets, each at most ~120 characters; a bullet is a fact or a
  comparison, not a sentence copied with its connective.
* Keep `full_text` (the untruncated source sentence) when you shorten `text`;
  notes read `full_text`.
* `**Label:** text` is supported for methods / design bullets.
* Every number you write must occur in `paper_text.txt`; `spec-check` will
  name any that do not.
* Moving or deleting a bullet is fine; moving it to another slide means moving
  its `evidence` entry too.

### 3. Notes - what to say, not what is on the slide

`notes = {say, transition, qa[], timing?}`. The draft already generates
content-bearing notes (claim + key numbers + caption caveat); improve them
rather than emptying them.

* `say`: 1-3 sentences: the claim, the number or comparison that backs it,
  the caveat from the caption (replicates, error bars, conditions). It must
  not repeat the title or a bullet verbatim (`notes_not_slide_copy`).
* `transition`: one sentence bridging to the next slide's claim (the draft
  fills it from the next title; rewrite it to connect the two ideas).
* `qa`: 1-3 likely questions with answers taken from the caption / paper -
  what exactly is plotted, how solid the comparison is, what the authors did
  not test.
* `timing`: optional ("about 45 s").

### 4. `table_data` - an editable table instead of a screenshot

When a table slide shows a small numeric table whose values are in the paper
text, add `table_data` next to the existing `table` object (keep `table` for
the label, caption and credit - its PNG stays the fallback):

```json
"table_data": {
  "headers": ["Treatment", "pH", "CaCl2-Cd (mg/kg)", "Organic C (g/kg)"],
  "rows": [["Control", "5.4", "0.140", "18.2"], ["Biochar 20 t/ha", "6.6", "0.073", "25.9"]]
}
```

* Limits: 2-8 columns, 1-16 data rows, cells at most 80 characters, at least
  60% of cells filled; `headers` and every row must have the same length.
  An invalid grid is ignored with a warning and the cropped image is used.
* Copy values exactly as printed in the paper. Every number in the cells is
  checked against the paper text like any other number on the slide. Do not
  invent, average or convert cells; if a value is not in the paper, leave
  that column out.
* The builder picks the largest font from 16 pt down to 9 pt at which the
  table fits its box without breaking a word inside a cell; if none fits it
  falls back to the cropped PNG. Tables that are too wide or have long text
  cells are better left as images.
* `source` is informational only (the draft records `pdf-table-detection` or
  `pymupdf-find_tables`); it is not required in an edited spec.

### 5. Evidence - keep every claim traceable

* Each slide keeps at least one `evidence` entry; the `quote` must be copied
  verbatim from `paper_text.txt` (whitespace is normalised, paraphrases are
  not). Copy from the extracted text, not from memory or from the PDF view.
* Semantic fields (optional, the draft fills them):
  * `kind`: `figure` | `table` | `abstract` | `text`;
  * `supports`: the claim / bullet this entry backs;
  * `confidence`: `high` (figure, table or direct statement), `medium`
    (inference or schematic), `low` (background only);
  * `caveat`: the statistic or condition from the caption ("mean, n = 4;
    error bars show SD").
* If you rewrite a bullet, update the `quote` / `supports` of the entry that
  backs it.
* For an extra slide, add a `section` entry with the heading as `ref` and a
  verbatim sentence as `quote`.

### 6. Order and count

* Reorder by changing the `slides` list order; delete a slide to drop it.
* Stay within `max_slides` (and equal `exact_slides` when set).
* A figure/table slide needs its `figure` / `table` object and its PNG path;
  a text-only slide is a `bullets` slide.

## Never

* invent numbers, units, quotes, citations or author names;
* put presenter notes, TODOs or "N/A" on the slides;
* trim a number, unit or table cell to make it fit - shorten prose, or leave
  the table as an image;
* edit `deck.pptx` or the outputs directly: the next `run` rebuilds them from
  the spec, so changes made there are lost and not validated.

## When to stop

`spec-check` exits 0, then the full `run` ends `complete` (or `partial`
only for a recorded environment reason such as no office renderer), and
`evidence_map.md` shows no `UNVERIFIED` rows. If a claim cannot be sourced,
keep the draft wording for that slide - a traceable slide beats a polished
unsupported one.
