# paper-to-academic-ppt

A deterministic Skill that turns a research paper (PDF, or a text/markdown
manuscript) into an editable academic presentation inside a supplied template
or starting deck, with page-level evidence mapping, speaker notes, render
previews and a self-check report.

The main documentation is [`SKILL.md`](SKILL.md). Detailed rules live in
[`references/`](references/) and a minimal runnable example in
[`examples/minimal_example.md`](examples/minimal_example.md).

## Install

Copy this directory to the skill location (the evaluator uses
`/skills/weekly-skill`):

```bash
cp -r submission /skills/weekly-skill
```

No build step and no third-party Python package is required.

## Use

```bash
python3 /skills/weekly-skill/scripts/p2s.py run \
    --input /input --output /app/output --workdir /app/work
```

Input: `/input/case.json`, `/input/task.md`, `/input/materials/` (paper PDF,
optional template `.pptx` / `.potx`, optional starting deck `.pptx`).
Output: `/app/output/deck.pptx`, `deck.pdf`, `previews/slide-NN.png`,
`evidence_map.json/.md`, `slide_outline.json`, `speaker_notes.md/.json`,
`validation_report.json`, `self_check.md`, `result.json` and supporting
records. `result.json.status` is `complete`, `partial` or `blocked` and always
names what is missing.

To improve the result, edit `/app/work/slide_spec.json` (schema in
`references/slide_spec_schema.md`) and rebuild:
`p2s.py run --input /input --output /app/output --workdir /app/work --spec /app/work/slide_spec.json`.

## Requirements

* Python 3.8+ with the standard library only.
* Optional accelerators, auto-detected:
  * layout-aware PDF extraction: `pymupdf`, poppler `pdftotext`, or `pypdfium2`;
  * figure crop rendering: `pypdfium2`, poppler `pdftoppm`, `pymupdf`, or ghostscript (plus Pillow for cropping; PyMuPDF/pypdfium2 clip fallbacks);
  * PDF/PNG preview export: PowerPoint (Windows COM), LibreOffice `soffice`, or rasterising a PDF that already exists;
  * rendered-PDF geometry audit (overlap, page boundary, master keep-out shapes, blank pages, missing glyphs, min font): `pymupdf` (also gives font sizes) or poppler `pdftotext -bbox-layout`; without either the geometry checks are skipped;
  * independent readback cross-check: `python-pptx`.
* Without the optional pieces the pipeline still runs, marks the missing
  capability in `uncertainties.json` / `render_manifest.json`, and ends
  `partial` rather than pretending.

## Test

```bash
python3 scripts/selftest.py            # 24 tests, stdlib only, ~10 s
python3 scripts/selftest.py --render   # additionally exercise the office renderer
```

The suite covers the OOXML engine (placeholders, notes, pictures, tables,
keep-out zones, deterministic output), sentence/constraint parsing and title
hygiene (zh + en), contract shapes (incl. bare `required_fields` lists and
boolean flags), CJK `<a:ea>` fonts, evidence verification, rendered-PDF
geometry logic, validation, and end-to-end synthetic cases (PDF, markdown
fallback, corrupt PDF, missing PDF, Chinese draft, exact slide count).

## Scope and limitations

* The draft spec is deterministic and rule-based: titles and bullets are
  extracted from paper sentences. It is already valid and traceable; a human or
  an agent should review `slide_spec.json` for wording before presenting.
* Figure crops are raster renders of the PDF page region - readable, but not
  vector re-drawings; editable labels inside figures are not extracted.
* The number check is token-level (a number on a slide must occur in the
  paper), it does not prove the number is used with the same meaning.
* Template support covers standard PowerPoint master/layout/placeholder
  packages; exotic content (SmartArt, charts, equations) is preserved only if
  it lives in untouched design shapes.
* Secrets: the skill reads only the input directory and writes only to
  `--workdir` / `--output`; it never uses the network.

## License

MIT - see [`LICENSE`](LICENSE).
